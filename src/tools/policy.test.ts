import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { mkdirSync, mkdtempSync, readFileSync, realpathSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { registerAuthTools } from './auth-tools.js';
import { registerMailTools } from './mail-tools.js';
import { registerCalendarTools } from './calendar-tools.js';
import { registerContactTools } from './contact-tools.js';
import { registerDirectoryTools } from './directory-tools.js';
import { applyToolPolicy, resolveDownloadPath, CATEGORIES, TOOL_CATEGORIES } from './policy.js';

// Keep the config directory away from the real home folder.
vi.mock('../auth/session-store.js', () => ({ CONFIG_DIR: '/nonexistent/msoutlook-mcp-test' }));
vi.mock('../auth/index.js', () => ({}));
vi.mock('../api/mail.js', () => ({}));
vi.mock('../api/calendar.js', () => ({}));
vi.mock('../api/contacts.js', () => ({}));
vi.mock('../api/people.js', () => ({}));
vi.mock('../api/presence.js', () => ({}));
vi.mock('../api/directory.js', () => ({}));
vi.mock('../api/mailbox.js', () => ({}));
vi.mock('../api/signatures.js', () => ({}));

type Handler = (...call: unknown[]) => Promise<unknown>;

/** A stand-in server that records what gets registered. */
function fakeServer(): { server: McpServer; tools: Map<string, Handler> } {
  const tools = new Map<string, Handler>();
  const server = {
    tool: (name: string, ...rest: unknown[]) => { tools.set(name, rest.pop() as Handler); },
  } as unknown as McpServer;
  return { server, tools };
}

function registerAll(server: McpServer): void {
  registerAuthTools(server);
  registerMailTools(server);
  registerCalendarTools(server);
  registerContactTools(server);
  registerDirectoryTools(server);
}

let dir: string;

beforeEach(() => {
  dir = realpathSync(mkdtempSync(join(tmpdir(), 'msoutlook-policy-')));
  vi.stubEnv('MSOUTLOOK_TOOLS', '');
  vi.stubEnv('MSOUTLOOK_DOWNLOAD_DIR', join(dir, 'downloads'));
  vi.stubEnv('MSOUTLOOK_AUDIT_LOG', join(dir, 'config', 'audit.log'));
});

afterEach(() => {
  vi.unstubAllEnvs();
  rmSync(dir, { recursive: true, force: true });
});

describe('tool allowlist', () => {
  it('gives every existing tool exactly one known category', () => {
    const { server, tools } = fakeServer();
    registerAll(server);
    expect([...tools.keys()].sort()).toEqual(Object.keys(TOOL_CATEGORIES).sort());
    for (const category of Object.values(TOOL_CATEGORIES)) expect(CATEGORIES).toContain(category);
  });

  it('registers only read and draft tools by default', () => {
    const { server, tools } = fakeServer();
    applyToolPolicy(server);
    registerAll(server);
    const expected = Object.keys(TOOL_CATEGORIES)
      .filter(name => TOOL_CATEGORIES[name] === 'read' || TOOL_CATEGORIES[name] === 'drafts');
    expect([...tools.keys()].sort()).toEqual(expected.sort());
    for (const name of ['outlook_send_email', 'outlook_send_draft', 'outlook_reply', 'outlook_forward',
      'outlook_delete_email', 'outlook_move_email', 'outlook_batch', 'outlook_set_automatic_replies',
      'outlook_respond_to_event', 'outlook_cancel_event']) {
      expect(tools.has(name)).toBe(false);
    }
  });

  it('registers the listed categories, or everything with all', () => {
    vi.stubEnv('MSOUTLOOK_TOOLS', ' Send , nonsense');
    const some = fakeServer();
    applyToolPolicy(some.server);
    registerAll(some.server);
    expect([...some.tools.keys()].sort())
      .toEqual(['outlook_forward', 'outlook_reply', 'outlook_send_draft', 'outlook_send_email']);

    vi.stubEnv('MSOUTLOOK_TOOLS', 'all');
    const all = fakeServer();
    applyToolPolicy(all.server);
    registerAll(all.server);
    expect(all.tools.size).toBe(Object.keys(TOOL_CATEGORIES).length);
  });

  it('does not register a tool that has no category', () => {
    vi.stubEnv('MSOUTLOOK_TOOLS', 'all');
    const { server, tools } = fakeServer();
    applyToolPolicy(server);
    (server.tool as unknown as (...args: unknown[]) => void)('outlook_new_upstream_tool', 'x', {}, async () => ({}));
    expect(tools.size).toBe(0);
  });
});

describe('tool call checks', () => {
  /** Register one tool through the policy and return the wrapped handler plus the inner spy. */
  function wrapped(name: string): { call: Handler; inner: ReturnType<typeof vi.fn> } {
    const { server, tools } = fakeServer();
    const inner = vi.fn().mockResolvedValue('ok');
    applyToolPolicy(server);
    (server.tool as unknown as (...args: unknown[]) => void)(name, 'description', {}, inner);
    return { call: tools.get(name)!, inner };
  }

  it('refuses IDs that would change the request path', async () => {
    const { call, inner } = wrapped('outlook_create_reply_draft');
    await expect(call({ id: 'AAA/send?x=', body: 'hi' }, {})).rejects.toThrow('Invalid id');
    await expect(call({ id: '..', body: 'hi' }, {})).rejects.toThrow('Invalid id');
    expect(inner).not.toHaveBeenCalled();
    await expect(call({ id: 'AAMkAGI2_-abc=', body: 'hi' }, {})).resolves.toBe('ok');
  });

  it('stops read tools from marking mail as read unless organize is enabled', async () => {
    const off = wrapped('outlook_get_email');
    await off.call({ id: 'A1', mark_read: true }, {});
    expect(off.inner.mock.calls[0][0]).toEqual({ id: 'A1', mark_read: false });

    vi.stubEnv('MSOUTLOOK_TOOLS', 'read,organize');
    const on = wrapped('outlook_get_email');
    await on.call({ id: 'A1', mark_read: true }, {});
    expect(on.inner.mock.calls[0][0]).toEqual({ id: 'A1', mark_read: true });
  });

  it('refuses the batch delete action unless delete is enabled', async () => {
    vi.stubEnv('MSOUTLOOK_TOOLS', 'organize');
    const { call, inner } = wrapped('outlook_batch');
    await expect(call({ action: 'delete', ids: ['A1'] }, {})).rejects.toThrow('delete');
    expect(inner).not.toHaveBeenCalled();
    await expect(call({ action: 'flag', ids: ['A1'] }, {})).resolves.toBe('ok');
  });

  it('passes tools without arguments straight through', async () => {
    const { call, inner } = wrapped('outlook_status');
    await call({ requestId: 1 });
    expect(inner).toHaveBeenCalledExactlyOnceWith({ requestId: 1 });
  });

  it('rewrites output_path into the download folder and refuses paths outside it', async () => {
    const { call, inner } = wrapped('outlook_save_attachment');
    await call({ message_id: 'M1', attachment_id: 'A1', output_path: 'report.pdf' }, {});
    expect(inner.mock.calls[0][0].output_path).toBe(join(dir, 'downloads', 'report.pdf'));
    await expect(call({ message_id: 'M1', attachment_id: 'A1', output_path: '../../.ssh/authorized_keys' }, {}))
      .rejects.toThrow('outside the download folder');
    expect(inner).toHaveBeenCalledTimes(1);
  });
});

describe('resolveDownloadPath', () => {
  it('accepts file names and paths inside the folder', () => {
    const root = join(dir, 'downloads');
    expect(resolveDownloadPath('a.pdf')).toBe(join(root, 'a.pdf'));
    expect(resolveDownloadPath(join(root, 'a.pdf'))).toBe(join(root, 'a.pdf'));
    mkdirSync(join(root, 'sub'));
    expect(resolveDownloadPath('sub/../sub/a.pdf')).toBe(join(root, 'sub', 'a.pdf'));
    expect(statSync(root).mode & 0o777).toBe(0o700);
  });

  it('refuses .. and absolute paths outside the folder', () => {
    for (const path of ['../a.pdf', 'sub/../../a.pdf', join(dir, 'a.pdf'), '/etc/passwd', '.', '']) {
      expect(() => resolveDownloadPath(path), path).toThrow();
    }
  });

  it('refuses symlinks that leave the folder', () => {
    const root = join(dir, 'downloads');
    mkdirSync(root);
    mkdirSync(join(dir, 'outside'));
    writeFileSync(join(dir, 'outside', 'target.txt'), 'x');
    symlinkSync(join(dir, 'outside'), join(root, 'link-dir'));
    symlinkSync(join(dir, 'outside', 'target.txt'), join(root, 'link-file'));
    expect(() => resolveDownloadPath('link-dir/a.pdf')).toThrow('outside the download folder');
    expect(() => resolveDownloadPath('link-file')).toThrow('symbolic link');
  });

  it('follows a download folder that is itself a symlink', () => {
    mkdirSync(join(dir, 'real'));
    symlinkSync(join(dir, 'real'), join(dir, 'downloads'));
    expect(resolveDownloadPath(join(dir, 'downloads', 'a.pdf'))).toBe(join(dir, 'real', 'a.pdf'));
  });
});

describe('audit log', () => {
  function run(name: string, args: Record<string, unknown>): Promise<unknown> {
    const { server, tools } = fakeServer();
    applyToolPolicy(server);
    (server.tool as unknown as (...a: unknown[]) => void)(name, 'description', {}, vi.fn().mockResolvedValue('ok'));
    return tools.get(name)!(args, {});
  }
  const lines = (): Array<Record<string, unknown>> =>
    readFileSync(join(dir, 'config', 'audit.log'), 'utf8').trim().split('\n').map(l => JSON.parse(l));

  it('appends one line per changing call with targets, recipients and subject but no body', async () => {
    await run('outlook_create_draft', {
      to: ['sam@example.test'], cc: ['kim@example.test'], subject: 'Hello', body: 'SECRET BODY',
      attachments: ['/tmp/a.pdf'],
    });
    await run('outlook_create_reply_draft', { id: 'M1', body: 'SECRET BODY', comment: 'SECRET BODY' });

    const [first, second] = lines();
    expect(first).toEqual({
      ts: expect.stringMatching(/^\d{4}-\d\d-\d\dT/), tool: 'outlook_create_draft',
      to: ['sam@example.test'], cc: ['kim@example.test'], subject: 'Hello', attachments: ['/tmp/a.pdf'],
    });
    expect(second).toEqual({ ts: expect.any(String), tool: 'outlook_create_reply_draft', id: 'M1' });
    expect(readFileSync(join(dir, 'config', 'audit.log'), 'utf8')).not.toContain('SECRET');
  });

  it('creates the log with mode 0600', async () => {
    await run('outlook_update_draft', { id: 'D1', subject: 'x' });
    expect(statSync(join(dir, 'config', 'audit.log')).mode & 0o777).toBe(0o600);
  });

  it('logs downloads but not plain reads', async () => {
    await run('outlook_save_attachment', { message_id: 'M1', attachment_id: 'A1', output_path: 'a.pdf' });
    await run('outlook_get_email', { id: 'M1' });
    expect(lines()).toEqual([{
      ts: expect.any(String), tool: 'outlook_save_attachment',
      message_id: 'M1', attachment_id: 'A1', output_path: join(dir, 'downloads', 'a.pdf'),
    }]);
  });

  it('does not run the action when the log cannot be written', async () => {
    vi.stubEnv('MSOUTLOOK_AUDIT_LOG', join(dir, 'downloads'));
    mkdirSync(join(dir, 'downloads'));
    const { server, tools } = fakeServer();
    const inner = vi.fn();
    applyToolPolicy(server);
    (server.tool as unknown as (...a: unknown[]) => void)('outlook_create_draft', 'd', {}, inner);
    await expect(tools.get('outlook_create_draft')!({ to: [], subject: 's', body: 'b' }, {})).rejects.toThrow();
    expect(inner).not.toHaveBeenCalled();
  });
});
