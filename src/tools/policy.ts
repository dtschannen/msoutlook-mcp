/**
 * Fork hardening: tool allowlist, argument checks, download folder, audit log.
 *
 * Everything is applied by wrapping `server.tool` (see server.ts), so the
 * upstream tool files stay untouched and upstream merges stay easy.
 */

import { appendFileSync, lstatSync, mkdirSync, realpathSync } from 'node:fs';
import { homedir } from 'node:os';
import { basename, dirname, join, resolve, sep } from 'node:path';
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { CONFIG_DIR } from '../auth/session-store.js';
import { logger } from '../utils/logger.js';

// ─────────────────────────────────────────────────────────────────────────────
// Categories
// ─────────────────────────────────────────────────────────────────────────────

export const CATEGORIES = ['read', 'drafts', 'organize', 'send', 'delete', 'calendar-write', 'admin'] as const;
export type Category = typeof CATEGORIES[number];

const DEFAULT_CATEGORIES: Category[] = ['read', 'drafts'];

/** Every tool belongs to exactly one category. A tool missing here is never registered. */
export const TOOL_CATEGORIES: Record<string, Category> = {
  // Session tools are in `read`: without them the server cannot be used at all.
  outlook_login: 'read',
  outlook_status: 'read',
  outlook_logout: 'read',

  outlook_list_emails: 'read',
  outlook_get_email: 'read',
  outlook_get_unread: 'read',
  outlook_search_emails: 'read',
  outlook_list_folders: 'read',
  outlook_list_attachments: 'read',
  outlook_save_attachment: 'read',
  outlook_get_conversation: 'read',
  outlook_list_events: 'read',
  outlook_get_event: 'read',
  outlook_search_events: 'read',
  outlook_list_calendars: 'read',
  outlook_get_schedule: 'read',
  outlook_find_meeting_times: 'read',
  outlook_list_contacts: 'read',
  outlook_get_contact: 'read',
  outlook_search_people: 'read',
  outlook_get_availability: 'read',
  outlook_get_user_profile: 'read',
  outlook_get_manager: 'read',
  outlook_get_direct_reports: 'read',
  outlook_get_user_photo: 'read',
  outlook_get_automatic_replies: 'read',

  outlook_create_draft: 'drafts',
  outlook_create_reply_draft: 'drafts',
  outlook_create_forward_draft: 'drafts',
  outlook_update_draft: 'drafts',
  outlook_add_attachment: 'drafts',

  outlook_mark_read: 'organize',
  outlook_flag: 'organize',
  outlook_move_email: 'organize',
  outlook_batch: 'organize',
  outlook_set_categories: 'organize',
  outlook_create_folder: 'organize',
  outlook_rename_folder: 'organize',
  outlook_create_contact: 'organize',

  outlook_send_email: 'send',
  outlook_send_draft: 'send',
  outlook_reply: 'send',
  outlook_forward: 'send',

  outlook_delete_email: 'delete',
  outlook_delete_folder: 'delete',
  outlook_delete_contact: 'delete',
  outlook_delete_event: 'delete',

  outlook_create_event: 'calendar-write',
  outlook_update_event: 'calendar-write',
  outlook_respond_to_event: 'calendar-write',
  outlook_cancel_event: 'calendar-write',
  outlook_forward_event: 'calendar-write',

  outlook_set_automatic_replies: 'admin',
};

/** Categories enabled by MSOUTLOOK_TOOLS (comma list, or `all`). Default: read,drafts. */
export function enabledCategories(): Set<Category> {
  const names = (process.env.MSOUTLOOK_TOOLS ?? '').split(',').map(n => n.trim().toLowerCase()).filter(Boolean);
  if (names.length === 0) return new Set(DEFAULT_CATEGORIES);
  if (names.includes('all')) return new Set(CATEGORIES);
  const known = names.filter((n): n is Category => (CATEGORIES as readonly string[]).includes(n));
  if (known.length !== names.length) {
    logger.warn(`MSOUTLOOK_TOOLS has unknown categories, ignored. Valid: ${CATEGORIES.join(', ')}, all`);
  }
  return new Set(known);
}

// ─────────────────────────────────────────────────────────────────────────────
// Download folder
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Resolve a requested output path to a file inside the one download folder
 * (MSOUTLOOK_DOWNLOAD_DIR, default ~/Downloads/msoutlook-mcp). Throws for
 * anything outside it, including `..` and symlinks that leave the folder.
 */
export function resolveDownloadPath(requested: string): string {
  const base = resolve(process.env.MSOUTLOOK_DOWNLOAD_DIR?.trim() || join(homedir(), 'Downloads', 'msoutlook-mcp'));
  mkdirSync(base, { recursive: true, mode: 0o700 });
  const root = realpathSync(base);
  const outside = new Error(`Refusing to write outside the download folder ${root}. Pass a file name or a path inside it.`);
  const under = (top: string, folder: string): boolean => folder === top || folder.startsWith(top + sep);
  const inside = (folder: string): boolean => under(root, folder);
  const target = resolve(root, requested);
  // Checked as written first (the folder may be named through a symlink), then by real path below.
  if (target === root || target === base || !(inside(dirname(target)) || under(base, dirname(target)))) throw outside;
  let parent: string;
  try {
    // The real parent folder decides, so symlinked folders cannot escape.
    parent = realpathSync(dirname(target));
  } catch {
    throw new Error(`The folder for ${requested} does not exist inside the download folder ${root}.`);
  }
  if (!inside(parent)) throw outside;
  const file = join(parent, basename(target));
  if (lstatSync(file, { throwIfNoEntry: false })?.isSymbolicLink()) {
    throw new Error(`Refusing to write through the symbolic link ${file}.`);
  }
  return file;
}

// ─────────────────────────────────────────────────────────────────────────────
// Audit log
// ─────────────────────────────────────────────────────────────────────────────

/** Arguments worth logging: targets, recipients, subject, files. Never bodies or comments. */
const AUDIT_ARG = /^(id|ids|to|cc|bcc|attendees|email|subject|action|status|response|name|destination_folder|attachments|file_path|output_path)$|_id$/;

export function getAuditLogPath(): string {
  return process.env.MSOUTLOOK_AUDIT_LOG?.trim() || join(CONFIG_DIR, 'audit.log');
}

function audit(tool: string, args: Record<string, unknown>): void {
  const entry: Record<string, unknown> = { ts: new Date().toISOString(), tool };
  for (const [key, value] of Object.entries(args)) {
    if (AUDIT_ARG.test(key) && value !== undefined) entry[key] = value;
  }
  const file = getAuditLogPath();
  mkdirSync(dirname(file), { recursive: true, mode: 0o700 });
  appendFileSync(file, `${JSON.stringify(entry)}\n`, { mode: 0o600 });
}

// ─────────────────────────────────────────────────────────────────────────────
// Tool wrapper
// ─────────────────────────────────────────────────────────────────────────────

/** Arguments that the API layer puts into a URL path. */
const PATH_ARG = /^(id|ids|folder|destination_folder)$|_id$/;
/** Outlook IDs and folder names are URL safe; these characters would change the request path. */
const UNSAFE_IN_PATH = /[/\\?#%]|^\.{1,2}$/;

type Handler = (...call: unknown[]) => unknown;

/**
 * Wrap `server.tool` so that only tools in an enabled category are registered,
 * and every call is checked (and logged when it changes something) first.
 * Call this before the register*Tools functions.
 */
export function applyToolPolicy(server: Pick<McpServer, 'tool'>): void {
  const enabled = enabledCategories();
  const register = server.tool.bind(server) as (...args: unknown[]) => unknown;

  (server as { tool: unknown }).tool = (name: string, ...rest: unknown[]) => {
    const category = TOOL_CATEGORIES[name];
    if (!category) {
      logger.warn(`Tool ${name} has no category in policy.ts and was not registered.`);
      return undefined;
    }
    if (!enabled.has(category)) return undefined;

    const handler = rest.pop() as Handler;
    return register(name, ...rest, async (...call: unknown[]) => {
      // The SDK passes (args, extra) for tools with a schema, and (extra) for tools without.
      if (call.length < 2) return handler(...call);
      const args = { ...(call[0] as Record<string, unknown>) };

      for (const [key, value] of Object.entries(args)) {
        if (!PATH_ARG.test(key)) continue;
        if ([value].flat().some(v => typeof v === 'string' && UNSAFE_IN_PATH.test(v))) {
          throw new Error(`Invalid ${key}: it must not contain / \\ ? # or %.`);
        }
      }
      // Read tools must not change the mailbox as a side effect.
      if (category === 'read' && args.mark_read && !enabled.has('organize')) args.mark_read = false;
      if (name === 'outlook_batch' && args.action === 'delete' && !enabled.has('delete')) {
        throw new Error('The delete action needs the "delete" category in MSOUTLOOK_TOOLS.');
      }
      // shortcut: only `output_path` is confined; a new tool that writes files under another argument name needs adding here.
      if (typeof args.output_path === 'string') args.output_path = resolveDownloadPath(args.output_path);

      // Logged before the call: if the action cannot be logged it does not run.
      if (category !== 'read' || 'output_path' in args) audit(name, args);
      return handler(args, ...call.slice(1));
    });
  };
}
