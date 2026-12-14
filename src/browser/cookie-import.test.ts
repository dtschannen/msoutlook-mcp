import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as fs from 'node:fs';
import type { BrowserContext } from 'playwright';
import { importMicrosoftCookies } from './cookie-import.js';

// No real browser profile is ever read: every file check answers "missing".
vi.mock('node:fs', async (importOriginal) => ({
  ...await importOriginal<typeof import('node:fs')>(),
  existsSync: vi.fn(() => false),
}));

const context = { addCookies: vi.fn() } as unknown as BrowserContext;

beforeEach(() => {
  vi.mocked(fs.existsSync).mockClear();
  vi.stubEnv('MSOUTLOOK_COOKIE_IMPORT', '');
  vi.stubEnv('MSOUTLOOK_SKIP_COOKIE_IMPORT', '');
});

afterEach(() => vi.unstubAllEnvs());

describe('importMicrosoftCookies opt-in', () => {
  it('does not look at the browser profile by default', async () => {
    await importMicrosoftCookies(context, 'chrome');
    expect(fs.existsSync).not.toHaveBeenCalled();
  });

  it('looks for the browser profile only when MSOUTLOOK_COOKIE_IMPORT is true', async () => {
    vi.stubEnv('MSOUTLOOK_COOKIE_IMPORT', 'true');
    await importMicrosoftCookies(context, 'chrome');
    expect(fs.existsSync).toHaveBeenCalled();
    expect(context.addCookies).not.toHaveBeenCalled();
  });

  it('keeps the opt-out working when both settings are set', async () => {
    vi.stubEnv('MSOUTLOOK_COOKIE_IMPORT', 'true');
    vi.stubEnv('MSOUTLOOK_SKIP_COOKIE_IMPORT', 'true');
    await importMicrosoftCookies(context, 'chrome');
    expect(fs.existsSync).not.toHaveBeenCalled();
  });
});
