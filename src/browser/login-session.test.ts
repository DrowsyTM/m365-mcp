import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import type * as SessionStore from '../auth/session-store.js';
import type * as Browser from './context.js';
import { chromium } from 'playwright';

vi.mock('playwright', () => ({ chromium: { launchPersistentContext: vi.fn() }, firefox: {} }));
let home: string;
let store: typeof SessionStore;
let browser: typeof Browser;

beforeEach(async () => {
  home = mkdtempSync(join(tmpdir(), 'msteams-login-'));
  for (const name of ['HOME', 'USERPROFILE', 'APPDATA']) vi.stubEnv(name, home);
  vi.stubEnv('TEAMS_BROWSER', 'chrome');
  vi.resetModules();
  // Both modules must resolve the config directory after isolating the home.
  store = await import('../auth/session-store.js');
  browser = await import('./context.js');
  expect(dirname(store.CONFIG_DIR)).toBe(home);
});
afterEach(() => {
  vi.unstubAllEnvs();
  rmSync(home, { recursive: true, force: true });
});

function spaces(oid: string) {
  const payload = Buffer.from(JSON.stringify({ oid, tid: 'tenant', exp: Date.now() / 1000 + 3600 })).toString('base64url');
  return { name: oid, value: JSON.stringify({ target: 'api.spaces.skype.com', secret: `eyJ0.${payload}.sig` }) };
}

describe('interactive recovery profile', () => {
  it('preserves the previous session on failure and reuses the verified profile after success', async () => {
    const { createBrowserContext, saveAuthenticatedSession, closeBrowser } = browser;
    const snapshot: SessionStore.SessionState = { origins: [], cookies: [] };
    const context = { pages: () => [{}], close: vi.fn(), storageState: async () => snapshot };
    vi.mocked(chromium.launchPersistentContext).mockResolvedValue(context as never);
    const previous = { origins: [{ origin: 'https://teams.microsoft.com', localStorage: [spaces('first')] }], cookies: [] };
    store.writeSessionState(previous, 'missing');
    const failed = await createBrowserContext({ headless: false, freshProfile: true });
    const failedDir = vi.mocked(chromium.launchPersistentContext).mock.lastCall![0];
    expect(await saveAuthenticatedSession(failed.context, true)).toBe(false);
    await closeBrowser(failed);
    expect(existsSync(failedDir)).toBe(false);
    expect(store.readSessionState()).toEqual(previous);

    const recovered = await createBrowserContext({ headless: false, freshProfile: true });
    const recoveredDir = vi.mocked(chromium.launchPersistentContext).mock.lastCall![0];
    snapshot.origins.push({ origin: 'https://teams.cloud.microsoft', localStorage: [spaces('first'), spaces('other')] });
    expect(await saveAuthenticatedSession(recovered.context, true)).toBe(false);
    snapshot.origins[0].localStorage.pop();
    expect(await saveAuthenticatedSession(recovered.context, false)).toBe(false);
    expect(await saveAuthenticatedSession(recovered.context, true)).toBe(true);
    await closeBrowser(recovered);
    expect(existsSync(recoveredDir)).toBe(true);
    const next = await createBrowserContext();
    expect(vi.mocked(chromium.launchPersistentContext).mock.lastCall![0]).toBe(recoveredDir);
    await closeBrowser(next);
  });
  it('does not publish a first browser login that was interrupted by an empty reset', async () => {
    const snapshot = { cookies: [], origins: [{ origin: 'https://teams.microsoft.com', localStorage: [spaces('first')] }] };
    const context = { pages: () => [{}], close: vi.fn(), storageState: vi.fn(async () => snapshot) };
    vi.mocked(chromium.launchPersistentContext).mockResolvedValue(context as never);
    const manager = await browser.createBrowserContext({ headless: false });
    store.clearAllLocalData();
    await expect(browser.saveAuthenticatedSession(manager.context, true)).rejects.toThrow(/session changed/i);
    expect(store.readSessionState()).toBeNull();
    await browser.closeBrowser(manager);
  });
});
