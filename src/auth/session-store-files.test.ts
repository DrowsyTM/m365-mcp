import { spawn, type ChildProcess } from 'node:child_process';
import { once } from 'node:events';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type * as SessionStore from './session-store.js';

let home: string;
let store: typeof SessionStore;
const first = { cookies: [], origins: [], browserProfile: 'first' };
const second = { ...first, browserProfile: 'second' };
const cache = { substrateToken: 'synthetic', substrateTokenExpiry: 1, extractedAt: 0 };
const children = new Set<ChildProcess>();

beforeEach(async () => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'm365-credential-files-'));
  vi.stubEnv('HOME', home);
  vi.stubEnv('APPDATA', home);
  vi.stubEnv('USERPROFILE', home);
  vi.resetModules();
  // CONFIG_DIR is resolved on import and must see the isolated home above.
  store = await import('./session-store.js');
  expect(path.dirname(store.CONFIG_DIR)).toBe(home);
});

afterEach(async () => {
  for (const child of children) {
    const exited = once(child, 'close');
    child.kill();
    await exited;
  }
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  fs.rmSync(home, { recursive: true, force: true });
});

// Separate Node processes share the files but not module state. IPC starts the
// second operation after the first writer has staged its replacement.
function processRunning(code: string) {
  const env = Object.fromEntries(Object.entries(process.env)
    .filter(([name]) => !['HOME', 'APPDATA', 'USERPROFILE'].includes(name.toUpperCase())));
  const child = spawn(process.execPath, ['--import', 'tsx', '--input-type=module', '-e', `
    import fs from 'node:fs';
    import { CONFIG_DIR, writeSessionState, clearAllLocalData } from './src/auth/session-store.ts';
    if (CONFIG_DIR !== ${JSON.stringify(store.CONFIG_DIR)}) throw new Error('Child did not use the isolated config directory');
    const state = ${JSON.stringify(second)};
    ${code}
  `], {
    cwd: fileURLToPath(new URL('../..', import.meta.url)),
    env: { ...env, HOME: home, APPDATA: home, USERPROFILE: home },
    stdio: ['ignore', 'ignore', 'pipe', 'ipc'],
  });
  children.add(child);
  let stderr = '';
  child.stderr?.setEncoding('utf8').on('data', (data: string) => { stderr += data; });
  const exited = once(child, 'close').then(([status, signal]) => {
    if (status !== 0) throw new Error(`Child exited (${status ?? signal}): ${stderr}`);
  });
  // A test failure can terminate the child before it awaits this result.
  child.once('close', () => children.delete(child));
  void exited.catch(() => {});
  return { child, exited };
}

describe('credential files', () => {
  it.each(['fsyncSync', 'renameSync'] as const)('preserves the last saved session when %s fails', operation => {
    store.writeSessionState(first);
    const failure = vi.spyOn(fs, operation).mockImplementationOnce(() => {
      throw new Error('simulated storage failure');
    });
    expect(() => store.writeSessionState(second)).toThrow('simulated storage failure');
    expect(store.readSessionState()).toEqual(first);
    expect(fs.readdirSync(store.CONFIG_DIR)).toEqual(['session-state.json']);
    failure.mockRestore();
    store.writeSessionState(second);
    expect(store.readSessionState()).toEqual(second);
  });

  it('keeps both files readable and clears them independently or with a full reset', () => {
    store.writeSessionState(first);
    store.writeTokenCache(cache);
    store.writeSessionState(second);
    expect(store.readSessionState()).toEqual(second);
    expect(store.readTokenCache()).toEqual(cache);
    if (process.platform !== 'win32') {
      expect(fs.statSync(store.SESSION_STATE_PATH).mode & 0o777).toBe(0o600);
      expect(fs.statSync(store.TOKEN_CACHE_PATH).mode & 0o777).toBe(0o600);
    }
    store.clearTokenCache();
    expect(store.readTokenCache()).toBeNull();
    expect(store.readSessionState()).toEqual(second);
    store.writeTokenCache(cache);
    store.clearSessionState();
    expect(store.readSessionState()).toBeNull();
    expect(store.readTokenCache()).toEqual(cache);
    store.clearAllLocalData();
    expect(fs.existsSync(store.CONFIG_DIR)).toBe(false);
    expect(store.getSessionAge()).toBeNull();
    expect(store.readTokenCache()).toBeNull();
  });

  it.skipIf(process.platform === 'win32')('preserves the credential mode under a restrictive umask', async () => {
    store.writeSessionState(first);
    await processRunning('process.umask(0o777); writeSessionState(state);').exited;
    expect(fs.statSync(store.SESSION_STATE_PATH).mode & 0o777).toBe(0o600);
    expect(store.readSessionState()).toEqual(second);
  });

  it('does not take over an old lock, but keeps the existing session readable', () => {
    store.writeSessionState(first);
    const lockPath = `${store.CONFIG_DIR}.lock`;
    fs.mkdirSync(lockPath);
    const old = new Date(Date.now() - 24 * 60 * 60 * 1000);
    fs.utimesSync(lockPath, old, old);

    expect(() => store.clearAllLocalData()).toThrow('Credential files are locked');
    expect(store.readSessionState()).toEqual(first);
    expect(fs.existsSync(lockPath)).toBe(true);

    fs.rmdirSync(lockPath);
    store.clearAllLocalData();
    expect(store.readSessionState()).toBeNull();
  });

  it('allows readers to see the old snapshot and serializes a reset behind a writer in another process', async () => {
    store.writeSessionState(first);
    const release = path.join(home, 'release');
    const writer = processRunning(`
      const rename = fs.renameSync;
      fs.renameSync = (...args) => {
        process.send('writing');
        const pause = new Int32Array(new SharedArrayBuffer(4));
        const end = Date.now() + 4_000;
        while (!fs.existsSync(${JSON.stringify(release)})) {
          if (Date.now() >= end) throw new Error('Writer was not released');
          Atomics.wait(pause, 0, 0, 10);
        }
        return rename(...args);
      };
      writeSessionState(state);
    `);
    await Promise.race([once(writer.child, 'message'), writer.exited]);
    expect(store.readSessionState()).toEqual(first);

    const reset = processRunning(`
      const wait = Atomics.wait;
      Atomics.wait = (...args) => {
        process.send('waiting');
        Atomics.wait = wait;
        return wait(...args);
      };
      clearAllLocalData();
    `);
    const contention = once(reset.child, 'message').then(([message]) => message);
    try {
      expect(await Promise.race([contention, reset.exited])).toBe('waiting');
    } finally {
      fs.writeFileSync(release, '');
    }
    await Promise.all([writer.exited, reset.exited]);
    expect(store.readSessionState()).toBeNull();
    expect(fs.existsSync(store.CONFIG_DIR)).toBe(false);
  }, 7_000);
});
