import { spawn, type ChildProcess } from 'node:child_process';
import { EventEmitter, once } from 'node:events';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { encrypt } from './crypto.js';
import type * as SessionStore from './session-store.js';

let home: string;
let store: typeof SessionStore;
function session(oid: string, tid = 'tenant') {
  const token = `eyJ0.${Buffer.from(JSON.stringify({ oid, tid, exp: 2_000_000_000, name: oid })).toString('base64url')}.sig`;
  return { cookies: [], origins: [{ origin: 'https://teams.microsoft.com', localStorage: [
    { name: 'substrate', value: JSON.stringify({ credentialType: 'AccessToken', realm: tid, target: 'SubstrateSearch', secret: token }) },
    { name: 'refresh', value: JSON.stringify({ credentialType: 'RefreshToken', secret: 'synthetic', clientId: 'client', homeAccountId: `${oid}.${tid}`, environment: 'login.windows.net' }) },
  ] }], browserProfile: oid };
}
const first = session('first');
const second = session('second');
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
    import { CONFIG_DIR, writeSessionState, readSessionSnapshot, clearAllLocalData } from './src/auth/session-store.ts';
    if (CONFIG_DIR !== ${JSON.stringify(store.CONFIG_DIR)}) throw new Error('Child did not use the isolated config directory');
    const state = ${JSON.stringify(second)};
    const revision = readSessionSnapshot().revision;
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
  function legacy(state: typeof first) {
    store.ensureConfigDir();
    fs.writeFileSync(store.SESSION_STATE_PATH, JSON.stringify(encrypt(JSON.stringify(state))));
  }

  it('refuses a mixed legacy session instead of pairing its bearer with another profile', async () => {
    const extractor = await import('./token-extractor.js');
    legacy({ ...first, origins: [...first.origins, ...second.origins] });
    expect(extractor.extractSubstrateToken()).toBeNull();
    expect(extractor.getUserProfile()).toBeNull();
    expect(store.readSessionSnapshot().identity).toBeNull();
  });

  it('binds later reads to the initiating account and tenant', async () => {
    legacy(first);
    const { identity } = store.readSessionSnapshot();
    expect(identity).not.toBeNull();
    await store.withCurrentSession(async () => {
      expect(store.readSessionState()).toEqual(first);
      await Promise.resolve();
      legacy(session('first', 'another-tenant'));
      expect(() => store.readSessionState()).toThrow(/session changed/i);
    });
    expect(store.readSessionSnapshot().identity).not.toBe(identity);
  });

  it.each(['reset', 'replace', 'update'])('rejects an interrupted HTTP refresh after a concurrent %s', async action => {
    legacy(first);
    const { refreshTokensViaHttp } = await import('./token-refresh-http.js');
    const winner = action === 'replace' ? second : { ...first, browserProfile: 'updated' };
    const fetch = vi.spyOn(globalThis, 'fetch').mockImplementationOnce(async () => {
      if (action === 'reset') store.clearAllLocalData();
      else if (action === 'replace') await processRunning('writeSessionState(state, revision);').exited;
      else store.writeSessionState(winner, store.readSessionSnapshot().revision);
      return Response.json({ access_token: 'minted', token_type: 'Bearer', scope: 'Files.Read', expires_in: 3600 });
    });
    await expect(refreshTokensViaHttp('graph')).rejects.toThrow(/session changed/i);
    expect(fetch).toHaveBeenCalledOnce();
    expect(store.readSessionState()).toEqual(action === 'reset' ? null : winner);
  });

  it('queues same-account resource grants without losing the first rotation or the second credential', async () => {
    const { requireGraphTokenAsync, requireAssignmentsTokenAsync } = await import('../utils/auth-guards.js');
    store.writeSessionState(first, 'missing');
    const grants: string[] = [];
    vi.spyOn(globalThis, 'fetch').mockImplementation(async (_, init) => {
      const params = new URLSearchParams(String(init?.body));
      grants.push(params.get('refresh_token')!);
      const aud = params.get('scope')!.split('/.default')[0];
      const payload = { aud, oid: 'first', tid: 'tenant', exp: Date.now() / 1000 + 3600 };
      return Response.json({ access_token: `eyJ0.${Buffer.from(JSON.stringify(payload)).toString('base64url')}.sig`,
        refresh_token: 'rotated', token_type: 'Bearer', scope: 'Read', expires_in: 3600 });
    });
    const [graph, assignments] = await Promise.all([requireGraphTokenAsync(), requireAssignmentsTokenAsync()]);
    expect(graph.ok && assignments.ok).toBe(true);
    expect(grants).toEqual(['synthetic', 'rotated']);
    const { extractGraphToken, extractAssignmentsToken } = await import('./token-extractor.js');
    expect(graph.ok && extractGraphToken()?.token).toBe(graph.ok && graph.value);
    expect(assignments.ok && extractAssignmentsToken()?.token).toBe(assignments.ok && assignments.value);
  });

  it('remembers a refused scope queued behind credential renewal, but not after reinstall', async () => {
    const { requireGraphTokenAsync, requireAssignmentsTokenAsync } = await import('../utils/auth-guards.js');
    store.writeSessionState(first, 'missing');
    const token = `eyJ0.${Buffer.from(JSON.stringify({
      oid: 'first', tid: 'tenant', aud: 'https://graph.microsoft.com', exp: Date.now() / 1000 + 3600,
    })).toString('base64url')}.sig`;
    const denied = () => Response.json({ error_description: 'AADSTS65001: Fixture consent required' }, { status: 400 });
    const fetch = vi.spyOn(globalThis, 'fetch')
      .mockImplementationOnce(async () => Response.json({ access_token: token, token_type: 'Bearer', scope: 'Read', expires_in: 3600 }))
      .mockImplementation(async () => denied());
    const [graph, assignments] = await Promise.all([requireGraphTokenAsync(), requireAssignmentsTokenAsync()]);
    expect(graph).toEqual({ ok: true, value: token });
    expect(assignments).toMatchObject({ ok: false, error: { code: 'ACCESS_DENIED' } });
    expect(await requireAssignmentsTokenAsync()).toEqual(assignments);
    expect(fetch).toHaveBeenCalledTimes(2);
    store.clearAllLocalData();
    store.writeSessionState(first, store.readSessionSnapshot().revision);
    expect(await requireAssignmentsTokenAsync()).toEqual(assignments);
    expect(fetch).toHaveBeenCalledTimes(3);
  });

  it('does not start a queued grant after reset and reinstall of the very same account', async () => {
    const { requireGraphTokenAsync, requireAssignmentsTokenAsync } = await import('../utils/auth-guards.js');
    store.writeSessionState(first, 'missing');
    const gate = new EventEmitter();
    const started = once(gate, 'started');
    const blocked = once(gate, 'release');
    const fetch = vi.spyOn(globalThis, 'fetch').mockImplementation(async () => {
      gate.emit('started');
      await blocked;
      return Response.json({ access_token: 'discarded', scope: 'Files.Read', token_type: 'Bearer', expires_in: 3600 });
    });
    const graph = requireGraphTokenAsync();
    const assignments = requireAssignmentsTokenAsync();
    await started;
    store.clearAllLocalData();
    store.writeSessionState(first, store.readSessionSnapshot().revision);
    const failures = Promise.all([expect(graph).rejects.toThrow(/session changed/i), expect(assignments).rejects.toThrow(/session changed/i)]);
    gate.emit('release');
    await failures;
    expect(fetch).toHaveBeenCalledOnce();
    expect(store.readSessionState()).toEqual(first);
  });

  it('does not join another account’s in-flight optional token refresh', async () => {
    // Import only after this test selected its isolated session directory.
    const { requireGraphTokenAsync } = await import('../utils/auth-guards.js');
    store.writeSessionState(first, 'missing');
    const gate = new EventEmitter();
    const started = once(gate, 'started');
    const blocked = once(gate, 'release');
    function response(oid: string) {
      const token = `eyJ0.${Buffer.from(JSON.stringify({
        oid, tid: 'tenant', aud: 'https://graph.microsoft.com', exp: Date.now() / 1000 + 3600,
      })).toString('base64url')}.sig`;
      return { token, body: { access_token: token, token_type: 'Bearer', scope: 'Files.Read', expires_in: 3600 } };
    }
    const secondGrant = response('second');
    vi.spyOn(globalThis, 'fetch').mockImplementationOnce(async () => {
      gate.emit('started');
      await blocked;
      return Response.json(response('first').body);
    }).mockResolvedValueOnce(Response.json(secondGrant.body));
    const original = requireGraphTokenAsync();
    await started;
    store.writeSessionState(second, store.readSessionSnapshot().revision);
    const replacement = requireGraphTokenAsync();
    gate.emit('release');
    await expect(original).rejects.toThrow(/session changed/i);
    expect(await replacement).toEqual({ ok: true, value: secondGrant.token });
  });

  it.each(['fsyncSync', 'renameSync'] as const)('preserves the last saved session when %s fails', operation => {
    store.writeSessionState(first, 'missing');
    const failure = vi.spyOn(fs, operation).mockImplementationOnce(() => {
      throw new Error('simulated storage failure');
    });
    const { revision } = store.readSessionSnapshot();
    expect(() => store.writeSessionState(second, revision)).toThrow('simulated storage failure');
    expect(store.readSessionState()).toEqual(first);
    expect(fs.readdirSync(store.CONFIG_DIR)).toEqual(['session-state.json']);
    failure.mockRestore();
    store.writeSessionState(second, revision);
    expect(store.readSessionState()).toEqual(second);
  });

  it('ignores a legacy standalone bearer and deletes it on reset', async () => {
    store.writeSessionState(first, 'missing');
    const cachePath = path.join(store.CONFIG_DIR, 'token-cache.json');
    fs.writeFileSync(cachePath, JSON.stringify(encrypt(JSON.stringify({
      substrateToken: 'previous-account', substrateTokenExpiry: Date.now() + 3600000,
    }))));
    // Import after the isolated HOME has been selected by beforeEach.
    const { requireSubstrateTokenAsync } = await import('../utils/auth-guards.js');
    const token = JSON.parse(first.origins[0].localStorage[0].value).secret;
    expect(await requireSubstrateTokenAsync()).toEqual({ ok: true, value: token });
    store.clearAllLocalData();
    expect(store.hasSessionState()).toBe(false);
    expect(store.getSessionAge()).toBeNull();
    expect(fs.existsSync(cachePath)).toBe(false);
  });

  it.skipIf(process.platform === 'win32')('preserves the credential mode under a restrictive umask', async () => {
    store.writeSessionState(first, 'missing');
    await processRunning('process.umask(0o777); writeSessionState(state, revision);').exited;
    expect(fs.statSync(store.SESSION_STATE_PATH).mode & 0o777).toBe(0o600);
    expect(store.readSessionState()).toEqual(second);
  });

  it('does not take over an old lock, but keeps the existing session readable', () => {
    store.writeSessionState(first, 'missing');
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

  it('fences a writer that started empty across another process resetting an empty session', async () => {
    const { revision } = store.readSessionSnapshot();
    await processRunning('clearAllLocalData();').exited;
    expect(() => store.writeSessionState(first, revision)).toThrow(/session changed/i);
    expect(store.hasSessionState()).toBe(false);
  });

  it('allows readers to see the old snapshot and serializes a reset behind a writer in another process', async () => {
    store.writeSessionState(first, 'missing');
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
      writeSessionState(state, revision);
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
    expect(store.hasSessionState()).toBe(false);
  }, 7_000);
});
