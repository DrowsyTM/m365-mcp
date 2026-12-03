import { createCipheriv, createHash, hkdfSync, randomBytes } from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import lockfile from 'proper-lockfile';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { decrypt, encrypt } from './crypto.js';
import type * as SessionStore from './session-store.js';

const { getEncryptionKey } = vi.hoisted(() => ({ getEncryptionKey: vi.fn<typeof import('./key-store.js').getEncryptionKey>() }));
vi.mock('./key-store.js', async importOriginal => ({
  ...await importOriginal<typeof import('./key-store.js')>(), getEncryptionKey,
}));

const { startBrowser } = vi.hoisted(() => ({ startBrowser: vi.fn() }));
const { authenticateBrowser } = vi.hoisted(() => ({ authenticateBrowser: vi.fn() }));
vi.mock('../browser/auth.js', async importOriginal => ({
  ...await importOriginal<typeof import('../browser/auth.js')>(), ensureAuthenticated: authenticateBrowser,
}));
vi.mock('../browser/context.js', () => ({
  createBrowserContext: startBrowser, closeBrowser: vi.fn(async () => {}),
}));

const { userHome } = vi.hoisted(() => ({ userHome: vi.fn<() => string>() }));
vi.mock('node:os', async (importOriginal) => {
  const actual = await importOriginal<typeof import('node:os')>();
  return { ...actual, userInfo: () => ({ ...actual.userInfo(), homedir: userHome() }) };
});
const flag = 'TEAMS_MCP_KEYRING';
const key = Buffer.alloc(32, 1);
function session(oid: string) {
  const token = `eyJ0.${Buffer.from(JSON.stringify({ oid, tid: 'tenant', name: oid })).toString('base64url')}.fixture`;
  return { cookies: [], origins: [{ origin: 'https://teams.microsoft.com', localStorage: [{ name: 'fixture', value: JSON.stringify({ secret: token }) }] }] };
}
const first = session('first');
const second = session('second');

// Work-deployment wire format fixture, independent of the connector's writer.
function workPayload(state = first) {
  const iv = randomBytes(16);
  const cipher = createCipheriv('aes-256-gcm', key, iv);
  const content = cipher.update(JSON.stringify(state), 'utf8', 'hex') + cipher.final('hex');
  return { version: 2, iv: iv.toString('hex'), content, tag: cipher.getAuthTag().toString('hex') };
}

let home: string;
let store: typeof SessionStore;
beforeEach(async () => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'm365-keyring-session-'));
  const profileHome = path.join(home, 'profile');
  for (const name of ['HOME', 'APPDATA', 'USERPROFILE']) vi.stubEnv(name, profileHome);
  userHome.mockReturnValue(home);
  vi.stubEnv(flag, undefined);
  vi.resetModules();
  getEncryptionKey.mockReset().mockResolvedValue(key);
  startBrowser.mockReset().mockRejectedValue(new Error('Unexpected browser launch'));
  authenticateBrowser.mockReset().mockRejectedValue(new Error('Unexpected browser authentication'));
  vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new Error('Unexpected network request')));
  store = await import('./session-store.js');
  expect(path.dirname(store.CONFIG_DIR)).toBe(profileHome);
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
  fs.rmSync(home, { recursive: true, force: true });
});

function writeFixture(record: unknown) {
  store.ensureConfigDir();
  const text = JSON.stringify(record);
  fs.writeFileSync(store.SESSION_STATE_PATH, text);
  return text;
}
const readFile = () => fs.readFileSync(store.SESSION_STATE_PATH, 'utf8');

async function withMcpClient<T>(operation: (client: Client) => Promise<T>): Promise<T> {
  const server = await (await import('../server.js')).createServer();
  const client = new Client({ name: 'keyring-test', version: '1' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  try {
    await server.connect(serverTransport);
    await client.connect(clientTransport);
    return await operation(client);
  } finally {
    await client.close();
    await server.close();
  }
}

function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>(done => { resolve = done; });
  return { promise, resolve };
}

describe('opt-in OS keyring session storage', () => {
  it('does not use the keyring or rewrite a v1 session by default', () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    const { revision } = store.readSessionSnapshot();
    expect(readFile()).toBe(text);
    store.writeSessionState(second, revision);
    expect(JSON.parse(readFile()).state.version).toBe(1);
    expect(getEncryptionKey).not.toHaveBeenCalled();
  });

  it.each([false, true])('migrates authenticated v1 data and preserves its generation (wrapped: %s)', async wrapped => {
    const state = encrypt(JSON.stringify(first));
    const text = writeFixture(wrapped ? { revision: 'previous', generation: 'original', state } : state);
    const previous = wrapped ? 'previous' : createHash('sha256').update(text).digest('hex');
    const generation = wrapped ? 'original' : previous;
    vi.stubEnv(flag, 'true');
    const migrated = await store.withSessionTransaction(() => store.withSessionKeyring(() => {
      const snapshot = store.readSessionSnapshot();
      // Migration is our own publication, so the transaction can continue at the new revision.
      store.assertSessionCurrent(snapshot.revision);
      expect(store.readSessionState()).toEqual(first);
      return snapshot;
    }));
    expect(migrated).toMatchObject({ generation, state: first });
    expect(migrated.revision).not.toBe(previous);
    expect(JSON.parse(readFile())).toMatchObject({ revision: migrated.revision, generation, state: { version: 2 } });
  });

  it('migrates a mixed-account file without making either account usable', async () => {
    const mixed = { ...first, origins: [...first.origins, ...second.origins] };
    const original = JSON.stringify(mixed);
    writeFixture({ revision: 'previous', generation: 'original', state: encrypt(original) });
    vi.stubEnv(flag, 'true');
    expect(await store.withSessionKeyring(store.readSessionSnapshot)).toMatchObject({ identity: null, state: null, generation: 'original' });
    const record = JSON.parse(readFile());
    expect(record.state.version).toBe(2);
    expect(decrypt(record.state, key)).toBe(original);
  });

  it('preserves encoded MSAL entries and credential age when only the outer encryption changes', async () => {
    const client = '5e3ce6c0-2b1f-4285-8d4b-75ee78787346';
    const id = 'test-key';
    const baseKey = Buffer.alloc(32, 7);
    const nonce = Buffer.alloc(16, 9);
    const derived = createCipheriv('aes-256-gcm', Buffer.from(hkdfSync('sha256', baseKey, nonce, client, 32)), Buffer.alloc(12));
    const plain = JSON.stringify({ credentialType: 'IdToken' });
    const data = Buffer.concat([derived.update(plain, 'utf8'), derived.final(), derived.getAuthTag()]);
    const item = {
      name: `msal.2|first.tenant|login.windows.net|idtoken|${client}|tenant||`,
      value: JSON.stringify({ id, nonce: nonce.toString('base64url'), data: data.toString('base64url'), lastUpdatedAt: '1000' }),
    };
    const fixture = {
      cookies: [{ name: 'msal.cache.encryption', value: encodeURIComponent(JSON.stringify({ id, key: baseKey.toString('base64url') })) }],
      origins: [{ origin: first.origins[0].origin, localStorage: [...first.origins[0].localStorage, item] }],
    };
    const original = JSON.stringify(fixture);
    writeFixture(encrypt(original));
    const old = new Date(Date.now() - 48 * 60 * 60 * 1000);
    fs.utimesSync(store.SESSION_STATE_PATH, old, old);
    vi.stubEnv(flag, 'true');
    const state = await store.withSessionKeyring(store.readSessionState);
    expect(state?.origins[0].localStorage[1].value).toBe(plain);
    expect(decrypt(JSON.parse(readFile()).state, key)).toBe(original);
    expect(store.isSessionLikelyExpired()).toBe(true);
  });

  it.each([false, true])('blocks browser sign-in and reset when the keyring is unavailable (forceNew: %s)', async forceNew => {
    const original = forceNew ? writeFixture(encrypt(JSON.stringify(first))) : undefined;
    vi.stubEnv(flag, 'true');
    const { KeyStoreError } = await import('./key-store.js');
    getEncryptionKey.mockRejectedValue(new KeyStoreError('KEYRING_UNAVAILABLE'));
    const { loginTool } = await import('../tools/auth-tools.js');
    await expect(loginTool.handler({ forceNew })).rejects.toThrow(/OS keyring is unavailable/i);
    expect(startBrowser).not.toHaveBeenCalled();
    if (original) expect(readFile()).toBe(original);
    else expect(fs.existsSync(store.SESSION_STATE_PATH)).toBe(false);
  });

  it.each([false, true])('checks that an empty vault slot is writable before sign-in or reset (%s)', async forceNew => {
    const original = forceNew ? writeFixture(encrypt(JSON.stringify(first))) : undefined;
    const marker = path.join(store.CONFIG_DIR, 'browser-profile', 'fixture');
    if (forceNew) {
      fs.mkdirSync(path.dirname(marker));
      fs.writeFileSync(marker, 'existing profile');
    }
    vi.stubEnv(flag, 'true');
    const { KeyStoreError } = await import('./key-store.js');
    getEncryptionKey.mockImplementation(async create => {
      if (create) throw new KeyStoreError('KEYRING_UNAVAILABLE');
      return null;
    });
    const { loginTool } = await import('../tools/auth-tools.js');
    await expect(loginTool.handler({ forceNew })).rejects.toThrow(/OS keyring is unavailable/i);
    expect(startBrowser).not.toHaveBeenCalled();
    if (original) {
      expect(readFile()).toBe(original);
      expect(fs.readFileSync(marker, 'utf8')).toBe('existing profile');
    } else {
      expect(fs.existsSync(store.SESSION_STATE_PATH)).toBe(false);
    }
  });

  it.each([false, true])('preserves the profile after MCP cancels during keyring preflight (forceNew: %s)', async forceNew => {
    const original = writeFixture(encrypt(JSON.stringify(first)));
    const marker = path.join(store.CONFIG_DIR, 'browser-profile', 'fixture');
    fs.mkdirSync(path.dirname(marker));
    fs.writeFileSync(marker, 'existing profile');
    vi.stubEnv(flag, 'true');
    const entered = deferred<void>();
    const vault = deferred<Buffer>();
    getEncryptionKey.mockImplementationOnce(() => { entered.resolve(); return vault.promise; });
    await withMcpClient(async client => {
      const controller = new AbortController();
      const login = client.callTool({ name: 'm365_login', arguments: { forceNew } }, undefined, { signal: controller.signal });
      try {
        await entered.promise;
        controller.abort();
        await expect(login).rejects.toThrow(/AbortError/);
      } finally {
        vault.resolve(key);
      }
      // Drain the request after its cancellation notification and the vault response.
      await new Promise<void>(resolve => setImmediate(resolve));
      expect(startBrowser).not.toHaveBeenCalled();
      expect(readFile()).toBe(original);
      expect(fs.readFileSync(marker, 'utf8')).toBe('existing profile');
    });
  });

  it('does not retry automatic SSO after credentials could not be saved to the vault', async () => {
    const original = writeFixture(workPayload());
    vi.stubEnv(flag, 'true');
    const { KeyStoreError } = await import('./key-store.js');
    startBrowser.mockResolvedValue({ context: {}, page: {} });
    authenticateBrowser.mockRejectedValue(new KeyStoreError('KEYRING_UNAVAILABLE'));
    await withMcpClient(async client => {
      const result = await client.callTool({ name: 'teams_search', arguments: { query: 'synthetic' } });
      expect(result).toMatchObject({ isError: true, content: [{
        text: expect.stringMatching(/The OS keyring is unavailable[\s\S]*"retryable": false,\s*"suggestions": \[\]/),
      }] });
      expect(startBrowser).toHaveBeenCalledOnce();
      expect(readFile()).toBe(original);
    });
  });

  it.each([
    ['teams_get_thread', { fromUrl: 'invalid-link' }],
    ['teams_get_thread', { conversationId: '19:test@thread.v2', since: 'not-a-date' }],
    ['teams_wait_for_reply', { fromUrl: 'invalid-link' }],
    ['teams_wait_for_reply', { conversationId: '19:test@thread.v2', after: 'not-a-message-id' }],
    ['teams_wait_for_reply', { conversationId: '19:test@thread.v2', after: 'Infinity' }],
  ] as const)('rejects malformed %s input without accessing the vault', async (name, args) => {
    const original = writeFixture(encrypt(JSON.stringify(first)));
    vi.stubEnv(flag, 'true');
    getEncryptionKey.mockRejectedValue(new Error('Unexpected vault access'));
    await withMcpClient(async client => {
      const result = await client.callTool({ name, arguments: args });
      expect(result).toMatchObject({ isError: true, content: [{
        text: expect.stringContaining('"errorCode": "INVALID_INPUT"'),
      }] });
      expect(getEncryptionKey).not.toHaveBeenCalled();
      expect(readFile()).toBe(original);
    });
  });

  it.each([false, true])('reads deployed v2 without rewriting it, then writes wrapped v2 (wrapped: %s)', async wrapped => {
    const state = workPayload();
    const text = writeFixture(wrapped ? { revision: 'previous', generation: 'original', state } : state);
    expect(() => store.readSessionSnapshot()).toThrow(`Set ${flag}=true`);
    expect(readFile()).toBe(text);
    expect(getEncryptionKey).not.toHaveBeenCalled();
    vi.stubEnv(flag, 'true');
    await store.withSessionKeyring(() => {
      const snapshot = store.readSessionSnapshot();
      expect(snapshot.state).toEqual(first);
      expect(readFile()).toBe(text);
      store.writeSessionState(first, snapshot.revision, 'update');
      expect(JSON.parse(readFile())).toMatchObject({ generation: snapshot.generation, state: { version: 2 } });
      expect(store.readSessionState()).toEqual(first);
    });
    expect(getEncryptionKey).toHaveBeenCalledExactlyOnceWith(false);
  });

  it.each(['missing', 'malformed', 'wrong'])('preserves v2 records and the key when the key is %s', async problem => {
    vi.stubEnv(flag, 'true');
    const text = writeFixture({ revision: 'previous', state: workPayload() });
    if (problem === 'wrong') getEncryptionKey.mockResolvedValue(Buffer.alloc(32, 2));
    else if (problem === 'missing') getEncryptionKey.mockResolvedValue(null);
    else getEncryptionKey.mockRejectedValue(new Error('Credential key is malformed'));
    await expect(store.withSessionKeyring(store.readSessionState)).rejects.toThrow(/key/i);
    await expect(store.withSessionKeyring(() => store.writeSessionState(second, 'previous'))).rejects.toThrow(/key/i);
    await expect(store.withSessionKeyring(store.clearAllLocalData, 'reset')).rejects.toThrow(/key/i);
    expect(getEncryptionKey.mock.calls).toEqual([[false], [false], [false]]);
    expect(readFile()).toBe(text);
  });

  it('does not overwrite a protected session if the vault key disappears after a read', async () => {
    vi.stubEnv(flag, 'true');
    const text = writeFixture({ revision: 'previous', state: workPayload() });
    await expect(store.withSessionKeyring(async () => {
      const { revision } = store.readSessionSnapshot();
      getEncryptionKey.mockResolvedValue(null);
      await store.prepareSessionWrite(revision);
      store.writeSessionState(second, revision);
    })).rejects.toThrow(/no session encryption key/i);
    expect(readFile()).toBe(text);
  });

  it.each(['absent', 'changed'] as const)('does not replace the key established before reset when it is %s at save', async problem => {
    writeFixture(workPayload());
    vi.stubEnv(flag, 'true');
    await store.withSessionTransaction(() => store.withSessionKeyring(async () => {
      store.clearAllLocalData();
      const tombstone = readFile();
      const { revision } = store.readSessionSnapshot();
      const installed = problem === 'absent' ? null : Buffer.alloc(32, 2);
      getEncryptionKey.mockImplementation(async create => create ? Buffer.alloc(32, 3) : installed);
      await expect((async () => {
        await store.prepareSessionWrite(revision);
        store.writeSessionState(second, revision);
      })()).rejects.toMatchObject({
        code: problem === 'absent' ? 'KEYRING_KEY_ABSENT' : 'KEYRING_KEY_INVALID',
      });
      expect(readFile()).toBe(tombstone);
    }, 'reset'));
  });

  it.each(['replace', 'clear'])('does not migrate over a concurrent %s that won the lock', async operation => {
    const original = writeFixture({ revision: 'previous', state: encrypt(JSON.stringify(first)) });
    vi.stubEnv(flag, 'true');
    const winner = { revision: 'winner', state: operation === 'clear' ? null : encrypt(JSON.stringify(second)) };
    const { KeyStoreError } = await import('./key-store.js');
    getEncryptionKey.mockImplementationOnce(async () => {
      writeFixture(winner);
      throw new KeyStoreError('KEYRING_SESSION_CHANGED');
    });
    await expect(store.withSessionKeyring(store.readSessionSnapshot)).rejects.toThrow(/session changed/i);
    expect(JSON.parse(readFile())).toEqual(winner);
    expect(getEncryptionKey).toHaveBeenCalledExactlyOnceWith({
      lockTarget: path.join(home, '.teams-mcp-keyring'),
      sessionPath: store.SESSION_STATE_PATH,
      expectedDigest: createHash('sha256').update(original).digest('hex'),
    });
  });

  it('keeps the v1 session intact when the opted-in store is unavailable', async () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    vi.stubEnv(flag, 'true');
    getEncryptionKey.mockRejectedValueOnce(new Error('OS keyring is unavailable'));
    await expect(store.withSessionKeyring(store.readSessionState)).rejects.toThrow('OS keyring is unavailable');
    expect(readFile()).toBe(text);
  });

  it('leaves authenticated v1 data intact when publishing its migration fails', async () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    vi.stubEnv(flag, 'true');
    vi.spyOn(fs, 'renameSync').mockImplementationOnce(() => { throw new Error('simulated atomic replacement failure'); });
    await expect(store.withSessionKeyring(store.readSessionSnapshot)).rejects.toThrow('simulated atomic replacement failure');
    expect(readFile()).toBe(text);
    expect(fs.readdirSync(store.CONFIG_DIR)).toEqual(['session-state.json']);
    expect(await store.withSessionKeyring(store.readSessionState)).toEqual(first);
    expect(JSON.parse(readFile()).state.version).toBe(2);
  });

  it('allows another writer to win the session-file lock while the vault waits', async () => {
    writeFixture({ revision: 'previous', state: encrypt(JSON.stringify(first)) });
    vi.stubEnv(flag, 'true');
    let enter!: () => void;
    let unlock!: (value: Buffer) => void;
    const started = new Promise<void>(resolve => { enter = resolve; });
    const pending = new Promise<Buffer>(resolve => { unlock = resolve; });
    getEncryptionKey.mockImplementationOnce(() => { enter(); return pending; });
    const migration = store.withSessionKeyring(store.readSessionSnapshot);
    await started;
    const winner = { revision: 'winner', state: encrypt(JSON.stringify(second)) };
    try {
      const release = lockfile.lockSync(store.CONFIG_DIR, { realpath: false, stale: Infinity, update: 1_000 });
      try { writeFixture(winner); } finally { release(); }
    } finally {
      unlock(key);
    }
    await expect(migration).rejects.toThrow(/session changed/i);
    expect(JSON.parse(readFile())).toEqual(winner);
  });

  it('initializes the key before sign-in without publishing a session', async () => {
    vi.stubEnv(flag, 'true');
    await store.withSessionTransaction(() => store.withSessionKeyring(async () => {
      expect(fs.existsSync(store.SESSION_STATE_PATH)).toBe(false);
      expect(getEncryptionKey).toHaveBeenCalledExactlyOnceWith({
        lockTarget: path.join(home, '.teams-mcp-keyring'),
        sessionPath: store.SESSION_STATE_PATH,
        expectedDigest: 'missing',
      });
      const { revision } = store.readSessionSnapshot();
      await store.prepareSessionWrite(revision);
      store.writeSessionState(first, revision);
      expect(store.readSessionState()).toEqual(first);
    }, 'login'));
    expect(JSON.parse(readFile()).state.version).toBe(2);
  });

  it('leaves MCP discovery and policy denials responsive while a status call waits for the vault', async () => {
    writeFixture(workPayload());
    vi.stubEnv(flag, 'true');
    vi.stubEnv('TEAMS_MCP_READ_ONLY', 'true');
    let enter!: () => void;
    let unlock!: (value: Buffer) => void;
    const started = new Promise<void>(resolve => { enter = resolve; });
    const pending = new Promise<Buffer>(resolve => { unlock = resolve; });
    getEncryptionKey.mockImplementationOnce(() => { enter(); return pending; });
    const { createServer } = await import('../server.js');
    const server = await createServer();
    const client = new Client({ name: 'keyring-test', version: '1' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    await server.connect(serverTransport);
    await client.connect(clientTransport);
    const status = client.callTool({ name: 'm365_status' });
    try {
      await started;
      const { tools } = await client.listTools();
      expect(tools.some(tool => tool.name === 'm365_status')).toBe(true);
      const denied = await client.callTool({ name: 'teams_get_thread', arguments: {
        conversationId: '19:test@thread.v2', markRead: true,
      } });
      expect(denied).toMatchObject({ isError: true, content: [{
        text: expect.stringContaining('"errorCode": "ACCESS_DENIED"'),
      }] });
      expect(getEncryptionKey).toHaveBeenCalledExactlyOnceWith(false);
    } finally {
      unlock(key);
      await status.finally(async () => {
        await client.close();
        await server.close();
      });
    }
    expect(await status).toMatchObject({ content: [{ text: expect.stringContaining('"exists": true') }] });
  });
});
