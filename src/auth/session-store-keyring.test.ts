import { createCipheriv, createHash, randomBytes } from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import lockfile from 'proper-lockfile';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { encrypt } from './crypto.js';
import type * as SessionStore from './session-store.js';

const { getEncryptionKey } = vi.hoisted(() => ({ getEncryptionKey: vi.fn<(createIfMissing: boolean) => Buffer>() }));
vi.mock('./key-store.js', () => ({ getEncryptionKey }));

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
  getEncryptionKey.mockReset().mockReturnValue(key);
  store = await import('./session-store.js');
  expect(path.dirname(store.CONFIG_DIR)).toBe(profileHome);
});
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllEnvs();
  fs.rmSync(home, { recursive: true, force: true });
});

function writeFixture(record: unknown) {
  store.ensureConfigDir();
  const text = JSON.stringify(record);
  fs.writeFileSync(store.SESSION_STATE_PATH, text);
  return text;
}
const readFile = () => fs.readFileSync(store.SESSION_STATE_PATH, 'utf8');

describe('opt-in OS keyring session storage', () => {
  it('does not use the keyring or rewrite a v1 session by default', () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    const { revision } = store.readSessionSnapshot();
    expect(readFile()).toBe(text);
    store.writeSessionState(second, revision);
    expect(JSON.parse(readFile()).state.version).toBe(1);
    expect(getEncryptionKey).not.toHaveBeenCalled();
  });

  it.each([false, true])('migrates authenticated v1 data and preserves its generation (wrapped: %s)', wrapped => {
    const state = encrypt(JSON.stringify(first));
    const text = writeFixture(wrapped ? { revision: 'previous', generation: 'original', state } : state);
    const previous = wrapped ? 'previous' : createHash('sha256').update(text).digest('hex');
    const generation = wrapped ? 'original' : previous;
    vi.stubEnv(flag, 'true');
    const migrated = store.withSessionTransaction(() => {
      const snapshot = store.readSessionSnapshot();
      // Migration is our own publication, so the transaction can continue at the new revision.
      store.assertSessionCurrent(snapshot.revision);
      expect(store.readSessionState()).toEqual(first);
      return snapshot;
    });
    expect(migrated).toMatchObject({ generation, state: first });
    expect(migrated.revision).not.toBe(previous);
    expect(JSON.parse(readFile())).toMatchObject({ revision: migrated.revision, generation, state: { version: 2 } });
  });

  it.each([false, true])('reads deployed v2 without rewriting it, then writes wrapped v2 (wrapped: %s)', wrapped => {
    const state = workPayload();
    const text = writeFixture(wrapped ? { revision: 'previous', generation: 'original', state } : state);
    expect(() => store.readSessionSnapshot()).toThrow(`Set ${flag}=true`);
    expect(readFile()).toBe(text);
    expect(getEncryptionKey).not.toHaveBeenCalled();
    vi.stubEnv(flag, 'true');
    const snapshot = store.readSessionSnapshot();
    expect(snapshot.state).toEqual(first);
    expect(readFile()).toBe(text);
    store.writeSessionState(first, snapshot.revision, 'update');
    expect(JSON.parse(readFile())).toMatchObject({ generation: snapshot.generation, state: { version: 2 } });
    expect(store.readSessionState()).toEqual(first);
    expect(getEncryptionKey).not.toHaveBeenCalledWith(true);
  });

  it.each(['missing', 'malformed', 'wrong'])('preserves v2 records and the key when the key is %s', problem => {
    vi.stubEnv(flag, 'true');
    const text = writeFixture({ revision: 'previous', state: workPayload() });
    if (problem === 'wrong') getEncryptionKey.mockReturnValue(Buffer.alloc(32, 2));
    else getEncryptionKey.mockImplementation(() => { throw new Error(`Credential key is ${problem}`); });
    expect(() => store.readSessionState()).toThrow(/key/i);
    expect(() => store.writeSessionState(second, 'previous')).toThrow(/key/i);
    expect(() => store.clearAllLocalData()).toThrow(/key/i);
    expect(getEncryptionKey).not.toHaveBeenCalledWith(true);
    expect(readFile()).toBe(text);
  });

  it.each(['replace', 'clear'])('does not migrate over a concurrent %s that won the lock', operation => {
    const initial = encrypt(JSON.stringify(first));
    writeFixture({ revision: 'previous', state: initial });
    vi.stubEnv(flag, 'true');
    const winner = { revision: 'winner', state: operation === 'clear' ? null : encrypt(JSON.stringify(second)) };
    const acquire = lockfile.lockSync;
    vi.spyOn(lockfile, 'lockSync').mockImplementationOnce((...args) => {
      writeFixture(winner);
      return acquire(...args);
    });
    expect(() => store.readSessionSnapshot()).toThrow(/session changed/i);
    expect(JSON.parse(readFile())).toEqual(winner);
    expect(getEncryptionKey).not.toHaveBeenCalled();
  });

  it('does not initialize a shared key while another profile holds the user-wide lock', () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    vi.stubEnv(flag, 'true');
    const lockPath = path.join(home, '.teams-mcp-keyring.lock');
    fs.mkdirSync(lockPath);
    try {
      expect(() => store.readSessionSnapshot()).toThrow('Credential files are locked');
      expect(readFile()).toBe(text);
      expect(getEncryptionKey).not.toHaveBeenCalled();
    } finally {
      fs.rmdirSync(lockPath);
    }
    expect(store.readSessionState()).toEqual(first);
  });

  it('keeps the v1 session intact when the opted-in store is unavailable', () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    vi.stubEnv(flag, 'true');
    getEncryptionKey.mockImplementationOnce(() => { throw new Error('OS keyring is unavailable'); });
    expect(() => store.readSessionState()).toThrow('OS keyring is unavailable');
    expect(readFile()).toBe(text);
  });

  it('leaves authenticated v1 data intact when publishing its migration fails', () => {
    const text = writeFixture(encrypt(JSON.stringify(first)));
    vi.stubEnv(flag, 'true');
    vi.spyOn(fs, 'renameSync').mockImplementationOnce(() => { throw new Error('simulated atomic replacement failure'); });
    expect(() => store.readSessionSnapshot()).toThrow('simulated atomic replacement failure');
    expect(readFile()).toBe(text);
    expect(fs.readdirSync(store.CONFIG_DIR)).toEqual(['session-state.json']);
    expect(store.readSessionState()).toEqual(first);
    expect(JSON.parse(readFile()).state.version).toBe(2);
  });
});
