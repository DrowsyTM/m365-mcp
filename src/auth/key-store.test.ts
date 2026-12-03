import type * as NodeModule from 'node:module';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { encrypt } from './crypto.js';
import { getEncryptionKey } from './key-store.js';

const { loadKeyring, readKey, writeKey } = vi.hoisted(() => ({
  loadKeyring: vi.fn(),
  readKey: vi.fn<() => string | null>(),
  writeKey: vi.fn<(value: string) => void>(),
}));
vi.mock('node:module', async (importOriginal) => ({
  ...await importOriginal<typeof NodeModule>(),
  createRequire: () => loadKeyring,
}));

const loadsAtImport = loadKeyring.mock.calls.length;
const savedKey = 'ab'.repeat(32);
const privateDetail = 'do not surface this store error';

class Entry {
  constructor(service: string, account: string, options?: { linux?: { store?: string } }) {
    // This fake only exposes the persistent credential store for the expected entry.
    if (service !== 'teams-mcp-server' || account !== 'credential-encryption-v2' || options?.linux?.store !== 'secret-service') {
      throw new Error('Unknown credential store or entry');
    }
  }

  getPassword = readKey;
  setPassword = writeKey;
}

beforeEach(() => {
  vi.resetAllMocks();
  loadKeyring.mockReturnValue({ Entry });
  readKey.mockReturnValue(savedKey);
  writeKey.mockImplementation((value) => { readKey.mockReturnValue(value); });
});

function expectUnavailable(action: () => Buffer, hint: RegExp): void {
  let failure: unknown;
  try {
    action();
  } catch (error) {
    failure = error;
  }
  expect(failure).toMatchObject({ code: 'KEYRING_UNAVAILABLE', message: expect.stringMatching(hint) });
  expect(failure).not.toHaveProperty('cause');
  expect(String(failure)).not.toContain(privateDetail);
}

describe('getEncryptionKey', () => {
  it('loads the native binding only on use and retries after a load error', () => {
    loadKeyring.mockImplementationOnce(() => { throw new Error(privateDetail); });

    expect(encrypt('legacy credential').version).toBe(1);
    expect(loadsAtImport).toBe(0);
    expect(loadKeyring).not.toHaveBeenCalled();
    expectUnavailable(() => getEncryptionKey(false), /reinstall/i);
    expect(getEncryptionKey(false)).toEqual(Buffer.from(savedKey, 'hex'));
  });

  it('reads the current key instead of caching it', () => {
    const replacement = 'cd'.repeat(32);

    expect(getEncryptionKey(false)).toEqual(Buffer.from(savedKey, 'hex'));
    readKey.mockReturnValue(replacement);
    expect(getEncryptionKey(true)).toEqual(Buffer.from(replacement, 'hex'));
    expect(writeKey).not.toHaveBeenCalled();
  });

  it('reports absence without writing, then creates and persists a key only when allowed', () => {
    readKey.mockReturnValue(null);

    expect(() => getEncryptionKey(false)).toThrow(expect.objectContaining({ code: 'KEYRING_KEY_ABSENT' }));
    expect(writeKey).not.toHaveBeenCalled();

    const created = getEncryptionKey(true);
    expect(created).toHaveLength(32);
    expect(readKey()).toMatch(/^[0-9a-f]{64}$/);
    expect(getEncryptionKey(false)).toEqual(created);
  });

  it.each(['', 'ab'.repeat(31), 'ab'.repeat(32) + '\n', 'AB'.repeat(32), 'zz' + 'ab'.repeat(31)])(
    'does not replace a malformed key %#',
    (malformed) => {
      readKey.mockReturnValue(malformed);

      expect(() => getEncryptionKey(true)).toThrow(expect.objectContaining({
        code: 'KEYRING_KEY_INVALID',
        message: expect.stringMatching(/restore/i),
      }));
      expect(writeKey).not.toHaveBeenCalled();
    },
  );

  it('does not treat a credential read failure as permission to create a key', () => {
    readKey.mockImplementationOnce(() => { throw new Error(privateDetail); });

    expectUnavailable(() => getEncryptionKey(true), /unlock/i);
    expect(writeKey).not.toHaveBeenCalled();
    expect(getEncryptionKey(false)).toEqual(Buffer.from(savedKey, 'hex'));
  });

  it('does not return a newly generated key if storing it failed', () => {
    readKey.mockReturnValue(null);
    writeKey.mockImplementationOnce(() => { throw new Error(privateDetail); });

    expectUnavailable(() => getEncryptionKey(true), /unlock/i);
    expect(() => getEncryptionKey(false)).toThrow(expect.objectContaining({ code: 'KEYRING_KEY_ABSENT' }));
  });
});
