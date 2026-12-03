import type * as ChildProcess from 'node:child_process';
import type * as NodeModule from 'node:module';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setImmediate } from 'node:timers/promises';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { encrypt } from './crypto.js';
import { getEncryptionKey, KeyStoreError } from './key-store.js';

const boundary = vi.hoisted(() => ({
  resolve: vi.fn<(request: string) => string>(),
  deadline: 0,
}));
vi.mock('node:module', async (importOriginal) => {
  const original = await importOriginal<typeof NodeModule>();
  return {
    ...original,
    createRequire: (url: string) => {
      const realRequire = original.createRequire(url);
      return Object.assign((name: string) => realRequire(boundary.resolve(name)), { resolve: boundary.resolve });
    },
  };
});
vi.mock('node:child_process', async (importOriginal) => {
  const original = await importOriginal<typeof ChildProcess>();
  return {
    ...original,
    execFile: (
      file: string,
      args: readonly string[],
      options: ChildProcess.ExecFileOptions,
      callback: (error: ChildProcess.ExecFileException | null, stdout: string, stderr: string) => void,
    ) => original.execFile(file, args, {
      ...options, encoding: 'utf8', timeout: boundary.deadline || options.timeout,
    }, callback),
  };
});

const resolutionsAtImport = boundary.resolve.mock.calls.length;
const savedKey = 'ab'.repeat(32);
const privateDetail = 'do not surface this native store error';
const fixture = `
const fs = require('node:fs');
const path = require('node:path');
const file = (name) => path.join(__dirname, name);
const detail = ${JSON.stringify(privateDetail)};
if (fs.existsSync(file('fail-load'))) {
  process.stderr.write(detail);
  throw new Error(detail);
}
exports.Entry = class {
  constructor(service, account, options) {
    // The fake exposes only the intended persistent credential store and entry.
    if (service !== 'teams-mcp-server' || account !== 'credential-encryption-v2' ||
        options?.linux?.store !== 'secret-service') {
      throw new Error('Unknown credential store or entry');
    }
  }
  getPassword() {
    if (fs.existsSync(file('fail-read'))) throw new Error(detail);
    return fs.existsSync(file('credential')) ? fs.readFileSync(file('credential'), 'utf8') : null;
  }
  setPassword(password) {
    if (fs.existsSync(file('fail-write'))) throw new Error(detail);
    if (fs.existsSync(file('prompt'))) {
      if (process.pid === ${process.pid}) throw new Error('Fixture must not block the test runner');
      fs.writeFileSync(file('starting'), String(process.pid));
      fs.renameSync(file('starting'), file('prompt-open'));
      if (fs.existsSync(file('noisy'))) fs.writeSync(2, detail.repeat(1024));
      Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0);
    }
    fs.writeFileSync(file('credential'), password);
  }
};
`;

let directory: string;
const fixtureFile = (name: string) => join(directory, name);

beforeEach(async () => {
  boundary.deadline = 0;
  directory = await mkdtemp(join(tmpdir(), 'teams-keyring-test-'));
  const entryPoint = fixtureFile('native.cjs');
  await writeFile(entryPoint, fixture);
  boundary.resolve.mockReset().mockImplementation((name) => {
    if (name !== '@napi-rs/keyring') throw new Error('Unexpected native dependency');
    return entryPoint;
  });
});

afterEach(async () => {
  await rm(directory, { recursive: true, force: true });
});

async function expectUnavailable(action: Promise<Buffer | null>, hint: RegExp): Promise<void> {
  const failure: unknown = await action.catch((error: unknown) => error);
  expect(failure).toBeInstanceOf(KeyStoreError);
  expect(failure).toMatchObject({ code: 'KEYRING_UNAVAILABLE', message: expect.stringMatching(hint) });
  expect(failure).not.toHaveProperty('cause');
  expect(String(failure)).not.toContain(privateDetail);
}

describe('getEncryptionKey', () => {
  it('does not resolve the native binding for legacy encryption', () => {
    expect(encrypt('legacy credential').version).toBe(1);
    expect(resolutionsAtImport).toBe(0);
    expect(boundary.resolve).not.toHaveBeenCalled();
  });

  it('sanitizes both resolution and native module load failures', async () => {
    boundary.resolve.mockImplementationOnce(() => { throw new Error(privateDetail); });
    await expectUnavailable(getEncryptionKey(false), /reinstall/i);

    await writeFile(fixtureFile('fail-load'), '');
    await expectUnavailable(getEncryptionKey(false), /reinstall/i);
    await rm(fixtureFile('fail-load'));

    await writeFile(fixtureFile('credential'), savedKey);
    expect(await getEncryptionKey(false)).toEqual(Buffer.from(savedKey, 'hex'));
  });

  it('reads the current key instead of caching it', async () => {
    const replacement = 'cd'.repeat(32);
    await writeFile(fixtureFile('credential'), savedKey);
    expect(await getEncryptionKey(false)).toEqual(Buffer.from(savedKey, 'hex'));

    await writeFile(fixtureFile('credential'), replacement);
    await writeFile(fixtureFile('fail-write'), '');
    expect(await getEncryptionKey(true)).toEqual(Buffer.from(replacement, 'hex'));
  });

  it('returns null on genuine absence without writing, then creates only when allowed', async () => {
    expect(await getEncryptionKey(false)).toBeNull();
    await expect(readFile(fixtureFile('credential'))).rejects.toMatchObject({ code: 'ENOENT' });

    const created = await getEncryptionKey(true);
    const persisted = await readFile(fixtureFile('credential'), 'utf8');
    expect(persisted).toMatch(/^[0-9a-f]{64}$/);
    expect(created).toEqual(Buffer.from(persisted, 'hex'));
    expect(await getEncryptionKey(false)).toEqual(created);
  });

  it.each(['', 'ab'.repeat(31), 'ab'.repeat(32) + '\n', 'AB'.repeat(32), 'zz' + 'ab'.repeat(31)])(
    'does not replace a malformed key %#',
    async (malformed) => {
      await writeFile(fixtureFile('credential'), malformed);
      for (const createIfMissing of [false, true]) {
        const failure = getEncryptionKey(createIfMissing);
        await expect(failure).rejects.toBeInstanceOf(KeyStoreError);
        await expect(failure).rejects.toMatchObject({
          code: 'KEYRING_KEY_INVALID',
          message: expect.stringMatching(/restore/i),
        });
      }
      expect(await readFile(fixtureFile('credential'), 'utf8')).toBe(malformed);
    },
  );

  it('does not treat a credential read failure as permission to create a key', async () => {
    await writeFile(fixtureFile('fail-read'), '');
    await expectUnavailable(getEncryptionKey(true), /unlock/i);
    await expect(readFile(fixtureFile('credential'))).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it('does not return a newly generated key if storing it failed', async () => {
    await writeFile(fixtureFile('fail-write'), '');
    await expectUnavailable(getEncryptionKey(true), /unlock/i);
    expect(await getEncryptionKey(false)).toBeNull();
  });

  it('keeps the event loop responsive during a native write prompt and reaps the timed-out writer', async () => {
    boundary.deadline = 1_500;
    await writeFile(fixtureFile('prompt'), '');
    let settled = false;
    const completion = expectUnavailable(getEncryptionKey(true), /did not respond in time/i)
      .finally(() => { settled = true; });
    void completion.catch(() => {});

    try {
      const pid = await vi.waitFor(async () => Number(await readFile(fixtureFile('prompt-open'), 'utf8')));
      await setImmediate();
      expect(settled).toBe(false);
      await completion;
      expect(() => process.kill(pid, 0)).toThrow(expect.objectContaining({ code: 'ESRCH' }));
      expect(await getEncryptionKey(false)).toBeNull();
    } finally {
      await completion;
    }
  });

  it('kills and reaps a failed writer that exceeds the output limit', async () => {
    boundary.deadline = 1_500;
    await writeFile(fixtureFile('prompt'), '');
    await writeFile(fixtureFile('noisy'), '');

    await expectUnavailable(getEncryptionKey(true), /keyring is unavailable/i);
    const pid = Number(await readFile(fixtureFile('prompt-open'), 'utf8'));
    expect(() => process.kill(pid, 0)).toThrow(expect.objectContaining({ code: 'ESRCH' }));
    expect(await getEncryptionKey(false)).toBeNull();
  });
});
