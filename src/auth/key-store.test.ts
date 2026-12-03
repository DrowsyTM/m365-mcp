import type * as ChildProcess from 'node:child_process';
import { spawn } from 'node:child_process';
import type * as NodeModule from 'node:module';
import { createHash } from 'node:crypto';
import { copyFile, mkdir, mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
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
    spawn: (
      file: string,
      args: readonly string[],
      options: ChildProcess.SpawnOptions,
    ) => original.spawn(file, boundary.deadline ? [...args.slice(0, -1), String(boundary.deadline)] : args, options),
  };
});

const resolutionsAtImport = boundary.resolve.mock.calls.length;
const savedKey = 'ab'.repeat(32);
const privateDetail = 'do not surface this native store error';
const fixture = String.raw`
const fs = require('node:fs');
const path = require('node:path');
const file = (name) => path.join(__dirname, name);
const detail = ${JSON.stringify(privateDetail)};
if (fs.existsSync(file('fail-load'))) {
  process.stderr.write(detail);
  throw new Error(detail);
}
function waitForPrompt() {
  if (process.pid === ${process.pid}) throw new Error('Fixture must not block the test runner');
  fs.writeFileSync(file('writer-supervisor'), String(process.ppid));
  fs.writeFileSync(file('starting'), String(process.pid));
  fs.renameSync(file('starting'), file('prompt-open'));
  if (fs.existsSync(file('noisy'))) fs.writeSync(2, detail.repeat(1024));
  const signal = new Int32Array(new SharedArrayBuffer(4));
  const deadline = performance.now() + (fs.existsSync(file('long-prompt')) ? 30_000 : 8_000);
  while (!fs.existsSync(file('finish-prompt'))) {
    if (performance.now() >= deadline) throw new Error(detail);
    Atomics.wait(signal, 0, 0, 10);
  }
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
    if (fs.existsSync(file('read-prompt'))) waitForPrompt();
    return fs.existsSync(file('credential')) ? fs.readFileSync(file('credential'), 'utf8') : null;
  }
  setPassword(password) {
    if (fs.existsSync(file('fail-write'))) throw new Error(detail);
    fs.appendFileSync(file('write-attempts'), process.pid + '\n');
    if (fs.existsSync(file('prompt'))) waitForPrompt();
    fs.writeFileSync(file('credential'), password);
  }
};
`;

let directory: string;
const fixtureFile = (name: string) => join(directory, name);
const creation = (expectedDigest = 'missing') => ({
  lockTarget: fixtureFile('shared-keyring'),
  sessionPath: fixtureFile('session-state.json'),
  expectedDigest,
});
const lockPath = () => creation().lockTarget + '.lock';

async function startConnector(createKey = true) {
  const moduleDir = fixtureFile('node_modules/@napi-rs/keyring');
  await mkdir(moduleDir, { recursive: true });
  await writeFile(join(moduleDir, 'package.json'), '{"main":"index.cjs"}');
  await writeFile(join(moduleDir, 'index.cjs'), "module.exports = require('../../../native.cjs');");
  await copyFile(new URL('./key-store.ts', import.meta.url), fixtureFile('key-store.mts'));
  await writeFile(fixtureFile('connector.mjs'), `
    import { getEncryptionKey } from './key-store.mts';
    process.on('SIGTERM', () => process.exit(0));
    await getEncryptionKey(${JSON.stringify(createKey ? creation() : false)});
  `);
  const child = spawn(process.execPath, ['--import', 'tsx', fixtureFile('connector.mjs')], {
    stdio: 'ignore',
    windowsHide: true,
  });
  const closed = new Promise<{ code: number | null; signal: NodeJS.Signals | null }>((resolve, reject) => {
    child.once('close', (code, signal) => resolve({ code, signal }));
    child.once('error', reject);
  });
  return { child, closed };
}

const waitForWriter = () => vi.waitFor(async () => Number(await readFile(fixtureFile('prompt-open'), 'utf8')), {
  timeout: 3_000,
});

async function finishPrompt(): Promise<void> {
  await writeFile(fixtureFile('finish-prompt'), '');
  await vi.waitFor(async () => {
    await expect(stat(lockPath())).rejects.toMatchObject({ code: 'ENOENT' });
  });
}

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
  vi.unstubAllEnvs();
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
    expect(await getEncryptionKey(creation())).toEqual(Buffer.from(replacement, 'hex'));
  });

  it('returns null on genuine absence without writing, then creates only when allowed', async () => {
    expect(await getEncryptionKey(false)).toBeNull();
    await expect(readFile(fixtureFile('credential'))).rejects.toMatchObject({ code: 'ENOENT' });

    const created = await getEncryptionKey(creation());
    const persisted = await readFile(fixtureFile('credential'), 'utf8');
    expect(persisted).toMatch(/^[0-9a-f]{64}$/);
    expect(created).toEqual(Buffer.from(persisted, 'hex'));
    expect(await getEncryptionKey(false)).toEqual(created);
  });

  it.each(['', 'ab'.repeat(31), 'ab'.repeat(32) + '\n', 'AB'.repeat(32), 'zz' + 'ab'.repeat(31)])(
    'does not replace a malformed key %#',
    async (malformed) => {
      await writeFile(fixtureFile('credential'), malformed);
      for (const createIfMissing of [false, creation()] as const) {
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
    await expectUnavailable(getEncryptionKey(creation()), /unlock/i);
    await expect(readFile(fixtureFile('credential'))).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it('does not return a newly generated key if storing it failed', async () => {
    await writeFile(fixtureFile('fail-write'), '');
    await expectUnavailable(getEncryptionKey(creation()), /write could not be confirmed/i);
    expect(await getEncryptionKey(false)).toBeNull();
  });

  it('remains responsive and releases the lock after reaping a timed-out pre-write lookup', async () => {
    boundary.deadline = 1_500;
    await writeFile(fixtureFile('read-prompt'), '');
    let settled = false;
    const completion = expectUnavailable(getEncryptionKey(creation()), /did not respond in time/i)
      .finally(() => { settled = true; });
    void completion.catch(() => {});

    try {
      const pid = await waitForWriter();
      await setImmediate();
      expect(settled).toBe(false);
      await completion;
      expect(() => process.kill(pid, 0)).toThrow(expect.objectContaining({ code: 'ESRCH' }));
      await rm(fixtureFile('read-prompt'));
      expect(await getEncryptionKey(false)).toBeNull();
      expect(await getEncryptionKey(creation())).toBeInstanceOf(Buffer);
    } finally {
      await completion;
    }
  });

  it('reaps a timed-out write but keeps the lock until vault recovery is confirmed', async () => {
    boundary.deadline = 1_000;
    await writeFile(fixtureFile('prompt'), '');
    await expectUnavailable(getEncryptionKey(creation()), /write could not be confirmed/i);
    const pid = Number(await readFile(fixtureFile('prompt-open'), 'utf8'));
    expect(() => process.kill(pid, 0)).toThrow(expect.objectContaining({ code: 'ESRCH' }));
    expect(await getEncryptionKey(false)).toBeNull();
    await expectUnavailable(getEncryptionKey(creation()), /keyring lock.*helpers/i);
    expect(await readFile(fixtureFile('write-attempts'), 'utf8')).toBe(`${pid}\n`);
  });

  it('kills and reaps a failed writer that exceeds the output limit', async () => {
    boundary.deadline = 1_500;
    await writeFile(fixtureFile('prompt'), '');
    await writeFile(fixtureFile('noisy'), '');

    await expectUnavailable(getEncryptionKey(creation()), /write could not be confirmed/i);
    const pid = Number(await readFile(fixtureFile('prompt-open'), 'utf8'));
    expect(() => process.kill(pid, 0)).toThrow(expect.objectContaining({ code: 'ESRCH' }));
    expect(await getEncryptionKey(false)).toBeNull();
  });

  it('hashes raw session bytes and suppresses creation for stale or removed sessions', async () => {
    const snapshot = Buffer.from([0xff, 0x00, 0x7b, 0x0d, 0x0a]);
    const expectedDigest = createHash('sha256').update(snapshot).digest('hex');
    for (const current of [Buffer.from('other session'), snapshot]) {
      await writeFile(creation().sessionPath, current);
      const digest = current === snapshot ? 'missing' : expectedDigest;
      await expect(getEncryptionKey(creation(digest))).rejects.toMatchObject({ code: 'KEYRING_SESSION_CHANGED' });
      await expect(readFile(fixtureFile('write-attempts'))).rejects.toMatchObject({ code: 'ENOENT' });
    }
    const initialized = await getEncryptionKey(creation(expectedDigest));
    expect(initialized).toBeInstanceOf(Buffer);
    expect(initialized).toEqual(await getEncryptionKey(false));

    await rm(fixtureFile('credential'));
    await rm(creation().sessionPath);
    await expect(getEncryptionKey(creation(expectedDigest))).rejects.toMatchObject({ code: 'KEYRING_SESSION_CHANGED' });
    expect(await getEncryptionKey(false)).toBeNull();
  });

  it('reports lock setup and session checks as sanitized terminal failures', async () => {
    const invalid = { ...creation(), lockTarget: fixtureFile(privateDetail + '/keyring') };
    await expectUnavailable(getEncryptionKey(invalid), /keyring lock.*home directory/i);

    await mkdir(creation().sessionPath);
    await expectUnavailable(getEncryptionKey(creation()), /read.*saved teams session/i);
    await expect(readFile(fixtureFile('write-attempts'))).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it.each(['reported', 'thrown'] as const)('allows key creation to retry after a %s OS launch failure', async mode => {
    const preload = fixtureFile('failed-launch.cjs');
    await writeFile(fixtureFile('fail-launch'), '');
    await writeFile(preload, `
      const { EventEmitter } = require('node:events');
      const fs = require('node:fs');
      const { join } = require('node:path');
      const childProcess = require('node:child_process');
      const spawn = childProcess.spawn;
      childProcess.spawn = (...args) => {
        const failure = join(__dirname, 'fail-launch');
        if (!fs.existsSync(failure)) return spawn(...args);
        fs.unlinkSync(failure);
        if (${JSON.stringify(mode)} === 'thrown') {
          throw Object.assign(new Error(${JSON.stringify(privateDetail)}), { syscall: 'spawn', code: 'ENOMEM' });
        }
        const child = Object.assign(new EventEmitter(), { stdout: null, kill: () => false });
        process.nextTick(() => {
          child.emit('error', Object.assign(new Error(${JSON.stringify(privateDetail)}), { code: 'EMFILE' }));
          child.emit('close', -24);
        });
        return child;
      };
    `);
    vi.stubEnv('NODE_OPTIONS', `${process.env.NODE_OPTIONS ?? ''} --require=${JSON.stringify(preload)}`.trim());
    boundary.deadline = 150;
    await expectUnavailable(getEncryptionKey(creation()), /OS keyring is unavailable/i);
    boundary.deadline = 0;

    const installed = await getEncryptionKey(creation());
    expect(installed).toBeInstanceOf(Buffer);
    expect(installed).toEqual(await getEncryptionKey(false));
  });

  it('can read an installed key despite a leftover creation lock', async () => {
    await mkdir(lockPath());
    await writeFile(fixtureFile('credential'), savedKey);
    expect(await getEncryptionKey(creation())).toEqual(Buffer.from(savedKey, 'hex'));
    await expect(readFile(fixtureFile('write-attempts'))).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it('reuses an installed key without a writable creation-lock location', async () => {
    const inaccessible = { ...creation(), lockTarget: fixtureFile('nonexistent-home/keyring') };
    await writeFile(fixtureFile('credential'), savedKey);
    expect(await getEncryptionKey(inaccessible)).toEqual(Buffer.from(savedKey, 'hex'));
    await writeFile(creation().sessionPath, 'another session');
    await expect(getEncryptionKey(inaccessible)).rejects.toMatchObject({ code: 'KEYRING_SESSION_CHANGED' });
    await expect(readFile(fixtureFile('write-attempts'))).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it.skipIf(process.platform === 'win32')('times out and reaps a blocked vault reader after the connector exits', async () => {
    await writeFile(fixtureFile('read-prompt'), '');
    await writeFile(fixtureFile('long-prompt'), '');
    const { child, closed } = await startConnector(false);
    try {
      const pid = await waitForWriter();
      child.kill('SIGTERM');
      expect(await closed).toEqual({ code: 0, signal: null });
      await vi.waitFor(() => expect(() => process.kill(pid, 0))
        .toThrow(expect.objectContaining({ code: 'ESRCH' })), { timeout: 12_000 });
      await expect(stat(lockPath())).rejects.toMatchObject({ code: 'ENOENT' });
    } finally {
      if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL');
      await closed;
      await finishPrompt();
    }
  }, 16_000);

  it.skipIf(process.platform === 'win32').each(['SIGSTOP', 'SIGTERM', 'SIGKILL'] as const)(
    'excludes another writer while the original connector receives %s',
    async (signal) => {
      await writeFile(fixtureFile('prompt'), '');
      const { child, closed } = await startConnector();
      try {
        const writer = await waitForWriter();
        child.kill(signal);
        if (signal === 'SIGTERM') expect(await closed).toEqual({ code: 0, signal: null });
        if (signal === 'SIGKILL') expect(await closed).toEqual({ code: null, signal });

        await expectUnavailable(getEncryptionKey(creation()), /keyring lock.*helpers/i);
        expect(await readFile(fixtureFile('write-attempts'), 'utf8')).toBe(`${writer}\n`);
        await finishPrompt();
        const persisted = await readFile(fixtureFile('credential'), 'utf8');
        expect(await getEncryptionKey(creation())).toEqual(Buffer.from(persisted, 'hex'));
        expect(await readFile(fixtureFile('write-attempts'), 'utf8')).toBe(`${writer}\n`);
      } finally {
        if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL');
        await closed;
        await finishPrompt();
      }
    },
    8_000,
  );

  it.skipIf(process.platform === 'win32')('reaps the writer and releases the lock after a supervisor group signal', async () => {
    await writeFile(fixtureFile('read-prompt'), '');
    const attempt = expectUnavailable(getEncryptionKey(creation()), /keyring is unavailable/i);
    void attempt.catch(() => {});
    try {
      const pid = await waitForWriter();
      const supervisor = Number(await readFile(fixtureFile('writer-supervisor'), 'utf8'));
      expect(Number.isInteger(supervisor) && supervisor > 1).toBe(true);
      process.kill(-supervisor, 'SIGTERM');
      await attempt;
      expect(() => process.kill(pid, 0)).toThrow(expect.objectContaining({ code: 'ESRCH' }));
      await rm(fixtureFile('read-prompt'));
      expect(await getEncryptionKey(false)).toBeNull();
      expect(await getEncryptionKey(creation())).toBeInstanceOf(Buffer);
    } finally {
      await finishPrompt();
      await attempt;
    }
  });
});
