import { spawn } from 'node:child_process';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const KEY_BYTES = 32;
const HEX_LENGTH = KEY_BYTES * 2;
const NON_HEX = /[^0-9a-f]/;
const KEYRING_TIMEOUT_MS = 10_000;
const KEYRING_LOCK_WAIT_MS = 2_000;
const KEYRING_LOCK_POLL_MS = 20;
const SUPERVISOR_GRACE_MS = 1_000;
const KEYRING_LOAD_ERROR = 'The OS keyring module could not load. Reinstall the connector with optional platform dependencies, then retry.';
const KEYRING_TIMEOUT_ERROR = 'The OS keyring did not respond in time. Unlock your keyring and retry.';
const KEYRING_LOCK_RECOVERY = 'Restart your machine to stop any pending keyring writes or helpers. With all connectors stopped, remove .teams-mcp-keyring.lock in your OS home directory. Keep the existing teams-mcp-server / credential-encryption-v2 entry.';
const KEYRING_BUSY_ERROR = `The shared OS keyring lock is busy. Retry shortly. If it persists: ${KEYRING_LOCK_RECOVERY}`;
const KEYRING_WRITE_UNKNOWN_ERROR = `The OS keyring write could not be confirmed. To prevent replacing an encryption key, the shared lock was left in place. ${KEYRING_LOCK_RECOVERY}`;
const KEYRING_LOCK_ERROR = 'The shared OS keyring lock could not be opened or removed. Check that your OS home directory is accessible and writable, then retry.';
const KEYRING_SESSION_READ_ERROR = 'Could not read the saved Teams session before setting up the OS keyring key. Check the session file permissions and retry.';

// Private exit codes distinguish results without emitting native exceptions or malformed values.
const HELPER_EXIT = {
  MISSING: 80,
  INVALID: 81,
  LOAD_ERROR: 82,
  TIMEOUT: 83,
  BUSY: 84,
  LOCK_ERROR: 85,
  SESSION_CHANGED: 86,
  SESSION_READ_ERROR: 87,
  WRITE_UNKNOWN: 88,
};
const NATIVE_MAX_OUTPUT = 4096;

// Inline CommonJS works both from compiled JS and from tsx, without a loader in the child.
const KEYRING_HELPER = `
const [, entryPoint, operation] = process.argv;

function run() {
  let Entry;
  try {
    ({ Entry } = require(entryPoint));
    if (typeof Entry !== 'function') return ${HELPER_EXIT.LOAD_ERROR};
  } catch {
    return ${HELPER_EXIT.LOAD_ERROR};
  }

  try {
    // Do not let Linux fall back to the non-persistent kernel keyring.
    const entry = new Entry('teams-mcp-server', 'credential-encryption-v2', { linux: { store: 'secret-service' } });
    let password = entry.getPassword();
    if (password === null) {
      if (operation === 'read') return ${HELPER_EXIT.MISSING};
      password = require('node:crypto').randomBytes(${KEY_BYTES}).toString('hex');
      // Tell the supervisor whether a write crossed the native boundary. A
      // killed helper cannot tell us whether a request already reached the vault.
      const { writeSync } = require('node:fs');
      if (writeSync(3, 'w') !== 1) return 1;
      entry.setPassword(password);
      if (writeSync(3, 'd') !== 1) return 1;
    } else if (typeof password !== 'string' || password.length !== ${HEX_LENGTH} || ${NON_HEX}.test(password)) {
      return ${HELPER_EXIT.INVALID};
    }
    process.stdout.write(password);
    return 0;
  } catch {
    return 1;
  }
}

process.exitCode = run();
`;

const NATIVE_ARGS = ['--input-type=commonjs', '-e', KEYRING_HELPER, '--'];

// Keep the native deadline alive when the connector exits. A writer's supervisor
// owns the lock until the native child closes; never steal an abandoned lock.
const KEYRING_SUPERVISOR = `
const { spawn } = require('node:child_process');
const { createHash } = require('node:crypto');
const { mkdir, readFile, rmdir } = require('node:fs/promises');
const { setTimeout: delay } = require('node:timers/promises');

const [, entryPoint, lockPath, sessionPath, expectedDigest, timeout] = process.argv;
const exit = ${JSON.stringify(HELPER_EXIT)};
let stopping = false;
let stopChild;

function stop() {
  stopping = true;
  stopChild?.();
}
for (const signal of ['SIGINT', 'SIGTERM', 'SIGHUP']) process.on(signal, stop);
// The connector may exit while we still own the lock. Keep pipe errors private.
process.stdout.on('error', () => {});

function native(operation) {
  return new Promise((resolve) => {
    let child;
    try {
      child = spawn(
        process.execPath,
        ${JSON.stringify(NATIVE_ARGS)}.concat(entryPoint, operation),
        { stdio: ['ignore', 'pipe', 'pipe', 'pipe'], windowsHide: true },
      );
    } catch (error) {
      if (error?.syscall !== 'spawn') throw error;
      resolve({ code: 1 });
      return;
    }
    // Node may report a failed spawn asynchronously without providing pipes.
    // No PID means no vault operation started, so releasing the lock is safe.
    if (child.pid === undefined) {
      child.once('error', () => {});
      resolve({ code: 1 });
      return;
    }
    let failure;
    let stdout = '';
    let stderrBytes = 0;
    let writeStatus = '';
    let statusUnreadable = false;
    function kill(code) {
      if (failure !== undefined) return;
      failure = code;
      child.kill('SIGKILL');
    }
    stopChild = () => kill(1);
    const timer = setTimeout(kill, Number(timeout), exit.TIMEOUT);
    child.on('error', () => { failure ??= 1; });
    child.stdout.on('error', () => kill(1));
    child.stderr.on('error', () => kill(1));
    child.stdout.on('data', (chunk) => {
      if (stdout.length + chunk.length > ${HEX_LENGTH}) kill(1);
      else stdout += chunk.toString('utf8');
    });
    child.stderr.on('data', (chunk) => {
      stderrBytes += chunk.length;
      if (stderrBytes > ${NATIVE_MAX_OUTPUT}) kill(1);
    });
    child.stdio[3].on('error', () => { statusUnreadable = true; kill(1); });
    child.stdio[3].on('data', (chunk) => {
      if (writeStatus.length + chunk.length <= 2) writeStatus += chunk.toString('latin1');
      else { statusUnreadable = true; kill(1); }
    });
    // Both the native process and its pipes must be closed before deciding that
    // its write completed or that it died before ever starting a write.
    child.once('close', (code) => {
      clearTimeout(timer);
      stopChild = undefined;
      const uncertainWrite = operation === 'create' && (statusUnreadable || (writeStatus !== '' && writeStatus !== 'wd'));
      resolve({ code: uncertainWrite ? exit.WRITE_UNKNOWN : failure ?? code ?? 1, stdout });
    });
  });
}

async function sessionStatus() {
  let digest;
  try {
    digest = createHash('sha256').update(await readFile(sessionPath)).digest('hex');
  } catch (error) {
    if (error.code !== 'ENOENT') return exit.SESSION_READ_ERROR;
    digest = 'missing';
  }
  return digest === expectedDigest ? 0 : exit.SESSION_CHANGED;
}

async function readWithoutLock(noKeyCode) {
  // A lock failure forbids creation, not access to an already-installed key.
  const existing = await native('read');
  if (existing.code === exit.MISSING) return { code: noKeyCode };
  if (existing.code !== 0) return existing;
  const code = await sessionStatus();
  return code ? { code } : existing;
}

async function run() {
  if (!lockPath) return native('read');

  const deadline = performance.now() + ${KEYRING_LOCK_WAIT_MS};
  for (;;) {
    if (stopping) return { code: 1 };
    try {
      await mkdir(lockPath, { mode: 0o700 });
      break;
    } catch (error) {
      if (error.code !== 'EEXIST') return readWithoutLock(exit.LOCK_ERROR);
      const remaining = deadline - performance.now();
      if (remaining <= 0) return stopping ? { code: 1 } : readWithoutLock(exit.BUSY);
      await delay(Math.min(remaining, ${KEYRING_LOCK_POLL_MS}));
    }
  }

  const code = await sessionStatus();
  const result = code || stopping ? { code: code || 1 } : await native('create');
  if (result.code === exit.WRITE_UNKNOWN) return result;
  try {
    await rmdir(lockPath);
  } catch {
    return { code: exit.LOCK_ERROR };
  }
  return result;
}

run().then(({ code, stdout }) => {
  process.exitCode = code;
  if (code === 0) process.stdout.write(stdout);
}, () => { process.exitCode = 1; });
`;

interface KeyCreation {
  lockTarget: string;
  sessionPath: string;
  expectedDigest: string;
}

interface HelperResult {
  code: number | null;
  stdout: string;
}

const ERROR_MESSAGES = {
  KEYRING_KEY_ABSENT: 'The OS keyring has no session encryption key. Restore the original key to read saved sessions.',
  KEYRING_KEY_INVALID: 'The OS keyring session encryption key is invalid. Restore the original 64-character lowercase hexadecimal key.',
  KEYRING_SESSION_CHANGED: 'The saved Teams session changed while setting up its OS keyring key. Retry with the current session.',
  KEYRING_UNAVAILABLE: 'The OS keyring is unavailable. Ensure your keyring is running and unlocked (Secret Service on Linux), then retry.',
};

export class KeyStoreError extends Error {
  constructor(readonly code: keyof typeof ERROR_MESSAGES, message = ERROR_MESSAGES[code]) {
    super(message);
    this.name = 'KeyStoreError';
  }
}

/** Creation is serialized across profiles and compares the raw session snapshot before writing. */
export async function getEncryptionKey(creation: false | KeyCreation): Promise<Buffer | null> {
  let entryPoint: string;
  try {
    // Resolve only on use; the native module is loaded only in the child.
    entryPoint = require.resolve('@napi-rs/keyring');
  } catch {
    throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_LOAD_ERROR);
  }

  const { code, stdout } = await runKeyring(entryPoint, creation).catch(() => {
    throw new KeyStoreError('KEYRING_UNAVAILABLE');
  });

  if (code === 0 && stdout.length === HEX_LENGTH && !NON_HEX.test(stdout)) return Buffer.from(stdout, 'hex');
  if (code === HELPER_EXIT.MISSING && !creation && stdout === '') return null;
  if (code === HELPER_EXIT.INVALID) throw new KeyStoreError('KEYRING_KEY_INVALID');
  if (code === HELPER_EXIT.SESSION_CHANGED) throw new KeyStoreError('KEYRING_SESSION_CHANGED');
  if (code === HELPER_EXIT.LOAD_ERROR) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_LOAD_ERROR);
  if (code === HELPER_EXIT.TIMEOUT) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_TIMEOUT_ERROR);
  if (code === HELPER_EXIT.BUSY) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_BUSY_ERROR);
  if (code === HELPER_EXIT.LOCK_ERROR) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_LOCK_ERROR);
  if (code === HELPER_EXIT.SESSION_READ_ERROR) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_SESSION_READ_ERROR);
  if (code === HELPER_EXIT.WRITE_UNKNOWN) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_WRITE_UNKNOWN_ERROR);
  throw new KeyStoreError('KEYRING_UNAVAILABLE');
}

function runKeyring(entryPoint: string, creation: false | KeyCreation): Promise<HelperResult> {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [
      '--input-type=commonjs', '-e', KEYRING_SUPERVISOR, '--',
      entryPoint,
      creation ? `${creation.lockTarget}.lock` : '',
      creation ? creation.sessionPath : '',
      creation ? creation.expectedDigest : '',
      String(KEYRING_TIMEOUT_MS),
    ], { detached: true, stdio: ['ignore', 'pipe', 'ignore'], windowsHide: true });
    let stdout = '';
    let failed = false;
    child.once('error', () => { failed = true; });
    child.stdout.once('error', () => { failed = true; });
    child.stdout.setEncoding('utf8').on('data', (chunk: string) => {
      if (stdout.length + chunk.length > HEX_LENGTH) failed = true;
      else if (!failed) stdout += chunk;
    });
    // The supervisor alone may stop its writer and release the lock. Bound this
    // caller's wait even if the supervisor is stuck in OS I/O or cannot reap.
    const watchdog = setTimeout(() => {
      child.unref();
      child.stdout.destroy();
      resolve({ code: HELPER_EXIT.TIMEOUT, stdout: '' });
    }, KEYRING_TIMEOUT_MS + SUPERVISOR_GRACE_MS + (creation ? KEYRING_LOCK_WAIT_MS : 0));
    child.once('close', (code) => {
      clearTimeout(watchdog);
      resolve({ code: failed ? null : code, stdout });
    });
  });
}
