import { execFile } from 'node:child_process';
import type { ExecFileException } from 'node:child_process';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const KEY_BYTES = 32;
const HEX_LENGTH = KEY_BYTES * 2;
const NON_HEX = /[^0-9a-f]/;
const KEYRING_TIMEOUT_MS = 10_000;
const KEYRING_LOAD_ERROR = 'The OS keyring module could not load. Reinstall the connector with optional platform dependencies, then retry.';
const KEYRING_TIMEOUT_ERROR = 'The OS keyring did not respond in time. Unlock your keyring and retry.';

// Private exit codes distinguish results without emitting native exceptions or malformed values.
const HELPER_EXIT = { MISSING: 80, INVALID: 81, LOAD_ERROR: 82 };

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
      entry.setPassword(password);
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

interface HelperResult {
  error: ExecFileException | null;
  stdout: string;
}

const ERROR_MESSAGES = {
  KEYRING_KEY_ABSENT: 'The OS keyring has no session encryption key. Restore the original key to read saved sessions.',
  KEYRING_KEY_INVALID: 'The OS keyring session encryption key is invalid. Restore the original 64-character lowercase hexadecimal key.',
  KEYRING_UNAVAILABLE: 'The OS keyring is unavailable. Ensure your keyring is running and unlocked (Secret Service on Linux), then retry.',
};

export class KeyStoreError extends Error {
  constructor(readonly code: keyof typeof ERROR_MESSAGES, message = ERROR_MESSAGES[code]) {
    super(message);
    this.name = 'KeyStoreError';
  }
}

/** The caller must hold the shared keyring lock when allowing creation. */
export async function getEncryptionKey(createIfMissing: boolean): Promise<Buffer | null> {
  let entryPoint: string;
  try {
    // Resolve only on use; the native module is loaded only in the child.
    entryPoint = require.resolve('@napi-rs/keyring');
  } catch {
    throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_LOAD_ERROR);
  }

  const { error, stdout } = await new Promise<HelperResult>((resolve) => {
    let result: HelperResult;
    const child = execFile(
      process.execPath,
      ['--input-type=commonjs', '-e', KEYRING_HELPER, '--', entryPoint, createIfMissing ? 'create' : 'read'],
      { timeout: KEYRING_TIMEOUT_MS, killSignal: 'SIGKILL', maxBuffer: 4096, windowsHide: true, encoding: 'utf8' },
      (error, stdout) => { result = { error, stdout }; },
    );
    // execFile may report an error before close. Do not release the caller's lock until the child is gone.
    child.once('close', () => resolve(result));
  }).catch(() => {
    throw new KeyStoreError('KEYRING_UNAVAILABLE');
  });

  if (!error && stdout.length === HEX_LENGTH && !NON_HEX.test(stdout)) return Buffer.from(stdout, 'hex');
  if (error?.code === HELPER_EXIT.MISSING && !createIfMissing && stdout === '') return null;
  if (error?.code === HELPER_EXIT.INVALID) throw new KeyStoreError('KEYRING_KEY_INVALID');
  if (error?.code === HELPER_EXIT.LOAD_ERROR) throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_LOAD_ERROR);
  if (error?.killed && error.signal === 'SIGKILL') throw new KeyStoreError('KEYRING_UNAVAILABLE', KEYRING_TIMEOUT_ERROR);
  throw new KeyStoreError('KEYRING_UNAVAILABLE');
}
