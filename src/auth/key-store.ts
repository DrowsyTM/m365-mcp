import { randomBytes } from 'node:crypto';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);
const KEY_BYTES = 32;
const SERVICE = 'teams-mcp-server';
const ACCOUNT = 'credential-encryption-v2';
const KEYRING_OPTIONS = { linux: { store: 'secret-service' } } as const;

// Keep the build independent of the optional native package.
interface KeyringEntry {
  getPassword(): string | null;
  setPassword(password: string): void;
}
type EntryConstructor = new (service: string, account: string, options: typeof KEYRING_OPTIONS) => KeyringEntry;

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

function loadEntry(): EntryConstructor {
  try {
    // The native binding must not be loaded for legacy sessions.
    const keyring = require('@napi-rs/keyring') as { Entry: EntryConstructor };
    return keyring.Entry;
  } catch {
    throw new KeyStoreError('KEYRING_UNAVAILABLE', 'The OS keyring module could not load. Reinstall the connector with optional platform dependencies, then retry.');
  }
}

/** The caller must hold the shared keyring lock when allowing creation. */
export function getEncryptionKey(createIfMissing: boolean): Buffer {
  const Entry = loadEntry();
  let entry: KeyringEntry;
  let password: string | null;
  try {
    // Do not let Linux fall back to the non-persistent kernel keyring.
    entry = new Entry(SERVICE, ACCOUNT, KEYRING_OPTIONS);
    password = entry.getPassword();
  } catch {
    throw new KeyStoreError('KEYRING_UNAVAILABLE');
  }

  if (password !== null) {
    if (typeof password !== 'string' || password.length !== KEY_BYTES * 2 || /[^0-9a-f]/.test(password)) {
      throw new KeyStoreError('KEYRING_KEY_INVALID');
    }
    return Buffer.from(password, 'hex');
  }
  if (!createIfMissing) throw new KeyStoreError('KEYRING_KEY_ABSENT');

  const key = randomBytes(KEY_BYTES);
  try {
    entry.setPassword(key.toString('hex'));
  } catch {
    throw new KeyStoreError('KEYRING_UNAVAILABLE');
  }
  return key;
}
