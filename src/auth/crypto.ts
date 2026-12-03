/**
 * Encryption utilities for credential storage.
 *
 * Version 1 retains machine-specific key derivation for legacy sessions.
 * Version 2 uses an externally supplied key.
 */

import * as crypto from 'crypto';
import * as os from 'os';

/** Algorithm for encryption. */
const ALGORITHM = 'aes-256-gcm';
const KEY_BYTES = 32;
const IV_BYTES = 16;
const TAG_BYTES = 16;
const CIPHER_OPTIONS = { authTagLength: TAG_BYTES };

/** Salt for key derivation. */
const SALT = 'teams-mcp-credential-salt-v1';

/** Derives an encryption key from machine-specific values. */
function deriveKey(): Buffer {
  // Combine hostname and username for machine-specific key
  const machineId = `${os.hostname()}:${os.userInfo().username}`;

  return crypto.scryptSync(machineId, SALT, KEY_BYTES);
}

function requireExplicitKey(key?: Buffer): Buffer {
  if (!Buffer.isBuffer(key) || key.length !== KEY_BYTES) {
    throw new Error('Encryption version 2 requires a 32-byte key.');
  }
  return key;
}

function isHex(value: unknown, bytes?: number): value is string {
  return typeof value === 'string' &&
    (bytes === undefined ? value.length % 2 === 0 : value.length === bytes * 2) &&
    !/[^0-9a-f]/i.test(value);
}

/** Encrypted data format. */
export interface EncryptedData {
  /** Initialisation vector (hex). */
  iv: string;
  /** Encrypted content (hex). */
  content: string;
  /** Authentication tag (hex). */
  tag: string;
  /** Version marker for format compatibility. */
  version: number;
}

/**
 * Encrypts a string value.
 */
export function encrypt(plaintext: string, key?: Buffer): EncryptedData {
  const encryptionKey = key === undefined ? deriveKey() : requireExplicitKey(key);
  const iv = crypto.randomBytes(IV_BYTES);

  const cipher = crypto.createCipheriv(ALGORITHM, encryptionKey, iv, CIPHER_OPTIONS);

  let encrypted = cipher.update(plaintext, 'utf8', 'hex');
  encrypted += cipher.final('hex');
  
  const tag = cipher.getAuthTag();
  
  return {
    iv: iv.toString('hex'),
    content: encrypted,
    tag: tag.toString('hex'),
    version: key === undefined ? 1 : 2,
  };
}

/**
 * Decrypts encrypted data.
 * 
 * @throws Error if decryption fails (wrong machine, corrupted data, etc.)
 */
export function decrypt(data: EncryptedData, key?: Buffer): string {
  const { version, iv, content, tag } = data;
  if (version !== 1 && version !== 2) {
    throw new Error('Unsupported encryption version.');
  }
  // Buffer.from and the cipher can silently truncate malformed hex.
  if (!isHex(iv, IV_BYTES) || !isHex(tag, TAG_BYTES) || !isHex(content)) {
    throw new Error('Invalid encrypted data encoding or length.');
  }

  const decryptionKey = version === 1 ? deriveKey() : requireExplicitKey(key);
  const decipher = crypto.createDecipheriv(ALGORITHM, decryptionKey, Buffer.from(iv, 'hex'), CIPHER_OPTIONS);
  decipher.setAuthTag(Buffer.from(tag, 'hex'));

  let decrypted = decipher.update(content, 'hex', 'utf8');
  decrypted += decipher.final('utf8');

  return decrypted;
}
