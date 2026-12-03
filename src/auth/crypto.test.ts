/**
 * Unit tests for encryption utilities.
 */

import { createCipheriv, scryptSync } from 'node:crypto';
import { hostname, userInfo } from 'node:os';
import { describe, it, expect } from 'vitest';
import { encrypt, decrypt, type EncryptedData } from './crypto.js';

describe('encrypt/decrypt round-trip', () => {
  it('encrypts and decrypts a simple string', () => {
    const plaintext = 'hello world';
    const encrypted = encrypt(plaintext);
    const decrypted = decrypt(encrypted);
    expect(decrypted).toBe(plaintext);
  });

  it('encrypts and decrypts JSON data', () => {
    const data = JSON.stringify({ token: 'abc123', expiry: 1705850000 });
    const encrypted = encrypt(data);
    const decrypted = decrypt(encrypted);
    expect(decrypted).toBe(data);
  });

  it('encrypts and decrypts empty string', () => {
    const encrypted = encrypt('');
    const decrypted = decrypt(encrypted);
    expect(decrypted).toBe('');
  });

  it('encrypts and decrypts unicode content', () => {
    const text = 'Hello 🌍 — "quotes" & <tags>';
    const encrypted = encrypt(text);
    const decrypted = decrypt(encrypted);
    expect(decrypted).toBe(text);
  });

  it('produces different ciphertext for same plaintext (unique IV)', () => {
    const plaintext = 'same input';
    const encrypted1 = encrypt(plaintext);
    const encrypted2 = encrypt(plaintext);
    // IVs should differ, so ciphertext differs
    expect(encrypted1.iv).not.toBe(encrypted2.iv);
    expect(encrypted1.content).not.toBe(encrypted2.content);
  });
});

describe('versioned encryption', () => {
  const key = Buffer.alloc(32, 0x42);

  it('keeps reading legacy machine-bound credentials even when given a key', () => {
    const legacyKey = scryptSync(`${hostname()}:${userInfo().username}`, 'teams-mcp-credential-salt-v1', 32);
    const iv = Buffer.alloc(16, 0x31);
    const cipher = createCipheriv('aes-256-gcm', legacyKey, iv);
    const content = cipher.update('legacy credential', 'utf8', 'hex') + cipher.final('hex');
    const legacy = { version: 1, iv: iv.toString('hex'), content, tag: cipher.getAuthTag().toString('hex') };

    expect(decrypt(legacy, key)).toBe('legacy credential');
    expect(encrypt('legacy write').version).toBe(1);
  });

  it.each(['', 'credential 🌍'])('round-trips %j in version 2', (plaintext) => {
    const encrypted = encrypt(plaintext, key);

    expect(encrypted).toMatchObject({ version: 2, iv: /^[0-9a-f]{32}$/, tag: /^[0-9a-f]{32}$/ });
    expect(decrypt(encrypted, key)).toBe(plaintext);
  });

  it('rejects missing, incorrect, and incorrectly sized keys for version 2', () => {
    const encrypted = encrypt('credential', key);

    expect(() => decrypt(encrypted)).toThrow(/32-byte key/);
    expect(() => decrypt(encrypted, Buffer.alloc(31))).toThrow(/32-byte key/);
    expect(() => decrypt(encrypted, Buffer.alloc(32))).toThrow();
    expect(() => encrypt('credential', Buffer.alloc(33))).toThrow(/32-byte key/);
  });
});

describe('decrypt error handling', () => {
  it('rejects unsupported versions', () => {
    expect(() => decrypt({ ...encrypt('secret'), version: 3 })).toThrow(/unsupported encryption version/i);
  });

  it.each([1, 2])('rejects malformed version %i AES-GCM input', (version) => {
    const key = version === 2 ? Buffer.alloc(32, 0x42) : undefined;
    const encrypted = encrypt('secret', key);

    expect(() => decrypt({ ...encrypted, iv: encrypted.iv + '00' }, key)).toThrow();
    expect(() => decrypt({ ...encrypted, iv: encrypted.iv + 'zz' }, key)).toThrow();
    expect(() => decrypt({ ...encrypted, content: encrypted.content + 'z0' }, key)).toThrow();
    expect(() => decrypt({ ...encrypted, content: encrypted.content + '0' }, key)).toThrow();
    expect(() => decrypt({ ...encrypted, tag: encrypted.tag.slice(0, 24) }, key)).toThrow();
    expect(() => decrypt({ ...encrypted, tag: encrypted.tag + 'zz' }, key)).toThrow();
  });

  it('throws on tampered ciphertext', () => {
    const encrypted = encrypt('secret');
    const tampered: EncryptedData = {
      ...encrypted,
      content: encrypted.content.slice(0, -2) + (encrypted.content.endsWith('00') ? '01' : '00'),
    };
    expect(() => decrypt(tampered)).toThrow();
  });

  it('throws on tampered auth tag', () => {
    const encrypted = encrypt('secret');
    const tampered: EncryptedData = {
      ...encrypted,
      tag: encrypted.tag.slice(0, -2) + (encrypted.tag.endsWith('00') ? '01' : '00'),
    };
    expect(() => decrypt(tampered)).toThrow();
  });
});
