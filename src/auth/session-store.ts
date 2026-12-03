/**
 * Secure session state storage.
 * 
 * Handles reading and writing session state with:
 * - Encryption at rest
 * - Restricted file permissions
 * - Opt-in migration to OS keyring encryption
 * 
 * Session files are stored in a user-specific config directory (~/.teams-mcp-server/)
 * to ensure consistency regardless of how the server is invoked (npx, global install, etc.).
 */

import { AsyncLocalStorage } from 'node:async_hooks';
import { createHash, randomUUID } from 'node:crypto';
import fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'path';
import { setTimeout as delay } from 'node:timers/promises';
import lockfile from 'proper-lockfile';
import { encrypt, decrypt, type EncryptedData } from './crypto.js';
import { getEncryptionKey, KeyStoreError } from './key-store.js';
import { resolveTeamsPrincipal } from './session-principal.js';
import { decodeJwtPayload } from '../utils/parsers-people.js';
import { decryptStorageState } from './msal-cache-crypto.js';
import { SESSION_EXPIRY_HOURS } from '../constants.js';
import * as log from '../utils/logger.js';
import { TEAMS_ORIGINS } from '../utils/teams-url.js';

/**
 * User-specific config directory for teams-mcp-server.
 * - Windows: %APPDATA%\teams-mcp-server\
 * - macOS/Linux: ~/.teams-mcp-server/
 */
export const CONFIG_DIR = process.platform === 'win32'
  ? path.join(process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming'), 'teams-mcp-server')
  : path.join(os.homedir(), '.teams-mcp-server');
export const SESSION_STATE_PATH = path.join(CONFIG_DIR, 'session-state.json');

/** File permission mode: owner read/write only. */
const SECURE_FILE_MODE = 0o600;

const CREDENTIAL_LOCK_WAIT_MS = 2_000;
const CREDENTIAL_LOCK_POLL_MS = 20;

function hasCode(error: unknown, code: string): boolean {
  return error instanceof Error && 'code' in error && error.code === code;
}

function rethrowAfterCleanup(error: unknown, cleanup: () => void): never {
  try {
    cleanup();
  } catch (cleanupError) {
    throw new AggregateError([error, cleanupError], `Credential operation failed: ${error}; cleanup also failed: ${cleanupError}`);
  }
  throw error;
}

function withCredentialFileLock<T>(operation: () => T): T {
  fs.mkdirSync(path.dirname(CONFIG_DIR), { recursive: true, mode: 0o700 });
  // The lock is a sibling of CONFIG_DIR, so forceNew cannot delete it.
  // Do not take over based on age: a suspended writer might still own the lock.
  const deadline = performance.now() + CREDENTIAL_LOCK_WAIT_MS;
  let sleeper: Int32Array | undefined;
  let release: () => void;
  for (;;) {
    try {
      release = lockfile.lockSync(CONFIG_DIR, { realpath: false, stale: Infinity, update: 1_000 });
      break;
    } catch (error) {
      if (!hasCode(error, 'ELOCKED')) throw error;
      if (performance.now() >= deadline) {
        throw new Error(
          `Credential files are locked. If the lock persists after stopping all connector processes, remove ${CONFIG_DIR}.lock and retry.`,
          { cause: error },
        );
      }
      // Session-store callers are synchronous. Wait only on actual contention.
      sleeper ??= new Int32Array(new SharedArrayBuffer(4));
      Atomics.wait(sleeper, 0, 0, CREDENTIAL_LOCK_POLL_MS);
    }
  }
  let result: T;
  try {
    result = operation();
  } catch (error) {
    rethrowAfterCleanup(error, release);
  }
  try {
    release();
  } catch (error) {
    throw new Error('Credential operation completed, but its lock could not be released.', { cause: error });
  }
  return result;
}

/**
 * Ensures the config directory exists with secure permissions.
 */
export function ensureConfigDir(): void {
  fs.mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
}

/** Session state as stored by Playwright. */
export interface SessionState {
  /** Persistent profile selected by a successful interactive recovery. */
  browserProfile?: string;
  cookies: Array<{
    name: string;
    value: string;
    domain?: string;
    path?: string;
    expires?: number;
    httpOnly?: boolean;
    secure?: boolean;
    sameSite?: 'Strict' | 'Lax' | 'None';
  }>;
  origins: Array<{
    origin: string;
    localStorage: Array<{ name: string; value: string }>;
  }>;
}

export class SessionChangedError extends Error {
  constructor() { super('The Teams session changed. Retry the operation with the current account.'); }
}

interface DiskRecord {
  revision: string;
  /** Legacy records start their own lineage at their first observed revision. */
  generation?: string;
  state: EncryptedData | null;
}

export interface SessionSnapshot {
  revision: string;
  generation: string;
  identity: string | null;
  state: SessionState | null;
}

type SessionScope = Pick<SessionSnapshot, 'generation' | 'identity'>;
const expectedSession = new AsyncLocalStorage<SessionScope>();
const transaction = new AsyncLocalStorage<{ revision: string }>();
const sessionKey = new AsyncLocalStorage<{ key: Buffer | null }>();

/** Caller holds the credential-file lock through the compare and atomic replacement. */
function writeRecord(state: EncryptedData | null, generation?: string, preserveTimes?: fs.Stats): string {
  const revision = randomUUID();
  ensureConfigDir();
  const record: DiskRecord = { revision, generation: generation ?? revision, state };
  const tempPath = `${SESSION_STATE_PATH}.${revision}.tmp`;
  const fd = fs.openSync(tempPath, 'wx', SECURE_FILE_MODE);
  try {
    try {
      fs.writeFileSync(fd, JSON.stringify(record), 'utf8');
      if (process.platform !== 'win32') fs.fchmodSync(fd, SECURE_FILE_MODE);
      if (preserveTimes) fs.futimesSync(fd, preserveTimes.atime, preserveTimes.mtime);
      fs.fsyncSync(fd);
    } catch (error) {
      rethrowAfterCleanup(error, () => fs.closeSync(fd));
    }
    fs.closeSync(fd);
    fs.renameSync(tempPath, SESSION_STATE_PATH);
  } catch (error) {
    rethrowAfterCleanup(error, () => fs.rmSync(tempPath, { force: true }));
  }
  const active = transaction.getStore();
  if (active) active.revision = revision;
  return revision;
}

function readDiskRecord(): DiskRecord {
  let contents: string;
  try {
    // Atomic replacement lets a reader see a complete snapshot without waiting.
    contents = fs.readFileSync(SESSION_STATE_PATH, 'utf8');
  } catch (error) {
    if (hasCode(error, 'ENOENT')) return { revision: 'missing', state: null };
    throw error;
  }
  try {
    const record = JSON.parse(contents);
    if (typeof record?.revision === 'string' && 'state' in record) return record;
    // Legacy encrypted storageState: its ciphertext identifies this particular publication.
    return { revision: createHash('sha256').update(contents).digest('hex'), state: record };
  } catch {
    log.error('session-store', 'Saved Teams session is unreadable.');
    return { revision: createHash('sha256').update(contents).digest('hex'), state: null };
  }
}

function keyringEnabled(): boolean {
  return process.env.TEAMS_MCP_KEYRING === 'true';
}

/** Key creation is shared across profiles. Never hold a session-file lock over vault I/O. */
async function initializeEncryptionKey(revision: string, signal?: AbortSignal): Promise<Buffer> {
  const target = path.join(os.userInfo().homedir, '.teams-mcp-keyring');
  const deadline = performance.now() + CREDENTIAL_LOCK_WAIT_MS;
  let release: () => Promise<void>;
  for (;;) {
    signal?.throwIfAborted();
    try {
      release = await lockfile.lock(target, { realpath: false, stale: Infinity, update: 1_000 });
      break;
    } catch (error) {
      if (!hasCode(error, 'ELOCKED')) throw error;
      if (performance.now() >= deadline) {
        throw new KeyStoreError('KEYRING_UNAVAILABLE',
          `Credential files are locked. If the lock persists after stopping all connector processes, remove ${target}.lock and retry.`);
      }
      await delay(CREDENTIAL_LOCK_POLL_MS, undefined, { signal });
    }
  }
  try {
    signal?.throwIfAborted();
    const current = readDiskRecord();
    if (current.revision !== revision || current.state?.version === 2) throw new SessionChangedError();
    const key = await getEncryptionKey(true);
    if (!key) throw new KeyStoreError('KEYRING_KEY_ABSENT');
    return key;
  } finally {
    await release();
  }
}

function legacyPlaintext(data: EncryptedData): string | null {
  try {
    const plaintext = decrypt(data);
    const state: SessionState | null = JSON.parse(plaintext);
    return state && Array.isArray(state.cookies) && Array.isArray(state.origins) ? plaintext : null;
  } catch {
    // Ordinary snapshot reads report unusable v1 files. Do not rewrite them.
    return null;
  }
}

/** Load the vault key once per operation, never from synchronous token getters. */
export async function withSessionKeyring<T>(
  operation: () => T | Promise<T>,
  mode: 'read' | 'login' | 'reset' = 'read',
  signal?: AbortSignal,
): Promise<T> {
  signal?.throwIfAborted();
  if (!keyringEnabled()) return operation();
  const record = readDiskRecord();
  assertRevision(record.revision);
  assertGeneration(record, expectedSession.getStore());
  const encrypted = record.state;
  const plaintext = encrypted?.version === 1 && mode !== 'reset' ? legacyPlaintext(encrypted) : null;
  let key: Buffer | null = null;
  if (encrypted?.version === 2) {
    key = await getEncryptionKey(false);
    if (!key) throw new KeyStoreError('KEYRING_KEY_ABSENT');
  } else if (plaintext !== null) {
    key = await initializeEncryptionKey(record.revision, signal);
  } else if (mode !== 'read') {
    // A new sign-in may use an empty slot, but an unavailable vault is not a login failure.
    key = await getEncryptionKey(false);
  }
  signal?.throwIfAborted();
  assertSessionCurrent(record.revision);
  if (plaintext !== null && key) {
    const replacement = encrypt(plaintext, key);
    withCredentialFileLock(() => {
      assertSessionCurrent(record.revision);
      writeRecord(replacement, record.generation ?? record.revision, fs.statSync(SESSION_STATE_PATH));
    });
  }
  return sessionKey.run({ key }, operation);
}

/** Verify the currently installed key again after network or browser I/O. */
export async function prepareSessionWrite(revision: string): Promise<void> {
  if (!keyringEnabled()) return;
  const scope = sessionKey.getStore();
  if (!scope) throw new Error('Keyring session write was not prepared.');
  const record = readDiskRecord();
  assertRevision(record.revision, revision);
  assertGeneration(record, expectedSession.getStore());
  const key = record.state?.version === 2 ? await getEncryptionKey(false) : await initializeEncryptionKey(revision);
  if (!key) throw new KeyStoreError('KEYRING_KEY_ABSENT');
  assertSessionCurrent(revision);
  scope.key = key;
}

function openV2(data: EncryptedData): string {
  if (!keyringEnabled()) {
    throw new Error('This Teams session uses OS keyring encryption. Set TEAMS_MCP_KEYRING=true to open it.');
  }
  const key = sessionKey.getStore()?.key;
  if (!key) throw new KeyStoreError('KEYRING_KEY_ABSENT');
  try {
    return decrypt(data, key);
  } catch {
    throw new KeyStoreError('KEYRING_KEY_INVALID', 'The OS keyring key could not decrypt the saved Teams session. Restore the matching key and session file.');
  }
}

function unpack(record: DiskRecord, v2Plaintext?: string): SessionSnapshot {
  let state: SessionState | null = null;
  if (record.state) {
    const protectedPlaintext = record.state.version === 2 ? v2Plaintext ?? openV2(record.state) : undefined;
    try {
      state = JSON.parse(protectedPlaintext ?? decrypt(record.state));
      if (state) decryptStorageState(state);
    } catch {
      if (record.state.version === 2) throw new Error('The OS keyring session contains unreadable Teams data.');
      log.error('session-store', 'Saved Teams session could not be decrypted.');
      state = null;
    }
  }
  const identity = state ? resolveTeamsPrincipal(state)?.key ?? null : null;
  return { revision: record.revision, generation: record.generation ?? record.revision, identity, state: identity ? state : null };
}

/** Bind a call to its initiating generation, without holding a lock over I/O. */
export function withCurrentSession<T>(operation: (session: SessionScope) => T): T {
  const { generation, identity } = readSessionSnapshot();
  const session = { generation, identity };
  return expectedSession.run(session, () => operation(session));
}

/** Check before dispatching a request that may already hold a copied credential. */
export function assertSessionCurrent(revision?: string): void {
  const bound = expectedSession.getStore();
  if (!bound && revision === undefined) return;
  const record = readDiskRecord();
  assertRevision(record.revision, revision);
  assertGeneration(record, bound);
}

function assertGeneration(record: DiskRecord, bound: SessionScope | undefined): void {
  if (bound && (record.generation ?? record.revision) !== bound.generation) throw new SessionChangedError();
}

function assertRevision(revision: string, expected = transaction.getStore()?.revision): void {
  if (expected !== undefined && revision !== expected) throw new SessionChangedError();
}

export function readSessionSnapshot(): SessionSnapshot {
  const record = readDiskRecord();
  assertRevision(record.revision);
  const bound = expectedSession.getStore();
  assertGeneration(record, bound);
  const snapshot = unpack(record);
  if (bound && snapshot.identity !== bound.identity) throw new SessionChangedError();
  return snapshot;
}

/** Fence multi-step recovery, including transitions from HTTP to a browser.
 * Our own successful publications advance the fence; other writers never do. */
export function withSessionTransaction<T>(operation: () => T, revision = readDiskRecord().revision): T {
  const active = transaction.getStore();
  if (active) {
    assertRevision(revision, active.revision);
    return operation();
  }
  return transaction.run({ revision }, operation);
}

export function hasSessionState(): boolean {
  return readDiskRecord().state !== null;
}

/**
 * Reads the session state.
 */
export function readSessionState(): SessionState | null {
  return readSessionSnapshot().state;
}

/**
 * Writes the session state securely.
 */
export function writeSessionState(state: SessionState, expectedRevision: string, mode: 'replace' | 'update' = 'replace'): void {
  const identity = resolveTeamsPrincipal(state)?.key;
  if (!identity) throw new Error('The Teams session does not identify one account and tenant.');
  const bound = expectedSession.getStore();
  if (bound && identity !== bound.identity) throw new SessionChangedError();
  publish(state, expectedRevision, mode === 'update' ? identity : undefined);
}

/** Invalidating the last attributable credential must leave no usable session. */
export function clearSessionState(expectedRevision: string): void {
  publish(null, expectedRevision);
}

function publish(state: SessionState | null, expectedRevision: string, continuingIdentity?: string): void {
  withCredentialFileLock(() => {
    const current = readDiskRecord();
    if (current.revision !== expectedRevision) throw new SessionChangedError();
    assertRevision(current.revision);
    // Verify a protected record before allowing a replacement or clear.
    const plaintext = current.state?.version === 2 ? openV2(current.state) : undefined;
    if (continuingIdentity && unpack(current, plaintext).identity !== continuingIdentity) {
      throw new SessionChangedError();
    }
    const key = state && keyringEnabled() ? sessionKey.getStore()?.key ?? undefined : undefined;
    if (state && keyringEnabled() && !key) throw new KeyStoreError('KEYRING_KEY_ABSENT');
    const encrypted = state && encrypt(JSON.stringify(state), key);
    writeRecord(encrypted, continuingIdentity ? current.generation ?? current.revision : undefined);
  });
}

/**
 * Deletes everything stored locally: browser profile (cookies, MSAL caches,
 * every account ever signed in), session state and token cache.
 */
export function clearAllLocalData(): void {
  withCredentialFileLock(() => {
    const current = readDiskRecord();
    assertRevision(current.revision);
    if (current.state?.version === 2) openV2(current.state);
    // Keep a credential-free tombstone, even if reset started with no session.
    // A browser paused before its first save must not resurrect the old login.
    writeRecord(null);
    for (const name of fs.readdirSync(CONFIG_DIR)) {
      const target = path.join(CONFIG_DIR, name);
      if (target !== SESSION_STATE_PATH) fs.rmSync(target, { recursive: true, force: true });
    }
  });
}

/**
 * Gets the age of the session state in hours.
 */
export function getSessionAge(): number | null {
  if (!hasSessionState()) return null;
  try {
    const stats = fs.statSync(SESSION_STATE_PATH);
    return (Date.now() - stats.mtimeMs) / (1000 * 60 * 60);
  } catch (error) {
    if (hasCode(error, 'ENOENT')) return null;
    throw error;
  }
}

/**
 * Checks if session is likely expired (>12 hours old).
 */
export function isSessionLikelyExpired(): boolean {
  const age = getSessionAge();
  if (age === null) return true;
  return age > SESSION_EXPIRY_HOURS;
}


/**
 * Returns true if localStorage has a SubstrateSearch MSAL token entry.
 */
function substrateTokenStatus(
  localStorage: SessionState['origins'][number]['localStorage'] | undefined
): 'live' | 'stale' | undefined {
  let stale: 'stale' | undefined;
  for (const item of localStorage ?? []) {
    try {
      const entry = JSON.parse(item.value) as { target?: string; secret?: string };
      if (
        entry.target?.toLowerCase().includes('substratesearch') &&
        typeof entry.secret === 'string' &&
        entry.secret.startsWith('ey')
      ) {
        const exp = decodeJwtPayload(entry.secret)?.exp;
        if (typeof exp === 'number' && exp * 1000 > Date.now()) return 'live';
        stale = 'stale';
      }
    } catch {
      // ignore non-JSON localStorage values
    }
  }
  return stale;
}

/**
 * Gets the Teams origin from session state.
 * Checks multiple known Teams domains to support government clouds.
 *
 * Prefers an origin that has a SubstrateSearch token so Outlook/email and
 * Substrate search keep working when both teams.cloud.microsoft and
 * teams.microsoft.com are present in the saved session (common after the
 * New Teams host migration).
 */
export function getTeamsOrigin(state: SessionState): SessionState['origins'][number] | null {
  if (!state.origins) return null;

  let staleOrigin: SessionState['origins'][number] | undefined;
  for (const origin of state.origins) {
    if (!TEAMS_ORIGINS.includes(origin.origin)) continue;
    const status = substrateTokenStatus(origin.localStorage);
    if (status === 'live') return origin;
    if (status === 'stale') staleOrigin ??= origin;
  }
  if (staleOrigin) return staleOrigin;

  // Try known Teams origins in priority order
  for (const knownOrigin of TEAMS_ORIGINS) {
    const origin = state.origins.find(o => o.origin === knownOrigin);
    if (origin) return origin;
  }

  return null;
}
