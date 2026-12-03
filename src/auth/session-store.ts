/**
 * Secure session state storage.
 * 
 * Handles reading and writing session state with:
 * - Encryption at rest
 * - Restricted file permissions
 * - Automatic migration from plaintext
 * 
 * Session files are stored in a user-specific config directory (~/.teams-mcp-server/)
 * to ensure consistency regardless of how the server is invoked (npx, global install, etc.).
 */

import { randomUUID } from 'node:crypto';
import fs from 'node:fs';
import * as os from 'os';
import * as path from 'path';
import lockfile from 'proper-lockfile';
import { encrypt, decrypt } from './crypto.js';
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
export const TOKEN_CACHE_PATH = path.join(CONFIG_DIR, 'token-cache.json');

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

function withCredentialFileLock(operation: () => void): void {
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
  try {
    operation();
  } catch (error) {
    rethrowAfterCleanup(error, release);
  }
  try {
    release();
  } catch (error) {
    throw new Error('Credential operation completed, but its lock could not be released.', { cause: error });
  }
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

/** Token cache structure. */
export interface TokenCache {
  substrateToken: string;
  substrateTokenExpiry: number;
  extractedAt: number;
}

/**
 * Writes data securely with encryption and file permissions.
 */
function writeSecure(filePath: string, data: unknown): void {
  fs.mkdirSync(path.dirname(CONFIG_DIR), { recursive: true, mode: 0o700 });
  withCredentialFileLock(() => {
    ensureConfigDir();
    const encrypted = encrypt(JSON.stringify(data, null, 2));
    const tempPath = `${filePath}.${randomUUID()}.tmp`;
    const fd = fs.openSync(tempPath, 'wx', SECURE_FILE_MODE);
    try {
      try {
        fs.writeFileSync(fd, JSON.stringify(encrypted, null, 2), 'utf8');
        if (process.platform !== 'win32') fs.fchmodSync(fd, SECURE_FILE_MODE);
        fs.fsyncSync(fd);
      } catch (error) {
        rethrowAfterCleanup(error, () => fs.closeSync(fd));
      }
      fs.closeSync(fd);
      fs.renameSync(tempPath, filePath);
    } catch (error) {
      rethrowAfterCleanup(error, () => fs.rmSync(tempPath, { force: true }));
    }
  });
}

/**
 * Reads and decrypts data. Returns null if missing or undecryptable
 * (different machine, corrupted).
 */
function readSecure<T>(filePath: string): T | null {
  let contents: string;
  try {
    // Atomic replacement lets a reader see a complete snapshot without waiting.
    contents = fs.readFileSync(filePath, 'utf8');
  } catch (error) {
    if (hasCode(error, 'ENOENT')) return null;
    throw error;
  }
  try {
    return JSON.parse(decrypt(JSON.parse(contents))) as T;
  } catch (error) {
    log.error('session-store', `Failed to read ${filePath}: ${error instanceof Error ? error.message : error}`);
    return null;
  }
}

function clearCredentialFiles(target: string, recursive = false): void {
  // A missing parent means neither the credential files nor their lock exist.
  try {
    fs.statSync(path.dirname(CONFIG_DIR));
  } catch (error) {
    if (hasCode(error, 'ENOENT')) return;
    throw error;
  }
  withCredentialFileLock(() => fs.rmSync(target, { force: true, recursive }));
}

/**
 * Checks if session state file exists.
 */
export function hasSessionState(): boolean {
  return fs.existsSync(SESSION_STATE_PATH);
}

/**
 * Reads the session state.
 */
export function readSessionState(): SessionState | null {
  const state = readSecure<SessionState>(SESSION_STATE_PATH);
  // Sessions saved before MSAL v4 decryption was added may still hold
  // encrypted entries next to their key cookie; decrypt them in memory.
  if (state) decryptStorageState(state);
  return state;
}

/**
 * Writes the session state securely.
 */
export function writeSessionState(state: SessionState): void {
  writeSecure(SESSION_STATE_PATH, state);
}

/**
 * Deletes the session state file.
 */
export function clearSessionState(): void {
  clearCredentialFiles(SESSION_STATE_PATH);
}

/**
 * Deletes everything stored locally: browser profile (cookies, MSAL caches,
 * every account ever signed in), session state and token cache.
 */
export function clearAllLocalData(): void {
  clearCredentialFiles(CONFIG_DIR, true);
}

/**
 * Gets the age of the session state in hours.
 */
export function getSessionAge(): number | null {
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
 * Reads the token cache.
 */
export function readTokenCache(): TokenCache | null {
  return readSecure<TokenCache>(TOKEN_CACHE_PATH);
}

/**
 * Writes the token cache securely.
 */
export function writeTokenCache(cache: TokenCache): void {
  writeSecure(TOKEN_CACHE_PATH, cache);
}

/**
 * Clears the token cache.
 */
export function clearTokenCache(): void {
  clearCredentialFiles(TOKEN_CACHE_PATH);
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
