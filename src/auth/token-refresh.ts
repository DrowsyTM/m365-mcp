/**
 * Token refresh orchestrator.
 * 
 * Tries HTTP-based refresh first (direct OAuth2 token endpoint call, ~100ms),
 * then falls back to headless browser refresh (~8s) if HTTP fails.
 * 
 * HTTP refresh works by extracting the MSAL refresh token from session state
 * and exchanging it for new access tokens via Azure AD's token endpoint.
 * This works identically for standard Microsoft login and corporate SSO
 * (ADFS/Okta federation) — refresh tokens are standard Azure AD tokens
 * regardless of how the user originally authenticated.
 * 
 * Browser fallback covers cases where:
 * - The refresh token has expired (typically after days/weeks of inactivity)
 * - Conditional Access policies require interactive auth
 * - The MSAL cache format has changed unexpectedly
 * 
 * First login always requires a browser — there's no refresh token to use yet.
 */

import { ErrorCode, createError } from '../types/errors.js';
import { type Result, ok, err } from '../types/result.js';
import { extractSubstrateToken } from './token-extractor.js';
import { readSessionSnapshot, withSessionTransaction, SessionChangedError, type SessionSnapshot } from './session-store.js';
import { KeyStoreError } from './key-store.js';
import { refreshTokensViaHttp, type OnDemandResource } from './token-refresh-http.js';
import { createBrowserContext, closeBrowser } from '../browser/context.js';
import { ensureAuthenticated } from '../browser/auth.js';
import * as log from '../utils/logger.js';

/** Serialize refreshes because both HTTP and browser flows replace session state. */
let refreshQueue: Promise<unknown> = Promise.resolve();
let coreRefresh: { revision: string; promise: Promise<Result<void>> } | undefined;

type RefreshOrigin = Pick<SessionSnapshot, 'identity' | 'generation'>;

function serializeRefresh<T>(refresh: () => Promise<T>, { identity, generation }: RefreshOrigin): Promise<T> {
  const run = () => {
    const current = readSessionSnapshot();
    if (current.identity !== identity || current.generation !== generation) throw new SessionChangedError();
    // Earlier grants may have rotated this account's refresh token while we waited.
    // Start from that revision, never cross a replacement or a reset/reinstall.
    return withSessionTransaction(refresh, current.revision);
  };
  const pending = refreshQueue.then(run, run);
  refreshQueue = pending.then(() => undefined, () => undefined);
  return pending;
}

/** Refresh core Teams credentials, with browser fallback. */
export function refreshTokensViaBrowser(initial = readSessionSnapshot()): Promise<Result<void>> {
  const { revision } = initial;
  if (coreRefresh?.revision === revision) return coreRefresh.promise;
  const promise = serializeRefresh(refreshCoreTokens, initial)
    .finally(() => { if (coreRefresh?.promise === promise) coreRefresh = undefined; });
  coreRefresh = { revision, promise };
  return promise;
}

/**
 * Acquire an optional resource's token on demand with a single HTTP exchange.
 * Optional features never launch a browser, refresh core credentials, or return
 * an error that would trigger the server's auto-login.
 */
function refreshOnDemandToken(resource: OnDemandResource, label: string, origin: RefreshOrigin): Promise<Result<void>> {
  return serializeRefresh(async () => {
    const result = await refreshTokensViaHttp(resource);
    if (!result.ok && (result.error.code === ErrorCode.AUTH_EXPIRED || result.error.code === ErrorCode.AUTH_REQUIRED)) {
      return err(createError(ErrorCode.AUTH_INTERACTION_REQUIRED,
        `${label} could not be authorized: ${result.error.message}`,
        { retryable: false }));
    }
    return result;
  }, origin);
}

/** Acquire the optional EDU Assignments token. */
export function refreshAssignmentsToken(origin: RefreshOrigin = readSessionSnapshot()): Promise<Result<void>> {
  return refreshOnDemandToken('assignments', 'Assignments', origin);
}

/** Acquire the optional Microsoft Graph token (used for file downloads). */
export function refreshGraphToken(origin: RefreshOrigin = readSessionSnapshot()): Promise<Result<void>> {
  return refreshOnDemandToken('graph', 'Microsoft Graph', origin);
}

async function refreshCoreTokens(): Promise<Result<void>> {
  // ── Strategy 1: HTTP refresh (fast, no browser needed) ──────────────
  // An expired access token does not block this: the MSAL refresh token in
  // session state is sufficient to acquire new resource tokens.
  const httpResult = await refreshTokensViaHttp();
  if (httpResult.ok && extractSubstrateToken()) return ok(undefined);

  const httpFailure = httpResult.ok
    ? 'HTTP refresh reported success but no valid Substrate token found'
    : `HTTP refresh failed: ${httpResult.error.message}`;
  log.warn('token-refresh', `Falling back to browser after HTTP refresh: ${httpFailure}`);

  // ── Strategy 2: Browser refresh (fallback) ──────────────────────────
  const browser = await refreshViaHeadlessBrowser();
  if (browser.ok) return browser;
  return err({ ...browser.error, message: `${httpFailure}\n${browser.error.message}` });
}

/**
 * Opens a headless browser with the persistent profile and lets MSAL
 * silently refresh tokens using its session cookies.
 */
async function refreshViaHeadlessBrowser(): Promise<Result<void>> {
  let manager: Awaited<ReturnType<typeof createBrowserContext>> | null = null;

  try {
    manager = await createBrowserContext({ headless: true });

    // headless: true fails fast if user interaction is required
    await ensureAuthenticated(manager.page, manager.context,
      msg => log.debug('token-refresh', msg), false, true);

    // ensureAuthenticated already saved the session
    await closeBrowser(manager);
    manager = null;

    if (!extractSubstrateToken()) {
      return err(createError(
        ErrorCode.AUTH_EXPIRED,
        'Browser refresh yielded no valid Substrate token.',
      ));
    }
    return ok(undefined);
  } catch (error) {
    if (manager) {
      await closeBrowser(manager).catch(() => {});
    }
    if (error instanceof SessionChangedError || error instanceof KeyStoreError) throw error;
    const message = error instanceof Error ? error.message : 'Unknown error';
    return err(createError(
      ErrorCode.UNKNOWN,
      `Token refresh via browser failed: ${message}. Call m365_login to re-authenticate.`,
    ));
  }
}
