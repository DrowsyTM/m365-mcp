/**
 * Authentication guard utilities.
 * 
 * Provides reusable auth checks that return Result types for consistent
 * error handling across API modules.
 */

import { ErrorCode, createError, type McpError } from '../types/errors.js';
import { type Result, err, ok } from '../types/result.js';
import {
  extractMessageAuth,
  extractSkypeAuth,
  extractCsaToken,
  extractSubstrateToken,
  extractAssignmentsToken,
  extractGraphToken,
  extractSkypeSpacesToken,
  extractRegionConfig,
  type MessageAuthInfo,
  type SkypeAuthInfo,
  type RegionConfig,
} from '../auth/token-extractor.js';
import { readSessionState, readSessionSnapshot, SessionChangedError, type SessionSnapshot, type SessionState } from '../auth/session-store.js';
import { resolveTeamsPrincipal } from '../auth/session-principal.js';
import { DEFAULT_TEAMS_BASE_URL } from './api-config.js';
import { TOKEN_REFRESH_THRESHOLD_MS, ASSIGNMENTS_UNAVAILABLE_TTL_MS } from '../constants.js';
import { refreshTokensViaBrowser, refreshAssignmentsToken, refreshGraphToken } from '../auth/token-refresh.js';

// ─────────────────────────────────────────────────────────────────────────────
// Guard Types
// ─────────────────────────────────────────────────────────────────────────────

/** Authentication info for the CSA API. */
export interface CsaAuthInfo {
  auth: SkypeAuthInfo;
  csaToken: string;
}

// ─────────────────────────────────────────────────────────────────────────────
// Guard Functions
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Requires a valid Substrate token, refreshing first if it is expired or
 * within the refresh threshold. A failed refresh still returns a token that
 * has not yet expired.
 */
export async function requireSubstrateTokenAsync(): Promise<Result<string, McpError>> {
  const initial = readSessionSnapshot();
  const substrate = extractSubstrateToken(initial.state);
  if (substrate && substrate.expiry.getTime() - Date.now() >= TOKEN_REFRESH_THRESHOLD_MS) return ok(substrate.token);
  if (initial.identity) await refreshTokensViaBrowser(initial);
  const latest = readSessionSnapshot();
  if (latest.identity !== initial.identity || latest.generation !== initial.generation) throw new SessionChangedError();
  const token = extractSubstrateToken(latest.state)?.token;
  if (!token) {
    return err(createError(
      ErrorCode.AUTH_EXPIRED,
      'No valid Substrate token is available for search.',
    ));
  }
  return ok(token);
}

/**
 * Guard for an optional, on-demand token (Assignments, Graph). Returns a cached
 * token while fresh, refreshes it at most once concurrently, and briefly
 * remembers definitive access refusals so non-entitled accounts pay no repeat cost.
 */
function onDemandTokenGuard(
  extract: (state: SessionState | null) => { token: string; expiry: Date } | null,
  refresh: (origin: SessionSnapshot) => Promise<Result<void>>,
) {
  let unavailable: { generation: string; until: number; error: McpError } | undefined;
  let pending: { generation: string; promise: Promise<Result<void>> } | undefined;
  return {
    reset(): void { unavailable = undefined; },
    async require(): Promise<Result<string, McpError>> {
      const initial = readSessionSnapshot();
      const current = extract(initial.state);
      if (current && current.expiry.getTime() - Date.now() >= TOKEN_REFRESH_THRESHOLD_MS) {
        return ok(current.token);
      }
      if (unavailable?.generation === initial.generation && Date.now() < unavailable.until) {
        return current ? ok(current.token) : err(unavailable.error);
      }
      if (!pending || pending.generation !== initial.generation) {
        const promise = refresh(initial).then(result => {
          if (!result.ok && result.error.code === ErrorCode.ACCESS_DENIED) {
            unavailable = { generation: initial.generation, until: Date.now() + ASSIGNMENTS_UNAVAILABLE_TTL_MS, error: result.error };
          }
          return result;
        }).finally(() => { if (pending?.promise === promise) pending = undefined; });
        pending = { generation: initial.generation, promise };
      }
      const result = await pending.promise;
      const latest = readSessionSnapshot();
      if (latest.identity !== initial.identity || latest.generation !== initial.generation) throw new SessionChangedError();
      const token = extract(latest.state);
      if (token) return ok(token.token);
      return result.ok ? err(createError(ErrorCode.API_ERROR, 'No current token for this resource.')) : result;
    },
  };
}

const assignmentsGuard = onDemandTokenGuard(extractAssignmentsToken, refreshAssignmentsToken);
const graphGuard = onDemandTokenGuard(extractGraphToken, refreshGraphToken);

/** Forget remembered refusals for optional resources; called on explicit login. */
export function resetAssignmentsAvailability(): void {
  assignmentsGuard.reset();
  graphGuard.reset();
}

/** Require the EDU Assignments token, preserving auth, access and transient errors. */
export function requireAssignmentsTokenAsync(): Promise<Result<string, McpError>> {
  return assignmentsGuard.require();
}

/** Require a Microsoft Graph token (optional; used for file downloads). */
export function requireGraphTokenAsync(): Promise<Result<string, McpError>> {
  return graphGuard.require();
}

/**
 * Requires valid message authentication.
 * Use for chatsvc messaging APIs.
 */
export function requireMessageAuth(): Result<MessageAuthInfo, McpError> {
  const auth = extractMessageAuth();
  if (!auth) {
    return err(createError(ErrorCode.AUTH_REQUIRED, 'Teams messaging credentials are missing or invalid.'));
  }
  return ok(auth);
}

export function requireSkypeAuth(state: SessionState | null = readSessionState()): Result<SkypeAuthInfo> {
  const auth = extractSkypeAuth(state);
  return auth ? ok(auth) : err(createError(ErrorCode.AUTH_REQUIRED, 'The Teams Skype cookie is missing or invalid.'));
}

/**
 * Requires valid CSA authentication (Skype cookie + CSA token).
 * Use for favourites and team list APIs.
 */
export function requireCsaAuth(): Result<CsaAuthInfo, McpError> {
  const state = readSessionState();
  const auth = extractSkypeAuth(state);
  const csaToken = extractCsaToken(state);

  if (!auth?.skypeToken || !csaToken) {
    return err(createError(ErrorCode.AUTH_REQUIRED, auth ? 'The CSA token required for favourites is missing or expired.' : 'Teams messaging credentials required for favourites are missing or invalid.'));
  }

  return ok({ auth, csaToken });
}

/** Authentication info for Skype Spaces APIs (calendar, tags, etc.). */
export interface SkypeSpacesAuthInfo {
  skypeToken: string;
  spacesToken: string;
}

/**
 * Requires valid Skype Spaces authentication (Skype token + Spaces token).
 * Use for mt/part APIs (calendar, tags, etc.).
 */
export function requireSkypeSpacesAuth(state: SessionState | null = readSessionState()): Result<SkypeSpacesAuthInfo, McpError> {
  const auth = extractSkypeAuth(state);
  const spacesToken = extractSkypeSpacesToken(state);

  if (!auth?.skypeToken || !spacesToken) {
    return err(createError(
      ErrorCode.AUTH_REQUIRED,
      auth ? 'The Skype Spaces token is missing or expired.' : 'Teams messaging credentials are missing or invalid.',
      { suggestions: ['Call teams_login to authenticate'] }
    ));
  }

  return ok({ skypeToken: auth.skypeToken, spacesToken });
}

/** Combined Skype Spaces auth + region config for mt/part APIs. */
export interface SkypeSpacesAuthWithConfig {
  skypeToken: string;
  spacesToken: string;
  regionConfig: RegionConfig;
}

/**
 * Requires valid Skype Spaces auth AND region config in one call.
 * Use for mt/part APIs (calendar, tags, profile, etc.).
 *
 * Eliminates the repeated pattern of calling requireSkypeSpacesAuth() and
 * getRegionConfig() separately and null-checking both.
 */
export function requireSkypeSpacesAuthWithConfig(): Result<SkypeSpacesAuthWithConfig, McpError> {
  const state = readSessionState();
  const authResult = requireSkypeSpacesAuth(state);
  if (!authResult.ok) {
    return authResult;
  }
  const regionConfig = extractRegionConfig(state);
  if (!regionConfig) {
    return err(createError(
      ErrorCode.AUTH_REQUIRED,
      'Could not determine region. Please run teams_login to authenticate.',
      { suggestions: ['Call teams_login to authenticate'] }
    ));
  }
  return ok({ ...authResult.value, regionConfig });
}

// ─────────────────────────────────────────────────────────────────────────────
// Region Configuration
// ─────────────────────────────────────────────────────────────────────────────

/** Default region when session config is unavailable. */
const DEFAULT_REGION = 'amer';

/**
 * Gets the full region config (from DISCOVER-REGION-GTM) including partition
 * and URLs. Returns null if no valid session.
 */
export function getRegionConfig(): RegionConfig | null {
  return extractRegionConfig();
}

/** Gets the user's region (e.g. "amer"), falling back to 'amer'. */
export function getRegion(): string {
  return getRegionConfig()?.region ?? DEFAULT_REGION;
}

/**
 * Gets the Teams base URL (e.g. "https://teams.microsoft.com", or
 * "https://teams.microsoft.us" for GCC), falling back to the commercial default.
 */
export function getTeamsBaseUrl(): string {
  return getRegionConfig()?.teamsBaseUrl ?? DEFAULT_TEAMS_BASE_URL;
}

/**
 * Gets the CSA (chatsvcagg) region from session config.
 *
 * CSA is not always routed like chatsvc: some tenants get a country-level
 * chatsvc region (e.g. "fr") while CSA lives under the wider region ("emea").
 * DISCOVER-REGION-GTM carries the CSA URL explicitly, so prefer it and only
 * fall back to the chatsvc region when it is absent.
 */
export function getCsaRegion(): string {
  const config = getRegionConfig();
  return config?.csaServiceUrl.match(/\/api\/csa\/([a-z]+)$/)?.[1] ?? config?.region ?? DEFAULT_REGION;
}

/** API config with region and base URL for constructing API endpoints. */
export interface ApiConfig {
  region: string;
  /** Region segment for CSA URLs; may differ from the chatsvc region. */
  csaRegion: string;
  baseUrl: string;
}

/** Combined message auth + API config for chatsvc operations. */
export interface MessageAuthWithConfig {
  auth: MessageAuthInfo;
  region: string;
  baseUrl: string;
}

/**
 * Requires valid message auth AND returns API config in one call.
 * 
 * Eliminates the repeated 4-line pattern:
 * ```
 * const authResult = requireMessageAuth();
 * if (!authResult.ok) return authResult;
 * const auth = authResult.value;
 * const { region, baseUrl } = getApiConfig();
 * ```
 */
export function requireMessageAuthWithConfig(): Result<MessageAuthWithConfig, McpError> {
  const state = readSessionState();
  const auth = extractMessageAuth(state);
  if (!auth) return err(createError(ErrorCode.AUTH_REQUIRED, 'Teams messaging credentials are missing or invalid.'));
  const config = extractRegionConfig(state);
  return ok({ auth, region: config?.region ?? DEFAULT_REGION, baseUrl: config?.teamsBaseUrl ?? DEFAULT_TEAMS_BASE_URL });
}

/**
 * Gets region and base URL together for API calls.
 * 
 * Shared helper used by all API modules to avoid duplicating
 * the getRegion() + getTeamsBaseUrl() pattern.
 */
export function getApiConfig(): ApiConfig {
  const config = getRegionConfig();
  const region = config?.region ?? DEFAULT_REGION;
  return {
    region,
    csaRegion: config?.csaServiceUrl.match(/\/api\/csa\/([a-z]+)$/)?.[1] ?? region,
    baseUrl: config?.teamsBaseUrl ?? DEFAULT_TEAMS_BASE_URL,
  };
}

/**
 * Gets the tenant ID from the user's session (JWT tokens).
 * 
 * Required for building reliable Teams deep links.
 * Returns null if no valid session is available.
 */
export function getTenantId(): string | null {
  const state = readSessionState();
  return state ? resolveTeamsPrincipal(state)?.tenant ?? null : null;
}
