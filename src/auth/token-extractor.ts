/**
 * Token extraction from session state.
 * 
 * Extracts various authentication tokens from Playwright's saved session state.
 * Teams stores MSAL tokens in localStorage; we parse these to get bearer tokens
 * for various APIs (Substrate search, chatsvc messaging, etc.).
 */

import {
  readSessionState,
  writeSessionState,
  prepareSessionWrite,
  clearSessionState,
  readSessionSnapshot,
  getTeamsOrigin,
  type SessionState,
} from './session-store.js';
import { belongsToPrincipal, msalCredentialKey, resolveTeamsPrincipal, teamsCookieToken } from './session-principal.js';
import { parseJwtProfile, type UserProfile } from '../utils/parsers.js';
import { decodeJwtPayload } from '../utils/parsers-people.js';
import { MRI_ORGID_PREFIX, ASSIGNMENTS_APP_ID, GRAPH_AUDIENCES } from '../constants.js';
import { parseTrustedTeamsUrl, TEAMS_ORIGINS } from '../utils/teams-url.js';

export { decodeJwtPayload };

// ============================================================================
// JWT Utilities
// ============================================================================

/**
 * Checks if a string looks like a JWT (starts with 'ey').
 */
function isJwtToken(value: unknown): value is string {
  return typeof value === 'string' && value.startsWith('ey');
}

// ============================================================================
// Session Helpers
// ============================================================================

/** Credential selection and profile selection share the exact same identity evidence. */
function* credentials(state: SessionState | null) {
  const principal = state && resolveTeamsPrincipal(state);
  if (!state || !principal) return;
  for (const origin of state.origins ?? []) {
    if (!TEAMS_ORIGINS.includes(origin.origin)) continue;
    for (const item of origin.localStorage ?? []) {
      if (!item.value?.trimStart().startsWith('{')) continue;
      let entry;
      try { entry = JSON.parse(item.value); } catch { continue; }
      if (typeof entry.secret !== 'string' || entry.credentialType === 'RefreshToken') continue;
      const payload = decodeJwtPayload(entry.secret);
      if (belongsToPrincipal(entry, payload, principal) ||
          (principal.home && msalCredentialKey(item.name)?.homeAccountId.toLowerCase() === principal.home)) {
        yield { name: item.name, entry, payload, principal };
      }
    }
  }
}

// ============================================================================
// Types
// ============================================================================

/** A JWT access token and its expiry. */
export interface SubstrateTokenInfo {
  token: string;
  expiry: Date;
}

/** The same-account Skype cookie shared by several Teams APIs. */
export interface SkypeAuthInfo {
  skypeToken: string;
  userMri: string;
}

/** Chatsvc also requires the messaging bearer cookie. */
export interface MessageAuthInfo extends SkypeAuthInfo {
  authToken: string;
}

// ============================================================================
// Token Extraction
// ============================================================================

/**
 * Longest-lived unexpired JWT among MSAL cache entries matching `match`.
 * `payload` is the decoded JWT payload of the entry's secret.
 */
function bestJwt(
  state: SessionState | null,
  match: (entry: { credentialType?: string; target?: string }, payload: Record<string, unknown>) => boolean,
): SubstrateTokenInfo | null {
  let best: SubstrateTokenInfo | null = null;
  for (const { entry, payload } of credentials(state)) {
    if (!isJwtToken(entry.secret) || !payload || typeof payload.exp !== 'number' || !match(entry, payload)) continue;
    const expiry = new Date(payload.exp * 1000);
    if (expiry.getTime() <= Date.now()) continue;
    if (!best || expiry > best.expiry) best = { token: entry.secret, expiry };
  }
  return best;
}

/**
 * Extracts the Substrate search token from session state.
 * This token is used for search and people APIs.
 *
 * The target scope containing 'SubstrateSearch' matches all known formats:
 *   - substrate.office.com/search/SubstrateSearch (old)
 *   - substrate.office.com/SubstrateSearch-Internal.ReadWrite (new)
 *   - outlook.office.com/search/SubstrateSearch-Internal.ReadWrite (some Enterprise tenants)
 * Matched case-insensitively: MSAL.js v4 can store the scope lowercased.
 */
export function extractSubstrateToken(state: SessionState | null = readSessionState()): SubstrateTokenInfo | null {
  return bestJwt(state, entry => entry.target?.toLowerCase().includes('substratesearch') ?? false);
}

/**
 * Gets Substrate token status for diagnostics.
 */
export function getSubstrateTokenStatus(state: SessionState | null = readSessionState()): {
  hasToken: boolean;
  expiresAt?: string;
  minutesRemaining?: number;
} {
  const extracted = extractSubstrateToken(state);
  if (!extracted) return { hasToken: false };
  return {
    hasToken: true,
    expiresAt: extracted.expiry.toISOString(),
    minutesRemaining: Math.round((extracted.expiry.getTime() - Date.now()) / 60000),
  };
}

// ============================================================================
// Optional Tokens (EDU Assignments, Microsoft Graph)
// ============================================================================

/**
 * Extracts the EDU Assignments API token from session state.
 *
 * This token authenticates calls to `assignments.edu.cloud.microsoft`. It is
 * minted on demand by HTTP token refresh and stored in the MSAL cache.
 * Select AccessToken entries by the JWT audience, since Microsoft Graph uses
 * the same EduAssignments permission names for a different resource.
 */
export function extractAssignmentsToken(state: SessionState | null = readSessionState()): SubstrateTokenInfo | null {
  return extractTokenByAudience([ASSIGNMENTS_APP_ID], state);
}

/**
 * Extracts a Microsoft Graph token from session state. Teams web caches one for
 * its own client; the on-demand refresh (`refreshTokensViaHttp('graph')`) renews it.
 */
export function extractGraphToken(state: SessionState | null = readSessionState()): SubstrateTokenInfo | null {
  return extractTokenByAudience(GRAPH_AUDIENCES, state);
}

/** Longest-lived unexpired AccessToken whose JWT audience is one of `audiences`. */
function extractTokenByAudience(audiences: readonly string[], state: SessionState | null): SubstrateTokenInfo | null {
  return bestJwt(state, (entry, payload) =>
    entry.credentialType === 'AccessToken' && audiences.includes(String(payload.aud)));
}

/** Remove only the rejected credential; leave other API tokens untouched. */
export async function invalidateAccessToken(token: string): Promise<void> {
  const { state, revision } = readSessionSnapshot();
  if (!state) return;
  let changed = false;
  for (const origin of state.origins) {
    if (!TEAMS_ORIGINS.includes(origin.origin)) continue;
    const keep = origin.localStorage.filter(item => {
      try { return JSON.parse(item.value).secret !== token; } catch { return true; }
    });
    if (keep.length !== origin.localStorage.length) {
      origin.localStorage = keep;
      changed = true;
    }
  }
  if (!changed) return;
  await prepareSessionWrite(revision);
  if (resolveTeamsPrincipal(state)) writeSessionState(state, revision, 'update');
  else clearSessionState(revision);
}

/**
 * Extracts the Skype Spaces API token from session state.
 *
 * This token is required for the calendar/meetings API (mt/part endpoints).
 * It has scope: https://api.spaces.skype.com/Authorization.ReadWrite
 */
export function extractSkypeSpacesToken(state: SessionState | null = readSessionState()): string | null {
  return bestJwt(state, entry => entry.target?.includes('api.spaces.skype.com') ?? false)?.token ?? null;
}

/** Region configuration from Teams discovery. */
export interface RegionConfig {
  /** Base region (e.g., "amer", "emea", "apac") - used by chatsvc, csa APIs. */
  region: string;
  /** Partition number (e.g., "02", "01") - only needed for mt/part APIs. */
  partition: string;
  /** Full region with partition (e.g., "amer-02") - for mt/part APIs. */
  regionPartition: string;
  /** Whether this tenant uses partitioned mt/part URLs. */
  hasPartition: boolean;
  
  // Full service URLs from DISCOVER-REGION-GTM (use these directly)
  /** Full middleTier URL (e.g., "https://teams.microsoft.com/api/mt/part/amer-02"). */
  middleTierUrl: string;
  /** Chat service URL base (e.g., "https://teams.microsoft.com/api/chatsvc/amer"). */
  chatServiceUrl: string;
  /** CSA service URL base (e.g., "https://teams.microsoft.com/api/csa/amer"). */
  csaServiceUrl: string;
  
  // Extracted base URLs for constructing other endpoints
  /** Teams base URL (e.g., "https://teams.microsoft.com" or "https://teams.microsoft.us" for GCC). */
  teamsBaseUrl: string;
}

function parseDiscoveryEndpoint(value: unknown): URL | null {
  if (typeof value !== 'string') return null;
  const url = parseTrustedTeamsUrl(value);
  return url && !/[?#]/.test(url.href) ? url : null;
}

/**
 * Extracts the user's region and partition from the Teams discovery config.
 * 
 * Teams stores a DISCOVER-REGION-GTM config in localStorage that contains
 * region-specific URLs for all APIs. There are two formats:
 * 
 * **Partitioned (most Enterprise tenants):**
 * - middleTier: "https://teams.microsoft.com/api/mt/part/amer-02"
 * - chatServiceAfd: "https://teams.microsoft.com/api/chatsvc/amer"
 * 
 * **Non-partitioned (some tenants, e.g., UK):**
 * - middleTier: "https://teams.microsoft.com/api/mt/emea"
 * - chatServiceAfd: "https://teams.microsoft.com/api/chatsvc/uk"
 * 
 * We use the full URLs directly from config rather than reconstructing them,
 * which ensures compatibility with GCC/GCC-High tenants that may use different
 * base URLs (e.g., teams.microsoft.us).
 */
export function extractRegionConfig(state: SessionState | null = readSessionState()): RegionConfig | null {
  const principal = state && resolveTeamsPrincipal(state);
  if (!state || !principal) return null;
  for (const item of getTeamsOrigin(state)?.localStorage ?? []) {
    if (!item.name.includes('DISCOVER-REGION-GTM')) continue;
    const owner = item.name.match(/^tmp\.auth\.v1\.(.+)\.Discover\.DISCOVER-REGION-GTM$/i)?.[1].toLowerCase().replace(/^(?:8:)?orgid:/, '');
    if (owner && owner !== principal.account && owner !== `${principal.account}.${principal.tenant}` &&
        owner !== `${principal.account}@${principal.tenant}`) continue;

    try {
      const data = JSON.parse(item.value) as { item?: Record<string, unknown> };
      const chatService = parseDiscoveryEndpoint(data.item?.chatServiceAfd);
      if (!chatService) continue;
      const teamsBaseUrl = chatService.origin;
      const middleTier = parseDiscoveryEndpoint(data.item?.middleTier);
      const csaService = parseDiscoveryEndpoint(data.item?.chatSvcAggAfd);

      // Extract region from chatServiceAfd (e.g., /api/chatsvc/amer or /api/chatsvc/uk)
      const chatMatch = chatService.pathname.match(/^\/api\/chatsvc\/([a-z]+)$/);
      if (!chatMatch) continue;
      const region = chatMatch[1];

      // Try to extract partition from middleTier if it's partitioned
      // Format: /api/mt/part/amer-02 (partitioned) or /api/mt/emea (non-partitioned)
      let partition: string | undefined;
      let regionPartition: string | undefined;
      let hasPartition = false;
      
      if (middleTier) {
        const partitionMatch = middleTier.pathname.match(/^\/api\/mt\/part\/([a-z]+)-(\d+)$/);
        if (partitionMatch) {
          hasPartition = true;
          partition = partitionMatch[2];
          regionPartition = `${partitionMatch[1]}-${partition}`;
        } else {
          // Non-partitioned format: /api/mt/emea
          const simpleMatch = middleTier.pathname.match(/^\/api\/mt\/([a-z]+)$/);
          if (simpleMatch) {
            // No partition - calendar API uses non-partitioned URL
            regionPartition = simpleMatch[1];
          }
        }
      }

      return {
        region,
        partition: partition ?? '',
        regionPartition: regionPartition ?? region,
        hasPartition,
        middleTierUrl: middleTier?.href ?? '',
        chatServiceUrl: chatService.href,
        csaServiceUrl: csaService?.href ?? `${teamsBaseUrl}/api/csa/${region}`,
        teamsBaseUrl,
      };
    } catch {
      continue;
    }
  }

  return null;
}

/**
 * Extracts authentication info needed for messaging API.
 * Unlike other APIs, messaging uses cookies rather than localStorage tokens.
 */
function selectMessageCookies(state: SessionState | null) {
  const principal = state && resolveTeamsPrincipal(state);
  if (!state || !principal) return null;
  const now = Date.now() / 1000;
  const best: Record<string, { token: string; expires: number }> = {};
  for (const cookie of state.cookies) {
    const token = teamsCookieToken(cookie);
    if (!token) continue;
    const claims = decodeJwtPayload(token);
    if (!belongsToPrincipal({}, claims, principal)) continue;
    const expires = Math.min(
      typeof claims?.exp === 'number' ? claims.exp : Infinity,
      cookie.expires !== undefined && cookie.expires >= 0 ? cookie.expires : Infinity,
    );
    if (expires <= now) continue;
    const previous = best[cookie.name];
    if (!previous || (Number.isFinite(expires) && (!Number.isFinite(previous.expires) || expires > previous.expires))) {
      best[cookie.name] = { token, expires };
    }
  }
  const skype = best.skypetoken_asm;
  const bearer = best.authtoken;
  return { skype, bearer, userMri: `${MRI_ORGID_PREFIX}${principal.account}` };
}

/** A Skype cookie is enough for APIs that use their own separate bearer. */
export function extractSkypeAuth(state: SessionState | null = readSessionState()): SkypeAuthInfo | null {
  const selected = selectMessageCookies(state);
  return selected?.skype ? { skypeToken: selected.skype.token, userMri: selected.userMri } : null;
}

export function extractMessageAuth(state: SessionState | null = readSessionState()): MessageAuthInfo | null {
  const selected = selectMessageCookies(state);
  if (!selected?.skype || !selected.bearer) return null;
  return { skypeToken: selected.skype.token, authToken: selected.bearer.token, userMri: selected.userMri };
}

/**
 * Gets messaging token status for diagnostics.
 * Availability is bounded by the earlier expiry of the two required credentials.
 */
export function getMessageAuthStatus(state: SessionState | null = readSessionState()): {
  hasToken: boolean;
  expiresAt?: string;
  minutesRemaining?: number;
} {
  const selected = selectMessageCookies(state);
  if (!selected?.skype || !selected.bearer) return { hasToken: false };
  const expires = Math.min(selected.skype.expires, selected.bearer.expires);
  if (!Number.isFinite(expires)) return { hasToken: true };
  const expiry = new Date(expires * 1000);
  return {
    hasToken: true,
    expiresAt: expiry.toISOString(),
    minutesRemaining: Math.round((expiry.getTime() - Date.now()) / 60000),
  };
}

/**
 * Extracts the CSA token for the conversationFolders API.
 * The token may be cached on another trusted Teams origin after a host migration.
 */
export function extractCsaToken(state: SessionState | null = readSessionState()): string | null {
  for (const { name, entry, payload } of credentials(state)) {
    if (name.startsWith('tmp.') || !name.includes('chatsvcagg.teams.microsoft.com')) continue;
    const expiry = Number(payload?.exp ?? entry.expiresOn) * 1000;
    if (expiry > Date.now()) return entry.secret;
  }

  return null;
}

// ============================================================================
// User Profile
// ============================================================================

/**
 * Gets the current user's profile from cached JWT tokens.
 */
export function getUserProfile(state: SessionState | null = readSessionState()): UserProfile | null {
  for (const { payload, principal } of credentials(state)) {
    const profile = payload && parseJwtProfile(payload);
    if (profile) return { ...profile, tenantId: principal.tenant };
  }
  return null;
}

/**
 * Gets user's display name from session state.
 * Only accept names from an attributable token, not arbitrary cached contacts.
 */
export function getUserDisplayName(state: SessionState | null = readSessionState()): string | null {
  return getUserProfile(state)?.displayName ?? null;
}
