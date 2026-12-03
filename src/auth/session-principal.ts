import type { SessionState } from './session-store.js';
import { decodeJwtPayload } from '../utils/parsers-people.js';
import { TEAMS_ORIGINS } from '../utils/teams-url.js';

export interface TeamsPrincipal {
  account: string;
  tenant: string;
  home: string | undefined;
  key: string;
}

type Entry = Record<string, unknown>;

// Recognize the documented MSAL credential key only, not arbitrary strings
// containing GUIDs (e.g. resource IDs in scopes or display/cache keys).
const GUID = '[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}';
const MSAL_KEY = new RegExp(`^(?:msal\\.\\d+-)?(${GUID}\\.${GUID})-([a-z0-9.-]+)-(?:accesstoken|idtoken|refreshtoken)-(${GUID}|\\d+)-(${GUID})?(?:-|$)`, 'i');

export function msalCredentialKey(name: string) {
  const parts = MSAL_KEY.exec(name) ??
    /^msal\.\d+\|([^|]+)\|([^|]+)\|(?:accesstoken|idtoken|refreshtoken)\|([^|]+)\|([^|]*)\|/i.exec(name);
  return parts && { homeAccountId: parts[1], environment: parts[2], clientId: /^\d+$/.test(parts[3]) ? undefined : parts[3], realm: parts[4] };
}

function id(value: unknown): string | undefined {
  return typeof value === 'string' && value.trim() ? value.trim().toLowerCase() : undefined;
}

function skypeAccount(claims: Entry | null) {
  return id(claims?.skypeid)?.match(/^(?:8:)?orgid:(.+)$/)?.[1];
}

export function teamsCookieToken(cookie: SessionState['cookies'][number]): string | undefined {
  const host = cookie.domain?.replace(/^\./, '').toLowerCase();
  if (!host || !(TEAMS_ORIGINS.includes(`https://${host}`) || host === 'asyncgw.teams.microsoft.com')) return;
  if (cookie.name === 'skypetoken_asm') return cookie.value;
  if (cookie.name === 'authtoken') {
    try { return decodeURIComponent(cookie.value).replace(/^Bearer=/, ''); } catch { return; }
  }
}

/** Match account evidence, never a username, display name, audience or JWT sub (pairwise per app). */
export function belongsToPrincipal(entry: Entry, claims: Entry | null, principal: TeamsPrincipal): boolean {
  const home = id(entry.homeAccountId);
  const local = id(claims?.oid) ?? skypeAccount(claims) ?? id(entry.localAccountId);
  return (home !== undefined && home === principal.home) || (local !== undefined && local === principal.account);
}

/** MSAL home ID and the tenant-local oid are not interchangeable for B2B guests.
 * Join them only when an MSAL record supplies both, or for the native home tenant.
 * A conflict anywhere on a trusted origin makes the whole snapshot unusable. */
export function resolveTeamsPrincipal(state: SessionState): TeamsPrincipal | null {
  const homes = new Set<string>();
  const accounts = new Set<string>();
  const tenants = new Set<string>();
  const homeProfiles: Entry[] = [];
  let linked = false;
  let tenantAttached = false;
  function add(set: Set<string>, value: unknown) {
    const normalized = id(value);
    if (normalized) set.add(normalized);
  }
  function observe(entry: Entry, claims: Entry | null) {
    add(homes, entry.homeAccountId);
    add(accounts, entry.localAccountId);
    add(accounts, claims?.oid);
    add(accounts, skypeAccount(claims));
    add(tenants, entry.realm);
    if (entry.homeAccountId) add(tenants, entry.tenantId);
    add(tenants, claims?.tid);
    const local = entry.localAccountId || claims?.oid || skypeAccount(claims);
    if (entry.homeAccountId && local) linked = true;
    if ((entry.realm || entry.tenantId || claims?.tid) && (entry.homeAccountId || local)) tenantAttached = true;
  }
  for (const origin of state.origins ?? []) {
    if (!TEAMS_ORIGINS.includes(origin.origin)) continue;
    for (const item of origin.localStorage ?? []) {
      const key = msalCredentialKey(item.name);
      if (key) observe(key, null);
      if (!item.value?.trimStart().startsWith('{')) continue;
      let entry: Entry;
      try { entry = JSON.parse(item.value); } catch { continue; }
      if (!entry.secret && !entry.homeAccountId && !entry.localAccountId) continue;
      const home = id(entry.homeAccountId);
      // MSAL's base AccountEntity can describe the home tenant even when all
      // credentials are for a single guest tenant. Only that tenant's profile
      // can supply the local account; other profiles are not credentials.
      if (!key && !entry.secret && !entry.credentialType && typeof entry.environment === 'string' && home &&
          `${id(entry.localAccountId)}.${id(entry.realm)}` === home) {
        homes.add(home);
        if (Array.isArray(entry.tenantProfiles)) {
          for (const profile of entry.tenantProfiles) {
            if (profile && typeof profile === 'object') homeProfiles.push(profile);
          }
        }
        continue;
      }
      const claims = typeof entry.secret === 'string' ? decodeJwtPayload(entry.secret) : null;
      observe(entry, claims);
      if (key) observe(key, claims);
    }
  }
  for (const cookie of state.cookies ?? []) {
    const token = teamsCookieToken(cookie);
    if (token) observe({}, decodeJwtPayload(token));
  }
  if (homes.size > 1 || tenants.size > 1) return null;
  const [home] = homes;
  const [uid, homeTenant] = home?.split('.') ?? [];
  const [tenant = homeTenant] = tenants;
  if (tenant) {
    for (const profile of homeProfiles) {
      if (id(profile.tenantId) !== tenant || !id(profile.localAccountId)) continue;
      add(accounts, profile.localAccountId);
      linked = tenantAttached = true;
    }
  }
  if (accounts.size > 1) return null;
  if (!tenant || (tenant !== homeTenant && !tenantAttached)) return null;
  const [local] = accounts;
  const native = homeTenant === tenant;
  if (local && home && (native ? uid !== local : !linked && home !== local)) return null;
  const account = local ?? (native || !homeTenant ? uid : home);
  // A guest's home ID + resource tenant remains stable even before an access token
  // carrying its linked local oid is acquired.
  const canonical = home && homeTenant && !native ? home : account;
  return account ? { account, tenant, home, key: JSON.stringify([canonical, tenant]) } : null;
}
