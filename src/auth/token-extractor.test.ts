import { describe, expect, it } from 'vitest';
import type { SessionState } from './session-store.js';
import { extractCsaToken, extractMessageAuth, extractRegionConfig, extractSubstrateToken, getMessageAuthStatus, getUserProfile } from './token-extractor.js';

const commercial = 'https://teams.microsoft.com';
function jwt(claims: object) {
  return `eyJ0.${Buffer.from(JSON.stringify({ exp: Date.now() / 1000 + 3600, ...claims })).toString('base64url')}.sig`;
}

function access(oid: string, tid: string, extra: object = {}) {
  return { name: 'access', value: JSON.stringify({
    target: 'SubstrateSearch', secret: jwt({ oid, tid, name: 'Team member' }), ...extra,
  }) };
}

function discovery(item: Record<string, unknown>) {
  return { name: 'tmp.auth.v1.synthetic.Discover.DISCOVER-REGION-GTM', value: JSON.stringify({ item }) };
}

function sessionWithDiscovery(item: Record<string, unknown>, origin = commercial): SessionState {
  return { cookies: [], origins: [{ origin, localStorage: [access('synthetic', 'tenant'), discovery(item)] }] };
}

describe('extractRegionConfig', () => {
  it.each([
    ['https://teams.microsoft.com', 'https://teams.cloud.microsoft'],
    ['https://teams.live.com', 'https://teams.live.com'],
    ['https://teams.microsoft.us', 'https://teams.microsoft.us'],
    ['https://dod.teams.microsoft.us', 'https://dod.teams.microsoft.us'],
  ])('preserves routing for %s', (base, origin) => {
    const item = {
      chatServiceAfd: `${base}/api/chatsvc/fr`,
      chatSvcAggAfd: `${base}/api/csa/emea`,
      middleTier: `${base}/api/mt/part/emea-02`,
    };
    expect(extractRegionConfig(sessionWithDiscovery(item, origin))).toMatchObject({
      teamsBaseUrl: base, region: 'fr', regionPartition: 'emea-02', hasPartition: true,
      chatServiceUrl: item.chatServiceAfd, csaServiceUrl: item.chatSvcAggAfd, middleTierUrl: item.middleTier,
    });
  });

  it('skips discovery records without a trusted messaging service', () => {
    for (const origin of ['https://example.test', 'http://teams.microsoft.com', 'https://teams.microsoft.com:444', 'not-a-url']) {
      const state = sessionWithDiscovery({ chatServiceAfd: `${origin}/api/chatsvc/amer` });
      expect(extractRegionConfig(state)).toBeNull();
    }
  });

  it('uses a later discovery record when the first route is invalid', () => {
    const state = sessionWithDiscovery({ chatServiceAfd: `${commercial}/api/chatsvc/amer#` });
    state.origins[0].localStorage.push(discovery({
      chatServiceAfd: `${commercial}/api/chatsvc/uk`,
      middleTier: `${commercial}/api/mt/emea`,
    }));
    expect(extractRegionConfig(state)).toMatchObject({
      region: 'uk', regionPartition: 'emea', hasPartition: false,
      csaServiceUrl: `${commercial}/api/csa/uk`,
    });
  });

  it('keeps the valid routing base when optional destinations are invalid', () => {
    const state = sessionWithDiscovery({
      chatServiceAfd: 'https://teams.microsoft.us/api/chatsvc/amer',
      chatSvcAggAfd: 'https://example.test/api/csa/emea',
      middleTier: 'https://example.test/api/mt/part/emea-02',
    }, 'https://teams.microsoft.us');
    expect(extractRegionConfig(state)).toMatchObject({
      teamsBaseUrl: 'https://teams.microsoft.us', regionPartition: 'amer', hasPartition: false,
      csaServiceUrl: 'https://teams.microsoft.us/api/csa/amer', middleTierUrl: '',
    });
  });
});

describe('single Teams principal', () => {
  const valid: SessionState = {
    origins: [{ origin: commercial, localStorage: [access('UsEr', 'TENANT', { homeAccountId: 'USER.tenant', realm: 'Tenant' })] }],
    cookies: [
      { domain: '.asyncgw.teams.microsoft.com', name: 'skypetoken_asm', value: jwt({ skypeid: 'orgid:user' }) },
      { domain: 'teams.microsoft.com', name: 'authtoken', value: encodeURIComponent(`Bearer=${jwt({ oid: 'USER', tid: 'tenant' })}`) },
    ],
  };

  it('joins Teams cookie MRI, MSAL home ID, and JWT oid across case and host migration', () => {
    expect(extractMessageAuth(valid)?.userMri).toBe('8:orgid:user');
    expect(extractSubstrateToken(valid)?.token).toBe(JSON.parse(valid.origins[0].localStorage[0].value).secret);
    expect(getUserProfile(valid)?.id).toBe('UsEr');
    const unrelated = { domain: 'teams.microsoft.com.example.test', name: 'authtoken', value: jwt({ oid: 'other', tid: 'tenant' }) };
    expect(extractMessageAuth({ ...valid, cookies: [unrelated, ...valid.cookies] })).toEqual(extractMessageAuth(valid));
  });

  it.each([
    { homeAccountId: 'other.tenant', credentialType: 'RefreshToken', secret: 'opaque' },
    { homeAccountId: 'user.tenant', realm: 'another-tenant', secret: 'opaque' },
    { secret: jwt({ oid: 'someone-else', tid: 'tenant' }) },
  ])('does not use mixed MSAL, tenant, or JWT evidence', entry => {
    const state = { ...valid, origins: [...valid.origins, {
      origin: 'https://teams.cloud.microsoft', localStorage: [{ name: 'other', value: JSON.stringify(entry) }],
    }] };
    expect(extractMessageAuth(state)).toBeNull();
    expect(extractSubstrateToken(state)).toBeNull();
    expect(getUserProfile(state)).toBeNull();
  });

  it('rejects cookies for another account even when the access tokens agree', () => {
    const mixed = { ...valid, cookies: [...valid.cookies, { ...valid.cookies[0], value: jwt({ skypeid: 'orgid:other' }) }] };
    expect(extractSubstrateToken(mixed)).toBeNull();
    expect(extractMessageAuth(mixed)).toBeNull();
  });

  it('accepts one guest tenant with MSAL home metadata but refuses a second credential tenant', () => {
    const homeAccountId = 'member.home-tenant';
    const account = { name: 'msal.1.member.home-tenant.login.windows.net.home-tenant', value: JSON.stringify({
      homeAccountId, environment: 'login.windows.net', realm: 'home-tenant', localAccountId: 'member',
      tenantProfiles: [
        { tenantId: 'guest-tenant', localAccountId: 'guest-local' },
        { tenantId: 'a-different-guest-tenant', localAccountId: 'a-different-guest-id' },
      ],
    }) };
    const guest = access('guest-local', 'guest-tenant', { homeAccountId, realm: 'guest-tenant' });
    const state = { cookies: [], origins: [{ origin: commercial, localStorage: [account, guest] }] };
    expect(extractSubstrateToken(state)?.token).toBe(JSON.parse(guest.value).secret);
    expect(getUserProfile(state)).toMatchObject({ id: 'guest-local', tenantId: 'guest-tenant' });
    state.origins[0].localStorage.push(access('member', 'home-tenant', { homeAccountId, realm: 'home-tenant' }));
    expect(extractSubstrateToken(state)).toBeNull();
  });

  it('checks legacy MSAL cache-key identity against the token, not just JSON metadata', () => {
    const oid = '11111111-1111-4111-8111-111111111111';
    const tid = '22222222-2222-4222-8222-222222222222';
    const client = '33333333-3333-4333-8333-333333333333';
    const entry = { ...access(oid, tid), name: `${oid}.${tid}-login.windows.net-accesstoken-${client}-${tid}-substratesearch` };
    const state = { cookies: [], origins: [{ origin: commercial, localStorage: [entry] }] };
    expect(extractSubstrateToken(state)).not.toBeNull();
    entry.value = access(client, tid).value;
    expect(extractSubstrateToken(state)).toBeNull();
  });

  it('still reads MSAL v4 family refresh-key ownership when a credential value cannot decrypt', () => {
    const oid = '11111111-1111-4111-8111-111111111111';
    const tid = '22222222-2222-4222-8222-222222222222';
    const other = '33333333-3333-4333-8333-333333333333';
    const unreadable = {
      name: `msal.1-${oid}.${tid}-login.windows.net-refreshtoken-1----`,
      value: JSON.stringify({ id: 'fixture', nonce: 'fixture', data: 'fixture' }),
    };
    const state = { cookies: [], origins: [{ origin: commercial, localStorage: [access(oid, tid), unreadable] }] };
    expect(extractSubstrateToken(state)).not.toBeNull();
    unreadable.name = unreadable.name.replace(oid, other);
    expect(extractSubstrateToken(state)).toBeNull();
  });

  it('chooses usable messaging cookies across hosts and reports the earlier expiry of the pair', () => {
    const now = Math.floor(Date.now() / 1000);
    const expired = { domain: 'teams.cloud.microsoft', name: 'authtoken', value: jwt({ oid: 'user', tid: 'tenant', exp: now - 1 }) };
    const shortLived = { ...valid.cookies[1], expires: now + 1800 };
    const session = { ...valid, cookies: [expired, valid.cookies[0], shortLived] };
    expect(extractMessageAuth(session)?.authToken).toBe(decodeURIComponent(shortLived.value).slice('Bearer='.length));
    expect(getMessageAuthStatus(session)).toEqual({
      hasToken: true, expiresAt: new Date(shortLived.expires * 1000).toISOString(), minutesRemaining: 30,
    });
    expect(getMessageAuthStatus({ ...valid, cookies: [expired, valid.cookies[0]] })).toEqual({ hasToken: false });
  });

  it('does not use a discovery record scoped to a previous user', () => {
    const state = sessionWithDiscovery({ chatServiceAfd: `${commercial}/api/chatsvc/emea` });
    state.origins[0].localStorage.unshift({ ...discovery({ chatServiceAfd: `${commercial}/api/chatsvc/amer` }),
      name: 'tmp.auth.v1.previous.Discover.DISCOVER-REGION-GTM' });
    expect(extractRegionConfig(state)?.region).toBe('emea');
  });
});

describe('extractCsaToken', () => {
  it('looks across trusted Teams origins without accepting cached entries from other origins', () => {
    function origin(origin: string, secret: string) {
      return { origin, localStorage: [{
        name: 'synthetic-chatsvcagg.teams.microsoft.com',
        value: JSON.stringify({ secret, homeAccountId: 'user.tenant', realm: 'tenant', expiresOn: Date.now() / 1000 + 3600 }),
      }] };
    }
    const untrusted = [origin('https://example.test', 'other'), origin(`${commercial}/`, 'non-origin')];
    expect(extractCsaToken({ cookies: [], origins: untrusted })).toBeNull();
    const migrated = { origin: 'https://teams.cloud.microsoft', localStorage: [] };
    const legacy = origin(commercial, 'legacy-teams');
    expect(extractCsaToken({ cookies: [], origins: [...untrusted, migrated, legacy] })).toBe('legacy-teams');
    const current = origin(migrated.origin, 'new-teams');
    expect(extractCsaToken({ cookies: [], origins: [...untrusted, current, legacy] })).toBe('new-teams');
  });
});
