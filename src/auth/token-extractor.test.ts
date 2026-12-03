import { describe, expect, it } from 'vitest';
import type { SessionState } from './session-store.js';
import { extractCsaToken, extractRegionConfig } from './token-extractor.js';

const commercial = 'https://teams.microsoft.com';

function discovery(item: Record<string, unknown>) {
  return { name: 'tmp.auth.v1.synthetic.Discover.DISCOVER-REGION-GTM', value: JSON.stringify({ item }) };
}

function sessionWithDiscovery(item: Record<string, unknown>, origin = commercial): SessionState {
  return { cookies: [], origins: [{ origin, localStorage: [discovery(item)] }] };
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

describe('extractCsaToken', () => {
  it('looks across trusted Teams origins without accepting cached entries from other origins', () => {
    function origin(origin: string, secret: string) {
      return { origin, localStorage: [{
        name: 'synthetic-chatsvcagg.teams.microsoft.com',
        value: JSON.stringify({ secret, expiresOn: Date.now() / 1000 + 3600 }),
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
