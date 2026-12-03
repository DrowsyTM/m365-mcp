/**
 * Unit tests for auth-guards utilities.
 * 
 * Tests the helper functions that don't require actual browser sessions.
 */

import { describe, it, expect, vi } from 'vitest';
import { getCsaRegion } from './auth-guards.js';
import { extractRegionConfig } from '../auth/token-extractor.js';
vi.mock('../auth/token-extractor.js', async (importOriginal) => ({
  ...(await importOriginal<typeof import('../auth/token-extractor.js')>()),
  extractRegionConfig: vi.fn(),
}));

describe('getCsaRegion', () => {
  const baseConfig = {
    partition: '',
    regionPartition: 'emea',
    hasPartition: false,
    middleTierUrl: 'https://teams.microsoft.com/api/mt/emea',
    teamsBaseUrl: 'https://teams.microsoft.com',
  };

  it('uses the CSA region from DISCOVER-REGION-GTM when it differs from chatsvc', () => {
    vi.mocked(extractRegionConfig).mockReturnValue({
      ...baseConfig,
      region: 'fr',
      chatServiceUrl: 'https://teams.microsoft.com/api/chatsvc/fr',
      csaServiceUrl: 'https://teams.microsoft.com/api/csa/emea',
    });

    expect(getCsaRegion()).toBe('emea');
  });

  it('falls back to the chatsvc region when the CSA URL is not parseable', () => {
    vi.mocked(extractRegionConfig).mockReturnValue({
      ...baseConfig,
      region: 'amer',
      chatServiceUrl: 'https://teams.microsoft.com/api/chatsvc/amer',
      csaServiceUrl: '',
    });

    expect(getCsaRegion()).toBe('amer');
  });
});
