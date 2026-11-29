import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { ErrorCode } from '../types/errors.js';
import { ok } from '../types/result.js';
import { requireMessageAuth, requireMessageAuthWithConfig, requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { getTranscriptContent } from './transcript-api.js';

vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuth: vi.fn(),
  requireMessageAuthWithConfig: vi.fn(),
  requireSubstrateTokenAsync: vi.fn(),
  getTenantId: () => null,
  getTeamsBaseUrl: () => 'https://teams.microsoft.com',
}));

const THREAD_ID = '19:meeting_fixture@thread.v2';
const TEAMS_ORIGIN = 'https://teams.microsoft.com';
const CHAT_MESSAGES_URL = `${TEAMS_ORIGIN}/api/chatsvc/amer/v1/users/ME/conversations/${encodeURIComponent(THREAD_ID)}/messages`;
const TRANSCRIPT_URL = 'https://us.asyncgw.teams.microsoft.com/v1/objects/fixture/views/amsTranscript';
const recording = {
  id: '1764547200000',
  messagetype: 'RichText/Html',
  content: `<item type="amsTranscript" uri="${TRANSCRIPT_URL}"></item>`,
};

function stubTeamsResponses(status: number, messages: Array<typeof recording>) {
  const fetchMock = vi.fn(async (url: string) => {
    const { origin, pathname } = new URL(url);
    if (origin === 'https://substrate.office.com' && pathname === '/api/beta/me/WorkingSetFiles/') {
      return new Response('WorkingSetFiles rejected the request', { status });
    }
    if (origin + pathname === CHAT_MESSAGES_URL) return Response.json({ messages });
    if (url === TRANSCRIPT_URL) {
      return new Response('WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Bob>Test transcript.</v>\n', {
        headers: { 'Content-Type': 'text/vtt' },
      });
    }
    throw new Error(`Unexpected request: ${url}`);
  });
  vi.stubGlobal('fetch', fetchMock);
  return fetchMock;
}

beforeEach(() => {
  const auth = { skypeToken: 'skype-token', authToken: 'auth-token', userMri: '8:orgid:me' };
  vi.mocked(requireMessageAuth).mockReturnValue(ok(auth));
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({ auth, region: 'amer', baseUrl: TEAMS_ORIGIN }));
  vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(ok('substrate-token'));
});

afterEach(() => vi.unstubAllGlobals());

describe('transcript fallback on WorkingSetFiles auth errors', () => {
  it('returns the chat transcript when WorkingSetFiles denies access', async () => {
    stubTeamsResponses(403, [recording]);

    expect(await getTranscriptContent(THREAD_ID)).toMatchObject({
      ok: true,
      value: {
        entries: [{ startTime: '00:00:01.000', endTime: '00:00:02.000', speaker: 'Bob', text: 'Test transcript.' }],
      },
    });
  });

  it('preserves WorkingSetFiles credential expiry when chat has no transcript link', async () => {
    const fetchMock = stubTeamsResponses(401, [{ ...recording, content: 'No recording yet.' }]);

    expect(await getTranscriptContent(THREAD_ID)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.AUTH_EXPIRED },
    });
    expect(fetchMock).toHaveBeenCalledWith(expect.stringContaining(`${CHAT_MESSAGES_URL}?`), expect.anything());
  });
});
