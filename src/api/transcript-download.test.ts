import { afterEach, describe, expect, it, vi } from 'vitest';
import { ErrorCode } from '../types/errors.js';
import { ok } from '../types/result.js';
import { requireMessageAuth, requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { getThreadMessages } from './chatsvc-messaging.js';
import { getTranscriptContent } from './transcript-api.js';

vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuth: vi.fn(),
  requireSubstrateTokenAsync: vi.fn(),
}));
vi.mock('./chatsvc-messaging.js', () => ({ getThreadMessages: vi.fn() }));

const THREAD_ID = '19:meeting_fixture@thread.v2';
const WORKING_SET_URL = 'https://substrate.office.com/api/beta/me/WorkingSetFiles/';
const MEDIA_HOST = 'asyncgw.teams.microsoft.com';
const REGIONAL_MEDIA_HOST = `us-prod.${MEDIA_HOST}`;

function stubTranscriptLink(url: string) {
  vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(ok('fixture-substrate-token'));
  vi.mocked(requireMessageAuth).mockReturnValue(ok({
    skypeToken: 'fixture-skype-token',
    authToken: 'fixture-chat-token',
    userMri: '8:orgid:fixture',
  }));
  vi.mocked(getThreadMessages).mockResolvedValue(ok({
    conversationId: THREAD_ID,
    messages: [{
      id: 'fixture-recording',
      content: 'Test meeting',
      contentType: 'RichText/Html',
      sender: { mri: '8:orgid:fixture' },
      timestamp: '2026-11-01T12:00:00Z',
      conversationId: THREAD_ID,
      links: [{ url, text: 'Transcript', contentType: 'amsTranscript' }],
    }],
  }));

  const fetchMock = vi.fn<(url: string, options: RequestInit) => Promise<Response>>(
    async requestUrl => {
      if (requestUrl.startsWith(`${WORKING_SET_URL}?`)) return Response.json({ value: [] });
      return new Response('WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Alex>Example transcript.</v>\n');
    },
  );
  vi.stubGlobal('fetch', fetchMock);
  return fetchMock;
}

afterEach(() => vi.unstubAllGlobals());

describe('meeting chat transcript download', () => {
  it.each([
    [MEDIA_HOST, MEDIA_HOST],
    [`${REGIONAL_MEDIA_HOST}:443`, REGIONAL_MEDIA_HOST],
  ])('downloads WebVTT from %s without allowing redirects', async (authority, host) => {
    const url = `https://${host}/transcript.vtt`;
    const fetchMock = stubTranscriptLink(`https://${authority}/transcript.vtt`);

    expect(await getTranscriptContent(THREAD_ID)).toMatchObject({
      ok: true,
      value: { entries: [{ speaker: 'Alex', text: 'Example transcript.' }] },
    });
    expect(fetchMock).toHaveBeenCalledWith(url, expect.objectContaining({
      redirect: 'error',
      headers: { Authorization: 'skype_token fixture-skype-token' },
    }));
  });

  it.each([
    ['unrelated origin', 'https://example.test/transcript.vtt'],
    ['hostname outside the media DNS namespace', `https://other-${MEDIA_HOST}/transcript.vtt`],
    ['lookalike domain', `https://${MEDIA_HOST}.example.test/transcript.vtt`],
    ['HTTP', `http://${REGIONAL_MEDIA_HOST}/transcript.vtt`],
    ['non-default port', `https://${REGIONAL_MEDIA_HOST}:444/transcript.vtt`],
    ['embedded credentials', `https://fixture:fixture@${REGIONAL_MEDIA_HOST}/transcript.vtt`],
    ['relative URL', '/transcript.vtt'],
  ])('rejects %s before making a media request', async (_name, url) => {
    const fetchMock = stubTranscriptLink(url);
    const result = await getTranscriptContent(THREAD_ID);

    expect(fetchMock).toHaveBeenCalledExactlyOnceWith(expect.stringContaining(`${WORKING_SET_URL}?`), expect.anything());
    expect(result).toMatchObject({ ok: false, error: { code: ErrorCode.API_ERROR, retryable: false } });
  });
});
