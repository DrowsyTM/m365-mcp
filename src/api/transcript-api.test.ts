import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { ErrorCode } from '../types/errors.js';
import type { RawChatsvcMessage } from '../types/api-responses.js';
import { ok } from '../types/result.js';
import { requireMessageAuth, requireMessageAuthWithConfig, requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { getTranscriptTool } from '../tools/index.js';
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
function recordingMessage(time: string, occurrence: string) {
  const url = `https://us.asyncgw.teams.microsoft.com/v1/objects/${occurrence}/views/amsTranscript`;
  return {
    id: String(Date.parse(time)),
    originalarrivaltime: time,
    messagetype: 'RichText/Html',
    content: `${occurrence} recording <item type="amsTranscript" uri="${url}"></item>`,
  };
}

const olderRecording = recordingMessage('2026-12-01T12:30:00Z', 'older');
const newerRecording = recordingMessage('2026-12-02T12:30:00Z', 'newer');

function stubTeamsResponses(status: number, messages: RawChatsvcMessage[], items: unknown[] = [], slowIndex = false) {
  const fetchMock = vi.fn(async (url: string, init: RequestInit) => {
    const { origin, pathname } = new URL(url);
    if (origin === 'https://substrate.office.com' && pathname === '/api/beta/me/WorkingSetFiles/') {
      if (status === 200) return Response.json({ value: items });
      if (slowIndex) {
        const signal = init.signal;
        return new Response(new ReadableStream({
          start(stream) {
            signal?.addEventListener('abort', () => stream.error(signal.reason), { once: true });
            setTimeout(() => { if (!signal?.aborted) stream.close(); }, 30_001);
          },
        }), { status });
      }
      return new Response('WorkingSetFiles rejected the request', { status });
    }
    if (origin + pathname === CHAT_MESSAGES_URL) return Response.json({ messages });
    if (origin === 'https://us.asyncgw.teams.microsoft.com') {
      const occurrence = pathname.split('/')[3];
      return new Response(`WEBVTT\n\n00:00:01.000 --> 00:00:02.000\n<v Bob>${occurrence} transcript.</v>\n`, {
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

afterEach(() => {
  vi.unstubAllGlobals();
  vi.useRealTimers();
});

describe('transcript fallback without a meeting date', () => {
  it.each([200, 401, 403])('returns the newest chat transcript when WorkingSetFiles returns %i', async status => {
    stubTeamsResponses(status, [olderRecording, newerRecording]);

    expect(await getTranscriptContent(THREAD_ID)).toMatchObject({
      ok: true,
      value: {
        entries: [{ startTime: '00:00:01.000', endTime: '00:00:02.000', speaker: 'Bob', text: 'newer transcript.' }],
      },
    });
  });

  it('does not report the chat post time as the recording end time', async () => {
    stubTeamsResponses(200, [newerRecording]);

    const result = await getTranscriptContent(THREAD_ID);
    expect(result).toMatchObject({ ok: true });
    if (result.ok) expect(result.value).not.toHaveProperty('recordingEndTime');
  });

  it('preserves WorkingSetFiles credential expiry when chat has no transcript link', async () => {
    const fetchMock = stubTeamsResponses(401, [{ ...newerRecording, content: 'No recording yet.' }]);

    expect(await getTranscriptContent(THREAD_ID)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.AUTH_EXPIRED },
    });
    expect(fetchMock).toHaveBeenCalledWith(expect.stringContaining(`${CHAT_MESSAGES_URL}?`), expect.anything());
  });
});

it.each([401, 403])('does not reissue a rejected recording-index request while waiting for HTTP %i body', async status => {
  vi.useFakeTimers();
  const fetchMock = stubTeamsResponses(status, [newerRecording], [], true);
  const result = getTranscriptTool.handler({ threadId: THREAD_ID });
  await vi.runAllTimersAsync();
  expect(await result).toMatchObject({ success: true, data: { transcript: expect.stringContaining('newer transcript.') } });
  expect(fetchMock.mock.calls.filter(([url]) => url.includes('/WorkingSetFiles/'))).toHaveLength(1);
});

describe.each([
  [200, ErrorCode.NOT_FOUND],
  [401, ErrorCode.AUTH_EXPIRED],
  [403, ErrorCode.ACCESS_DENIED],
] as const)('dated transcript fallback when WorkingSetFiles returns %i', (status, code) => {
  it.each([
    ['the older occurrence', olderRecording.originalarrivaltime],
    ['the newer occurrence', newerRecording.originalarrivaltime],
    ['an occurrence with no chat post that day', '2026-12-03'],
  ])('does not use chat post times to verify %s', async (_description, meetingDate) => {
    const fetchMock = stubTeamsResponses(status, [olderRecording, newerRecording]);

    expect(await getTranscriptContent(THREAD_ID, meetingDate)).toMatchObject({
      ok: false,
      error: { code, message: expect.stringMatching(/no verified transcript.*requested occurrence/i) },
    });
    expect(fetchMock).not.toHaveBeenCalledWith(
      expect.stringContaining('asyncgw.teams.microsoft.com'),
      expect.anything(),
    );
  });
});

describe('transcript lookup with a recording index', () => {
  it('includes the indexed recording times in the tool result', async () => {
    stubTeamsResponses(200, [], [{
      Visualization: { Title: 'Daily standup' },
      ItemProperties: {
        Default: {
          RecordingStartDateTime: '2026-12-02T12:00:26Z',
          RecordingEndDateTime: '2026-12-02T12:25:00Z',
          TranscriptJson: JSON.stringify({
            entries: [{ startOffset: '00:00:01.0000000', endOffset: '00:00:02.0000000', speakerDisplayName: 'Bob', text: 'Indexed transcript.' }],
          }),
        },
      },
    }]);

    expect(await getTranscriptTool.handler({ threadId: THREAD_ID, meetingDate: '2026-12-02T12:00:00Z' })).toMatchObject({
      success: true,
      data: {
        meetingTitle: 'Daily standup',
        recordingStartTime: '2026-12-02T12:00:26Z',
        recordingEndTime: '2026-12-02T12:25:00Z',
        transcript: expect.stringContaining('Indexed transcript.'),
      },
    });
  });

  it.each(['', 'not a date'])('rejects an invalid meeting date (%j) rather than selecting a transcript', async meetingDate => {
    stubTeamsResponses(200, [newerRecording]);

    expect(await getTranscriptContent(THREAD_ID, meetingDate)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.INVALID_INPUT },
    });
  });
});
