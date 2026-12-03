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

function indexedRecording(text: string, start: unknown, overrides: Record<string, unknown> = {}) {
  return {
    ItemProperties: {
      Default: {
        RecordingStartDateTime: start,
        TranscriptJson: JSON.stringify({ entries: [{ speakerDisplayName: 'Bob', text }] }),
        ...overrides,
      },
    },
  };
}

function stubTeamsResponses(status: number, messages: RawChatsvcMessage[], items: unknown = [], slowIndex = false) {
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

describe('indexed occurrence selection', () => {
  const requestedStart = '2026-12-02T12:00:00Z';
  const requested = {
    ...indexedRecording('requested', '2026-12-02T13:00:00+01:00'),
    FileCreatedTime: '2026-12-02T12:30:00Z',
  };
  const newer = {
    ...indexedRecording('newer', '2026-12-03T11:00:00Z'),
    FileCreatedTime: '2026-12-03T11:30:00Z',
  };

  it('selects the older verified occurrence from a file-creation-ordered index', async () => {
    stubTeamsResponses(200, [newerRecording], [newer, requested]);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: true,
      value: { recordingStartTime: '2026-12-02T13:00:00+01:00', entries: [{ text: 'requested' }] },
    });
  });

  it('does not select an indexed recording 23h late or fall back to chat', async () => {
    const fetchMock = stubTeamsResponses(200, [newerRecording, olderRecording], [newer]);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.NOT_FOUND },
    });
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });

  it('still selects the newest indexed recording without a date', async () => {
    stubTeamsResponses(200, [olderRecording], [newer, requested]);

    expect(await getTranscriptContent(THREAD_ID)).toMatchObject({
      ok: true,
      value: { entries: [{ text: 'newer' }] },
    });
  });

  it('includes UTC midnight and excludes the previous and next UTC days for a date-only request', async () => {
    stubTeamsResponses(200, [], [
      indexedRecording('next day', '2026-12-02T19:00:00-05:00'),
      indexedRecording('previous day', '2026-12-02T00:59:59+01:00'),
      indexedRecording('midnight', '2026-12-01T19:00:00-05:00'),
    ]);

    expect(await getTranscriptContent(THREAD_ID, '2026-12-02')).toMatchObject({
      ok: true,
      value: { entries: [{ text: 'midnight' }] },
    });
  });

  it.each(['2026-03-08T23:45:00Z', '2026-03-09T00:20:00Z'])(
    'includes a second start on the UTC day even when its file was created at %s',
    async lateFileCreated => {
      const recordings = [
        { ...indexedRecording('late', '2026-03-08T23:40:00Z'), FileCreatedTime: lateFileCreated },
        { ...indexedRecording('early', '2026-03-08T12:00:00Z'), FileCreatedTime: '2026-03-08T12:30:00Z' },
      ];
      const fetchMock = vi.fn(async (url: string) => {
        const filter = new URL(url).searchParams.get('$filter') ?? '';
        const cutoff = /FileCreatedTime lt (\S+)/.exec(filter)?.[1];
        const visible = cutoff
          ? recordings.filter(item => Date.parse(item.FileCreatedTime) < Date.parse(cutoff))
          : recordings;
        return Response.json({ value: visible });
      });
      vi.stubGlobal('fetch', fetchMock);

      expect(await getTranscriptContent(THREAD_ID, '2026-03-08')).toMatchObject({
        ok: false,
        error: { code: ErrorCode.NOT_FOUND, message: expect.stringMatching(/multiple.*UTC day/i) },
      });
      expect(fetchMock).toHaveBeenCalledTimes(1);
    },
  );

  it('accepts an explicit offset but rejects a repeated local hour without one', async () => {
    const firstStart = '2026-11-01T01:30:00-04:00';
    const secondStart = '2026-11-01T01:30:00-05:00';
    const fetchMock = stubTeamsResponses(200, [], [
      indexedRecording('second', secondStart),
      indexedRecording('first', firstStart),
    ]);

    expect(await getTranscriptContent(THREAD_ID, '2026-11-01T01:30:00')).toMatchObject({
      ok: false,
      error: { code: ErrorCode.INVALID_INPUT },
    });
    expect(fetchMock).not.toHaveBeenCalled();
    for (const [start, text] of [[firstStart, 'first'], [secondStart, 'second']]) {
      expect(await getTranscriptContent(THREAD_ID, start)).toMatchObject({
        ok: true,
        value: { entries: [{ text }] },
      });
    }
  });

  it.each(['2026-12-02', requestedStart])('does not select a dated transcript from an incomplete index (%s)', async date => {
    const fetchMock = vi.fn(async () => Response.json({
      value: [requested],
      '@odata.nextLink': '/api/beta/me/WorkingSetFiles/?$skiptoken=fixture',
    }));
    vi.stubGlobal('fetch', fetchMock);

    expect(await getTranscriptContent(THREAD_ID, date)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.NOT_FOUND, message: expect.stringMatching(/incomplete/i) },
    });
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });

  it('advises a timestamp when multiple recordings start on the requested UTC day', async () => {
    const fetchMock = stubTeamsResponses(200, [newerRecording], [
      requested,
      indexedRecording('midnight', '2026-12-02T00:00:00Z'),
    ]);

    expect(await getTranscriptContent(THREAD_ID, '2026-12-02')).toMatchObject({
      ok: false,
      error: { code: ErrorCode.NOT_FOUND, suggestions: [expect.stringMatching(/timestamp/i)] },
    });
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });

  it('prefers a unique exact start over multiple nearby starts', async () => {
    stubTeamsResponses(200, [], [
      indexedRecording('late', '2026-12-02T12:01:00Z'),
      requested,
      indexedRecording('early', '2026-12-02T11:56:00Z'),
    ]);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: true,
      value: { entries: [{ text: 'requested' }] },
    });
  });

  it('does not treat a sub-millisecond difference as an exact start', async () => {
    stubTeamsResponses(200, [], [
      indexedRecording('late', '2026-12-02T12:00:00.0000001Z'),
      requested,
    ]);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: true,
      value: { entries: [{ text: 'requested' }] },
    });
  });

  it.each(['2026-12-02T12:05:00Z', '2026-12-02T11:55:00Z'])('accepts a unique near start at the five-minute boundary (%s)', async start => {
    stubTeamsResponses(200, [], [newer, indexedRecording('within tolerance', start)]);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: true,
      value: { entries: [{ text: 'within tolerance' }] },
    });
  });

  it.each([
    ['just outside the close window', [indexedRecording('late', '2026-12-02T12:05:00.0000001Z')]],
    ['multiple nearby starts', [indexedRecording('closer', '2026-12-02T12:00:01Z'), indexedRecording('late', '2026-12-02T12:01:00Z')]],
    ['duplicate exact starts', [requested, indexedRecording('same instant', requestedStart)]],
    ['a missing start', [requested, indexedRecording('missing', undefined, { RecordingEndDateTime: requestedStart })]],
    ['a numeric start', [indexedRecording('numeric', Date.parse(requestedStart))]],
    ['an unparseable start', [indexedRecording('invalid', 'not a timestamp')]],
    ['a start without a time zone', [indexedRecording('local', '2026-12-02T12:00:00')]],
    ['a null row', [null, requested]],
    ['a malformed collection', { 0: requested, length: 1 }],
  ])('returns NOT_FOUND without chat for %s', async (_case, items) => {
    const fetchMock = stubTeamsResponses(200, [newerRecording, olderRecording], items);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.NOT_FOUND },
    });
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });

  it('does not match a non-existent index date that Date would roll into the next month', async () => {
    stubTeamsResponses(200, [], [indexedRecording('false exact match', '2026-02-30T12:00:00Z')]);

    expect(await getTranscriptContent(THREAD_ID, '2026-03-02T12:00:00Z')).toMatchObject({
      ok: false,
      error: { code: ErrorCode.NOT_FOUND },
    });
  });

  it('rejects a non-existent requested ISO date that Date would roll into the next month', async () => {
    stubTeamsResponses(200, [], [indexedRecording('March recording', '2026-03-02T00:00:00Z')]);

    expect(await getTranscriptContent(THREAD_ID, '2026-02-30')).toMatchObject({
      ok: false,
      error: { code: ErrorCode.INVALID_INPUT },
    });
  });

  it('does not substitute a nearby transcript or chat when the verified recording has no transcript', async () => {
    const fetchMock = stubTeamsResponses(200, [newerRecording, olderRecording], [
      indexedRecording('nearby with transcript', '2026-12-02T12:00:01Z'),
      indexedRecording('exact without transcript', requestedStart, { TranscriptJson: undefined }),
    ]);

    expect(await getTranscriptContent(THREAD_ID, requestedStart)).toMatchObject({
      ok: false,
      error: { code: ErrorCode.NOT_FOUND, message: expect.stringMatching(/recording found but no transcript/i) },
    });
    expect(fetchMock).toHaveBeenCalledTimes(1);
  });
});
