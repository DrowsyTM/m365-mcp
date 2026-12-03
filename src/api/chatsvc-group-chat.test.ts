import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { ErrorCode } from '../types/errors.js';
import { ok } from '../types/result.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { createGroupChat } from './chatsvc-messaging.js';

vi.mock('../utils/auth-guards.js', () => ({ requireMessageAuthWithConfig: vi.fn() }));

const baseUrl = 'https://teams.example.test';
const endpoint = `${baseUrl}/api/chatsvc/amer/v1/threads`;
const members = ['00000000-0000-4000-8000-000000000001', '00000000-0000-4000-8000-000000000002'];

function stubCreateThread(firstResponse: typeof fetch) {
  const fetchThread = vi.fn<typeof fetch>()
    .mockImplementationOnce(firstResponse)
    .mockImplementation(async () => Response.json({ id: '19:second-chat@thread.v2' }, { status: 201 }));
  vi.stubGlobal('fetch', fetchThread);
  return fetchThread;
}

describe('createGroupChat', () => {
  beforeEach(() => {
    vi.useFakeTimers();
    vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
      auth: { skypeToken: 'test', authToken: 'test', userMri: '8:orgid:00000000-0000-4000-8000-000000000003' },
      region: 'amer', baseUrl,
    }));
  });

  afterEach(() => {
    vi.unstubAllGlobals();
    vi.useRealTimers();
  });

  it.each([
    {
      name: 'the request times out', code: ErrorCode.TIMEOUT,
      respond: (_url: RequestInfo | URL, init?: RequestInit) => new Promise<Response>((_, reject) => {
        const signal = init?.signal;
        signal?.addEventListener('abort', () => reject(signal.reason), { once: true });
      }),
    },
    {
      name: 'the gateway responds with 503', code: ErrorCode.API_ERROR,
      respond: async () => new Response('Service Unavailable', { status: 503, headers: { 'Retry-After': '5' } }),
    },
    {
      name: 'the server responds with HTTP 408', code: ErrorCode.UNKNOWN,
      respond: async () => new Response(null, { status: 408 }),
    },
    {
      name: 'fetch cannot confirm delivery', code: ErrorCode.UNKNOWN,
      respond: async () => { throw new TypeError('fetch failed'); },
    },
  ])('makes one write and reports an unknown outcome when $name', async ({ code, respond }) => {
    const fetchThread = stubCreateThread(respond);
    const result = createGroupChat(members, 'Fixture chat');
    await vi.runAllTimersAsync();

    expect(fetchThread).toHaveBeenCalledExactlyOnceWith(endpoint, expect.objectContaining({ method: 'POST', redirect: 'error' }));
    expect(await result).toMatchObject({
      ok: false,
      error: {
        code,
        retryable: false,
        message: expect.stringMatching(/outcome is unknown.*check Teams/i),
        suggestions: [expect.stringMatching(/check Teams/i)],
        retryAfterMs: undefined,
      },
    });
  });

  it.each([
    { status: 401, code: ErrorCode.AUTH_EXPIRED, text: 'Credentials expired' },
    { status: 413, code: ErrorCode.UNKNOWN, text: 'Request rejected' },
  ])('preserves a definitive HTTP $status rejection', async ({ status, code, text }) => {
    const fetchThread = stubCreateThread(async () => new Response(text, { status }));

    expect(await createGroupChat(members)).toMatchObject({
      ok: false,
      error: { code, message: `HTTP ${status}: ${text}`, retryable: false },
    });
    expect(fetchThread).toHaveBeenCalledExactlyOnceWith(endpoint, expect.objectContaining({ method: 'POST' }));
  });

  it('preserves an auth rejection received before the response body stalls', async () => {
    const fetchThread = stubCreateThread(async (_url, init) => {
      const signal = init?.signal;
      const body = new ReadableStream({
        start(stream) {
          signal?.addEventListener('abort', () => stream.error(signal.reason), { once: true });
        },
      });
      return new Response(body, { status: 401 });
    });
    const result = createGroupChat(members);
    await vi.runAllTimersAsync();

    expect(fetchThread).toHaveBeenCalledExactlyOnceWith(endpoint, expect.objectContaining({ method: 'POST' }));
    expect(fetchThread.mock.calls[0]?.[1]?.signal?.aborted).toBe(true);
    expect(await result).toMatchObject({ ok: false, error: { code: ErrorCode.AUTH_EXPIRED, retryable: false } });
  });

  it('returns the created chat ID from 201 Location even when its body stalls', async () => {
    const conversationId = '19:created-chat@thread.v2';
    const fetchThread = stubCreateThread(async (_url, init) => {
      const signal = init?.signal;
      const body = new ReadableStream({
        start(stream) {
          signal?.addEventListener('abort', () => stream.error(signal.reason), { once: true });
          setTimeout(() => { if (!signal?.aborted) stream.close(); }, 30_001);
        },
      });
      return new Response(body, { status: 201, headers: { Location: `${endpoint}/${conversationId}` } });
    });
    const result = createGroupChat(members);
    await vi.runAllTimersAsync();
    expect(await result).toMatchObject({ ok: true, value: { conversationId } });
    expect(fetchThread).toHaveBeenCalledOnce();
  });
});
