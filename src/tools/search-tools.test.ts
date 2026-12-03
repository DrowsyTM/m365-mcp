import { describe, it, expect, vi } from 'vitest';
import { getThreadMessages, getConsumptionHorizon, waitForReply } from '../api/chatsvc-api.js';
import { DEFAULT_THREAD_LIMIT, MAX_THREAD_LIMIT } from '../constants.js';
import { ErrorCode } from '../types/errors.js';
import { ok } from '../types/result.js';
import { GetThreadInputSchema, GetActivityInputSchema, invokeTool, prepareToolCall } from './index.js';

vi.mock(import('../api/chatsvc-api.js'), async importOriginal => ({
  ...await importOriginal(),
  getThreadMessages: vi.fn(),
  getConsumptionHorizon: vi.fn(),
  waitForReply: vi.fn(),
}));

const conversationId = '19:abc@thread.tacv2';
const fromUrl = 'https://teams.microsoft.com/l/message/19%3Aabc%40thread.tacv2/170?parentMessageId=160';

describe('GetThreadInputSchema', () => {
  it('accepts conversationId without optional params', () => {
    const result = GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
    });
    expect(result.conversationId).toBe('19:abc@thread.tacv2');
    expect(result.limit).toBe(DEFAULT_THREAD_LIMIT);
    expect(result.order).toBe('desc');
    expect(result.markRead).toBe(false);
    expect(result.startTime).toBeUndefined();
  });

  it('accepts since parameter as ISO string', () => {
    const result = GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
      since: '2026-02-26T00:00:00Z',
    });
    expect(result.startTime).toBe(Date.UTC(2026, 1, 26));
  });

  it('accepts all optional parameters', () => {
    const result = GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
      limit: 10,
      markRead: true,
      order: 'asc',
      since: '2026-02-25T12:00:00Z',
    });
    expect(result.limit).toBe(10);
    expect(result.markRead).toBe(true);
    expect(result.order).toBe('asc');
    expect(result.startTime).toBe(Date.UTC(2026, 1, 25, 12));
  });

  it('rejects empty conversationId', () => {
    expect(() => GetThreadInputSchema.parse({ conversationId: '' })).toThrow();
  });

  it('accepts fromUrl instead of conversationId', () => {
    expect(GetThreadInputSchema.parse({ fromUrl })).toMatchObject({ conversationId, threadRootId: '160' });
  });

  it('rejects when neither conversationId nor fromUrl is provided', () => {
    expect(() => GetThreadInputSchema.parse({ limit: 10 })).toThrow();
  });

  it('rejects limit exceeding max', () => {
    expect(() => GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
      limit: MAX_THREAD_LIMIT + 1,
    })).toThrow();
  });

  it('accepts limit at boundary values', () => {
    // Min boundary
    const minResult = GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
      limit: 1,
    });
    expect(minResult.limit).toBe(1);

    // Max boundary
    const maxResult = GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
      limit: MAX_THREAD_LIMIT,
    });
    expect(maxResult.limit).toBe(MAX_THREAD_LIMIT);
  });

  it('rejects limit of zero', () => {
    expect(() => GetThreadInputSchema.parse({
      conversationId: '19:abc@thread.tacv2',
      limit: 0,
    })).toThrow();
  });
});

describe('thread tool preparation', () => {
  it.each([
    ['teams_get_thread', { conversationId, fromUrl: 'not a Teams link' }, 'fromUrl'],
    ['teams_get_thread', { conversationId, since: 'not a date', cursor: 'older' }, 'since'],
    ['teams_wait_for_reply', { conversationId, fromUrl: 'not a Teams link' }, 'fromUrl'],
  ] as const)('rejects semantic invalid input for %s during preparation', (name, args, field) => {
    expect(prepareToolCall(name, args)).toMatchObject({
      success: false,
      error: { code: ErrorCode.INVALID_INPUT, message: expect.stringContaining(field) },
    });
  });

  it.each([
    { options: { since: '1970-01-01T00:00:00Z', threadRootId: 'explicit' }, startTime: 0, replyToMessageId: 'explicit' },
    { options: { since: 'Fri, 02 Jan 1970 00:00:00 GMT' }, startTime: 86_400_000, replyToMessageId: '160' },
    { options: { since: '' }, startTime: undefined, replyToMessageId: '160' },
    { options: {}, startTime: undefined, replyToMessageId: '160' },
  ])('uses normalized thread inputs with optional timestamp and explicit root: $options', async ({ options, startTime, replyToMessageId }) => {
    vi.mocked(getThreadMessages).mockResolvedValueOnce(ok({ conversationId, messages: [], olderCursor: 'next' }));
    vi.mocked(getConsumptionHorizon).mockResolvedValueOnce(ok({ conversationId, consumptionHorizons: [] }));

    const result = await invokeTool('teams_get_thread', { conversationId: 'ignored', fromUrl, ...options });

    expect(getThreadMessages).toHaveBeenLastCalledWith(conversationId, expect.objectContaining({ startTime, replyToMessageId }));
    expect(result).toMatchObject({
      success: true,
      data: { conversationId, messages: [], messageCount: 0, unreadCount: 0, olderCursor: 'next' },
    });
  });

  it('waits for replies in the conversation from the deep link', async () => {
    vi.mocked(waitForReply).mockResolvedValueOnce(ok({
      timedOut: true, after: '170', nextAfter: '180', newMessages: [], polls: 1, waitedSeconds: 1,
    }));

    const result = await invokeTool('teams_wait_for_reply', { conversationId: 'ignored', fromUrl, after: '170' });

    expect(waitForReply).toHaveBeenLastCalledWith(conversationId, expect.objectContaining({ after: '170' }));
    expect(result).toMatchObject({
      success: true,
      data: { conversationId, timedOut: true, after: '170', nextAfter: '180', count: 0 },
    });
  });
});

describe('GetActivityInputSchema', () => {
  it('accepts empty input for defaults', () => {
    const result = GetActivityInputSchema.parse({});
    expect(result.limit).toBeUndefined();
    expect(result.syncState).toBeUndefined();
  });

  it('accepts limit parameter', () => {
    const result = GetActivityInputSchema.parse({ limit: 100 });
    expect(result.limit).toBe(100);
  });

  it('accepts syncState parameter', () => {
    const result = GetActivityInputSchema.parse({
      syncState: 'eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9...',
    });
    expect(result.syncState).toBe('eyJhbGciOiJIUzI1NiIsInR5cCI6IkpXVCJ9...');
  });

  it('accepts both limit and syncState', () => {
    const result = GetActivityInputSchema.parse({
      limit: 50,
      syncState: 'some-pagination-token',
    });
    expect(result.limit).toBe(50);
    expect(result.syncState).toBe('some-pagination-token');
  });

  it('rejects limit below minimum', () => {
    expect(() => GetActivityInputSchema.parse({ limit: 0 })).toThrow();
  });

  it('rejects limit above maximum', () => {
    expect(() => GetActivityInputSchema.parse({ limit: 201 })).toThrow();
  });

  it('accepts limit at boundary values', () => {
    // Min boundary
    const minResult = GetActivityInputSchema.parse({ limit: 1 });
    expect(minResult.limit).toBe(1);

    // Max boundary
    const maxResult = GetActivityInputSchema.parse({ limit: 200 });
    expect(maxResult.limit).toBe(200);
  });
});
