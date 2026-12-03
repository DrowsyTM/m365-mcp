import { describe, it, expect, vi, beforeEach } from 'vitest';
import { httpRequest } from '../utils/http.js';
import { requireSubstrateTokenAsync } from '../utils/auth-guards.js';
import { ok } from '../types/result.js';
import { searchEmails } from './substrate-api.js';
import { emailSearchResult, emailSearchResultCalendarResponse } from '../__fixtures__/api-responses.js';
import { invokeTool } from '../tools/registry.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock(import('../utils/auth-guards.js'), async importOriginal => ({
  ...await importOriginal(),
  requireSubstrateTokenAsync: vi.fn(),
}));

const mockHttp = vi.mocked(httpRequest);

function substrateResponse(resultSet: Record<string, unknown>) {
  return ok({ status: 200, headers: new Headers(), data: { EntitySets: [{ ResultSets: [resultSet] }] } });
}

function emailRequest(body: unknown): unknown {
  if (typeof body !== 'string') throw new Error('Expected a JSON email search request');
  return JSON.parse(body).entityRequests[0];
}

beforeEach(() => {
  vi.resetAllMocks();
  vi.mocked(requireSubstrateTokenAsync).mockResolvedValue(ok('substrate-token'));
});

describe('searchEmails', () => {
  it('asks for the date-sorted list without top results', async () => {
    mockHttp.mockResolvedValue(substrateResponse({ Total: 0, MoreResultsAvailable: false, Results: [] }));

    await searchEmails('isread:false');

    expect(emailRequest(mockHttp.mock.calls[0][1]?.body)).toMatchObject({ topResultsCount: 0 });
  });

  it('pages through unread mail without revisiting filtered calendar hits', async () => {
    const query = 'subject:"is:read" is:unread';
    const unreadEmail = (id: string) => ({
      ...emailSearchResult,
      Source: { ...emailSearchResult.Source, ItemRestId: id, IsRead: false },
    });
    mockHttp
      .mockResolvedValueOnce(substrateResponse({
        Total: 99, MoreResultsAvailable: true, Results: [emailSearchResultCalendarResponse, unreadEmail('first')],
      }))
      .mockResolvedValueOnce(substrateResponse({
        Total: 99, MoreResultsAvailable: false, Results: [unreadEmail('second')],
      }));

    const first = await invokeTool('outlook_search_email', { query, size: 2 });
    expect(first).toMatchObject({
      success: true, data: { results: [{ id: 'first', isRead: false }], pagination: { hasMore: true, nextFrom: 2 } },
    });
    if (!first.success) throw new Error(first.error.message);
    const pagination = first.data.pagination;
    if (!pagination || typeof pagination !== 'object' || !('nextFrom' in pagination)) {
      throw new Error('Missing email continuation');
    }
    const { nextFrom } = pagination;
    const second = await invokeTool('outlook_search_email', { query, size: 2, from: nextFrom });
    expect(second).toMatchObject({
      success: true, data: { results: [{ id: 'second', isRead: false }], pagination: { hasMore: false, total: 3 } },
    });
    expect(mockHttp.mock.calls.map(([, request]) => emailRequest(request?.body)))
      .toMatchObject([0, 2].map(from => ({
        from, topResultsCount: 0, query: { queryString: 'subject:"is:read" isread:false', displayQueryString: query },
      })));
  });

  it('offers a continuation when maxResults hides mail on the last service page', async () => {
    mockHttp.mockResolvedValue(substrateResponse({
      Total: 99, MoreResultsAvailable: false,
      Results: [emailSearchResult, emailSearchResultCalendarResponse, emailSearchResult],
    }));
    expect(await invokeTool('outlook_search_email', { query: 'is:read', maxResults: 1 })).toMatchObject({
      success: true, data: { pagination: { returned: 1, hasMore: true, nextFrom: 2, total: 3 } },
    });
  });

  it('advances an entirely filtered page when more source hits exist', async () => {
    mockHttp.mockResolvedValue(substrateResponse({
      Total: 99, MoreResultsAvailable: true, Results: [emailSearchResultCalendarResponse],
    }));
    expect(await invokeTool('outlook_search_email', { query: 'is:read', size: 1 })).toMatchObject({
      success: true, data: { results: [], pagination: { returned: 0, hasMore: true, nextFrom: 1 } },
    });
  });

  it.each([0, -1, 1.5])('rejects an invalid maxResults before fetching: %d', async maxResults => {
    expect(await invokeTool('outlook_search_email', { query: 'is:read', maxResults })).toMatchObject({
      success: false, error: { code: 'INVALID_INPUT' },
    });
    expect(mockHttp).not.toHaveBeenCalled();
  });

  type PageCase = {
    name: string;
    from: number;
    substrateTotal: number;
    moreAvailable?: boolean;
    emails: number;
    calendarResponses: number;
    total: number;
    hasMore: boolean;
  };

  it.each<PageCase>([
    { name: 'more pages: keeps the estimate', from: 0, substrateTotal: 98, moreAvailable: true, emails: 25, calendarResponses: 0, total: 98, hasMore: true },
    { name: 'last page: exact count instead of a high estimate', from: 25, substrateTotal: 98, moreAvailable: false, emails: 16, calendarResponses: 0, total: 41, hasMore: false },
    { name: 'last page: counts filtered calendar responses', from: 0, substrateTotal: 20, moreAvailable: false, emails: 10, calendarResponses: 2, total: 12, hasMore: false },
    { name: 'past the end: keeps the estimate', from: 50, substrateTotal: 98, moreAvailable: false, emails: 0, calendarResponses: 0, total: 98, hasMore: false },
    { name: 'estimate above one page but Substrate has no more', from: 0, substrateTotal: 68, moreAvailable: false, emails: 11, calendarResponses: 0, total: 11, hasMore: false },
    { name: 'no flag from Substrate: falls back to the estimate', from: 0, substrateTotal: 30, emails: 25, calendarResponses: 0, total: 30, hasMore: true },
  ])('$name', async ({ from, substrateTotal, moreAvailable, emails, calendarResponses, total, hasMore }) => {
    mockHttp.mockResolvedValue(substrateResponse({
      Total: substrateTotal,
      ...(moreAvailable !== undefined && { MoreResultsAvailable: moreAvailable }),
      Results: [
        ...Array.from({ length: emails }, () => emailSearchResult),
        ...Array.from({ length: calendarResponses }, () => emailSearchResultCalendarResponse),
      ],
    }));

    const result = await searchEmails('query', { from });

    expect(result).toMatchObject({ ok: true, value: { pagination: { from, total, hasMore, returned: emails } } });
  });
});
