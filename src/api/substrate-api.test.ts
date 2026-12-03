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
      success: true, data: { results: [{ id: 'second', isRead: false }], pagination: { hasMore: false, nextFrom: undefined } },
    });
    if (!second.success) throw new Error(second.error.message);
    expect(second.data.pagination).not.toHaveProperty('total');
    expect(mockHttp.mock.calls.map(([, request]) => emailRequest(request?.body)))
      .toMatchObject([0, 2].map(from => ({
        from, topResultsCount: 0, query: { queryString: 'subject:"is:read" isread:false', displayQueryString: query },
      })));
  });

  it('does not expose an overall count when page sizes reach the same Outlook hits', async () => {
    const ids = Array.from({ length: 8 }, (_, index) => `mail-${index + 1}`);
    const hits = ids.map(id => ({
      ...emailSearchResult,
      Source: { ...emailSearchResult.Source, ItemRestId: id },
    }));
    mockHttp
      .mockResolvedValueOnce(substrateResponse({ Total: 173, MoreResultsAvailable: true, Results: hits }))
      .mockResolvedValueOnce(substrateResponse({ Total: 173, MoreResultsAvailable: false, Results: [] }))
      .mockResolvedValueOnce(substrateResponse({ Total: 8, MoreResultsAvailable: false, Results: hits }));

    const query = 'fixture subject';
    const first = await invokeTool('outlook_search_email', { query, size: 8 });
    expect(first).toMatchObject({
      success: true,
      data: { results: ids.map(id => ({ id })), resultCount: 8, pagination: { hasMore: true, nextFrom: 8 } },
    });

    const terminal = await invokeTool('outlook_search_email', { query, size: 8, from: 8 });
    const wide = await invokeTool('outlook_search_email', { query, size: 25 });
    expect(terminal).toMatchObject({
      success: true, data: { results: [], resultCount: 0, pagination: { hasMore: false, nextFrom: undefined } },
    });
    expect(wide).toMatchObject({
      success: true,
      data: {
        results: ids.map(id => ({ id })), resultCount: 8, pagination: { hasMore: false, nextFrom: undefined },
      },
    });
    expect(mockHttp.mock.calls.map(([, request]) => emailRequest(request?.body))).toMatchObject([
      { from: 0, size: 8 }, { from: 8, size: 8 }, { from: 0, size: 25 },
    ]);
    for (const page of [terminal, wide, first]) {
      if (!page.success) throw new Error(page.error.message);
      expect(page.data.pagination).not.toHaveProperty('total');
    }
  });

  it('offers a continuation when maxResults hides mail on the last service page', async () => {
    mockHttp.mockResolvedValue(substrateResponse({
      Total: 99, MoreResultsAvailable: false,
      Results: [emailSearchResult, emailSearchResultCalendarResponse, emailSearchResult],
    }));
    const result = await invokeTool('outlook_search_email', { query: 'is:read', maxResults: 1 });
    expect(result).toMatchObject({
      success: true, data: { pagination: { returned: 1, hasMore: true, nextFrom: 2 } },
    });
    if (!result.success) throw new Error(result.error.message);
    expect(result.data.pagination).not.toHaveProperty('total');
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
    substrateTotal?: number;
    moreAvailable?: boolean;
    emails: number;
    calendarResponses: number;
    hasMore: boolean;
    nextFrom?: number;
  };

  it.each<PageCase>([
    { name: 'explicit continuation can advance beyond a smaller estimate', from: 0, substrateTotal: 1, moreAvailable: true, emails: 25, calendarResponses: 0, hasMore: true, nextFrom: 25 },
    { name: 'explicit terminal page stops even with a high estimate', from: 25, substrateTotal: 98, moreAvailable: false, emails: 16, calendarResponses: 0, hasMore: false },
    { name: 'filtered calendar responses are not returned on a terminal page', from: 0, substrateTotal: 20, moreAvailable: false, emails: 10, calendarResponses: 2, hasMore: false },
    { name: 'empty terminal page stops even with a high estimate', from: 50, substrateTotal: 98, moreAvailable: false, emails: 0, calendarResponses: 0, hasMore: false },
    { name: 'missing flag: advances a partial page when the estimate leaves more hits', from: 0, substrateTotal: 30, emails: 10, calendarResponses: 2, hasMore: true, nextFrom: 12 },
    { name: 'missing flag: stops on a full page when the estimate is exhausted', from: 25, substrateTotal: 50, emails: 25, calendarResponses: 0, hasMore: false },
    { name: 'missing flag and estimate: advances a full source page', from: 0, emails: 23, calendarResponses: 2, hasMore: true, nextFrom: 25 },
  ])('$name', async ({ from, substrateTotal, moreAvailable, emails, calendarResponses, hasMore, nextFrom }) => {
    mockHttp.mockResolvedValue(substrateResponse({
      ...(substrateTotal !== undefined && { Total: substrateTotal }),
      ...(moreAvailable !== undefined && { MoreResultsAvailable: moreAvailable }),
      Results: [
        ...Array.from({ length: emails }, () => emailSearchResult),
        ...Array.from({ length: calendarResponses }, () => emailSearchResultCalendarResponse),
      ],
    }));

    const result = await searchEmails('query', { from });

    if (!result.ok) throw new Error(result.error.message);
    expect(result.value.pagination).toMatchObject({ from, hasMore, nextFrom, returned: emails });
    expect(result.value.pagination).not.toHaveProperty('total');
  });
});
