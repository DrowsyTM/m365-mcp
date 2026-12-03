import { beforeEach, expect, it, vi } from 'vitest';
import { ErrorCode, createError } from '../types/errors.js';
import { err, ok } from '../types/result.js';
import { requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { httpRequest } from '../utils/http.js';
import { getMessage } from './chatsvc-messaging.js';

vi.mock('../utils/auth-guards.js', () => ({
  requireMessageAuthWithConfig: vi.fn(),
  getTenantId: () => undefined,
  getTeamsBaseUrl: () => 'https://teams.example.test',
}));
vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));

const conversationId = '19:test@thread.v2';
const baseUrl = 'https://teams.example.test';

beforeEach(() => {
  vi.resetAllMocks();
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(err(createError(ErrorCode.AUTH_REQUIRED, 'Sign in first')));
});

it('rejects a missing message ID before checking credentials', async () => {
  expect(await getMessage(conversationId, '')).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
  expect(requireMessageAuthWithConfig).not.toHaveBeenCalled();
});

it.each(['.', '..', 'has space', 'has\nnewline', 'part/number', 'part\\number', 'part%20number', 'number?', 'number#'])(
  'rejects a value that is not a plain message ID: %j', async messageId => {
    expect(await getMessage(conversationId, messageId)).toMatchObject({ ok: false, error: { code: ErrorCode.INVALID_INPUT } });
    expect(requireMessageAuthWithConfig).not.toHaveBeenCalled();
    expect(httpRequest).not.toHaveBeenCalled();
  },
);

it.each(['1764000000000', 'msg_1.2-3'])('fetches exactly the requested message at its normal endpoint: %s', async id => {
  vi.mocked(requireMessageAuthWithConfig).mockReturnValue(ok({
    auth: { skypeToken: 'test', authToken: 'test', userMri: '8:orgid:test' }, region: 'amer', baseUrl,
  }));
  vi.mocked(httpRequest).mockResolvedValue(ok({
    status: 200, headers: new Headers(), data: { id, content: 'Hello', originalarrivaltime: '2026-11-25T00:00:00Z' },
  }));

  expect(await getMessage(conversationId, id)).toMatchObject({ ok: true, value: { id, content: 'Hello' } });
  expect(httpRequest).toHaveBeenCalledExactlyOnceWith(
    `${baseUrl}/api/chatsvc/amer/v1/users/ME/conversations/${encodeURIComponent(conversationId)}/messages/${id}`,
    expect.objectContaining({ method: 'GET' }),
  );
});
