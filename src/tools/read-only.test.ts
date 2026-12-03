import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { getThreadMessages, markAsRead } from '../api/chatsvc-api.js';
import { clearAllLocalData } from '../auth/session-store.js';
import { createServer } from '../server.js';
import { ok } from '../types/result.js';

vi.mock(import('../api/chatsvc-api.js'), async importOriginal => ({
  ...await importOriginal(),
  getThreadMessages: vi.fn(),
  getConsumptionHorizon: vi.fn(async (conversationId: string) => ok({ conversationId, consumptionHorizons: [] })),
  markAsRead: vi.fn(async (conversationId: string, markedUpTo: string) => ok({ conversationId, markedUpTo })),
}));
vi.mock(import('../auth/session-store.js'), async importOriginal => ({
  ...await importOriginal(),
  withCurrentSession: <T>(run: (session: { generation: string; identity: null }) => T) => run({ generation: 'fixture', identity: null }),
  hasSessionState: () => false,
  isSessionLikelyExpired: () => true,
  readSessionState: () => ({ origins: [], cookies: [] }),
  withSessionTransaction: <T>(run: () => T) => run(),
  clearAllLocalData: vi.fn(),
}));
vi.mock(import('../auth/token-extractor.js'), async importOriginal => ({
  ...await importOriginal(),
  getSubstrateTokenStatus: () => ({ hasToken: true, minutesRemaining: 60 }),
  getMessageAuthStatus: () => ({ hasToken: true }),
  extractMessageAuth: () => ({ skypeToken: 'test', authToken: 'test', userMri: '8:orgid:test' }),
  extractSkypeAuth: () => ({ skypeToken: 'test', userMri: '8:orgid:test' }),
  extractCsaToken: () => 'test',
  extractSkypeSpacesToken: () => 'test',
}));
vi.mock(import('../auth/token-refresh.js'), async importOriginal => ({
  ...await importOriginal(),
  refreshTokensViaBrowser: async () => { throw new Error('Background sign-in must not run in this test'); },
}));
vi.mock(import('../auth/token-refresh-http.js'), async importOriginal => ({
  ...await importOriginal(),
  refreshTokensViaHttp: async () => { throw new Error('HTTP refresh must not run in this test'); },
}));
vi.mock('../browser/context.js', () => ({
  createBrowserContext: async () => { throw new Error('Browser must not open in this test'); },
}));

const conversationId = '19:test@thread.v2';
const message = {
  id: '123', conversationId, content: 'Hello', contentType: 'Text',
  sender: { mri: '8:orgid:sender' }, timestamp: '2026-11-25T00:00:00Z',
};
const writeTools = [
  'teams_send_message', 'teams_edit_message', 'teams_delete_message', 'teams_create_group_chat',
  'teams_add_favorite', 'teams_remove_favorite', 'teams_save_message', 'teams_unsave_message',
  'teams_update_section', 'teams_mark_read', 'teams_add_reaction', 'teams_remove_reaction',
  'teams_submission_action', 'teams_download_file',
];

beforeEach(() => {
  vi.clearAllMocks();
  vi.mocked(getThreadMessages).mockResolvedValue(ok({ conversationId, messages: [message] }));
  vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new Error('Unexpected network request')));
});
afterEach(() => {
  vi.unstubAllEnvs();
  vi.unstubAllGlobals();
});

async function withClient(readOnly: boolean, run: (client: Client) => Promise<void>): Promise<void> {
  vi.stubEnv('TEAMS_MCP_READ_ONLY', readOnly ? 'true' : undefined);
  const server = await createServer();
  const client = new Client({ name: 'read-only-test', version: '1' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  try {
    await server.connect(serverTransport);
    await client.connect(clientTransport);
    await run(client);
  } finally {
    await client.close();
    await server.close();
  }
}

it.each([
  { mode: 'full', readOnly: false },
  { mode: 'read-only', readOnly: true },
])('exposes only the canonical session and mail search names in $mode mode', ({ readOnly }) => withClient(readOnly, async client => {
  const { tools } = await client.listTools();
  const names = tools.map(tool => tool.name);
  expect(names).toEqual(expect.arrayContaining(['m365_login', 'm365_status', 'outlook_search_email']));
  for (const [name, args] of [
    ['teams_login', {}],
    ['teams_status', {}],
    ['teams_search_email', { query: 'Fixture subject' }],
  ] as const) {
    expect(names).not.toContain(name);
    const response = await client.callTool({ name, arguments: args });
    expect(response).toMatchObject({ isError: true, content: [{
      text: expect.stringContaining(`Unknown tool: ${name}`),
    }] });
  }

  const login = await client.callTool({ name: 'm365_login' });
  expect(login.content).toMatchObject([{ text: expect.stringContaining('Already authenticated.') }]);
  const status = await client.callTool({ name: 'm365_status' });
  expect(status.content).toMatchObject([{ text: expect.stringContaining('"available": true') }]);
  const invalidSearch = await client.callTool({ name: 'outlook_search_email' });
  expect(invalidSearch).toMatchObject({ isError: true, content: [{
    text: expect.stringContaining('"errorCode": "INVALID_INPUT"'),
  }] });
}));

it('leaves write tools, discovery schemas, and mark-as-read available by default', () => withClient(false, async client => {
  const { tools } = await client.listTools();
  expect(tools.map(tool => tool.name)).toEqual(expect.arrayContaining(writeTools));
  for (const [name, flag] of [['teams_get_thread', 'markRead'], ['m365_login', 'forceNew']]) {
    const prop = tools.find(tool => tool.name === name)?.inputSchema.properties?.[flag];
    expect(prop).toMatchObject({ type: 'boolean' });
    expect(prop).not.toHaveProperty('const');
  }
  const response = await client.callTool({ name: 'teams_get_thread', arguments: { conversationId, markRead: true } });
  expect(response.content).toMatchObject([{ text: expect.stringContaining('"markedAsRead": true') }]);
  expect(markAsRead).toHaveBeenCalledWith(conversationId, message.id);

  const forcedLogin = await client.callTool({ name: 'm365_login', arguments: { forceNew: true } });
  expect(forcedLogin).toMatchObject({ isError: true, content: [{
    text: expect.stringContaining('Browser must not open in this test'),
  }] });
  expect(clearAllLocalData).toHaveBeenCalledOnce();
}));

it('hides write tools and denies direct MCP calls to them', () => withClient(true, async client => {
  const { tools } = await client.listTools();
  const names = tools.map(tool => tool.name);
  expect(names).toEqual(expect.arrayContaining(['teams_search', 'teams_get_email', 'teams_get_transcript', 'teams_get_shared_files']));
  for (const name of writeTools) {
    expect(names).not.toContain(name);
    const response = await client.callTool({ name, arguments: {} });
    expect(response).toMatchObject({ isError: true, content: [{ text: expect.stringContaining('"errorCode": "ACCESS_DENIED"') }] });
  }
}));

it('blocks the two write options before their handlers but still reads threads', () => withClient(true, async client => {
  const { tools } = await client.listTools();
  expect(tools.find(tool => tool.name === 'teams_get_thread')?.inputSchema.properties?.markRead).toMatchObject({ const: false });
  expect(tools.find(tool => tool.name === 'm365_login')?.inputSchema.properties?.forceNew).toMatchObject({ const: false });
  for (const [name, args] of [
    ['teams_get_thread', { conversationId, markRead: true }],
    ['m365_login', { forceNew: true }],
  ] as const) {
    const response = await client.callTool({ name, arguments: args });
    expect(response).toMatchObject({ isError: true, content: [{ text: expect.stringContaining('"errorCode": "ACCESS_DENIED"') }] });
  }
  expect(getThreadMessages).not.toHaveBeenCalled();
  expect(clearAllLocalData).not.toHaveBeenCalled();

  const thread = await client.callTool({ name: 'teams_get_thread', arguments: { conversationId, markRead: false } });
  expect(thread.content).toMatchObject([{ text: expect.stringContaining('"content": "Hello"') }]);
  expect(markAsRead).not.toHaveBeenCalled();
  const missingInput = await client.callTool({ name: 'teams_get_thread' });
  expect(missingInput).toMatchObject({
    isError: true,
    content: [{ text: expect.stringContaining('Provide either conversationId or fromUrl') }],
  });
}));
