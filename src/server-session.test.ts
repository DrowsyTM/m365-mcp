import { AsyncResource } from 'node:async_hooks';
import { EventEmitter, once } from 'node:events';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type * as SessionStore from './auth/session-store.js';
import { ok, type Result } from './types/result.js';

const { refresh } = vi.hoisted(() => ({ refresh: vi.fn<() => Promise<Result<void>>>() }));
vi.mock('./auth/token-refresh.js', async importOriginal => ({
  ...await importOriginal<typeof import('./auth/token-refresh.js')>(),
  refreshTokensViaBrowser: refresh,
}));

const tenant = 'ac5e4990-4840-46ba-acec-92ab71dede30';
const first = '934a0a65-5769-4fa2-aa6d-298bedb6443a';
const second = 'f22a39cb-c633-4f79-9f18-4853ca9d5d8d';
const jwt = (payload: Record<string, unknown>) => `eyJ0eXAiOiJKV1QifQ.${Buffer.from(JSON.stringify(payload)).toString('base64url')}.fixture`;

function credentials(oid: string, revision: string) {
  const claims = { oid, tid: tenant, name: oid, exp: Math.floor(Date.now() / 1000) + 3600, jti: revision };
  const bearer = jwt(claims);
  return {
    bearer,
    state: {
      cookies: [
        { domain: '.teams.microsoft.com', name: 'skypetoken_asm', value: jwt({ ...claims, skypeid: `orgid:${oid}` }) },
        { domain: '.teams.microsoft.com', name: 'authtoken', value: bearer },
      ],
      origins: [{
        origin: 'https://teams.microsoft.com',
        localStorage: [{ name: 'fixture-access', value: JSON.stringify({
          credentialType: 'AccessToken', secret: bearer, target: 'substrate.office.com/SubstrateSearch',
          homeAccountId: `${oid}.${tenant}`, realm: tenant,
        }) }],
      }],
    },
  };
}

let home: string;
let store: typeof SessionStore;
let otherRequest: AsyncResource;

beforeEach(async () => {
  home = fs.mkdtempSync(path.join(os.tmpdir(), 'm365-server-session-'));
  vi.stubEnv('HOME', home);
  vi.stubEnv('APPDATA', home);
  vi.stubEnv('USERPROFILE', home);
  vi.resetModules();
  refresh.mockReset();
  otherRequest = new AsyncResource('other-mcp-request');
  store = await import('./auth/session-store.js');
  expect(path.dirname(store.CONFIG_DIR)).toBe(home);
});

afterEach(() => {
  otherRequest.emitDestroy();
  vi.useRealTimers();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  fs.rmSync(home, { recursive: true, force: true });
});

async function callTool(name: string, args: Record<string, unknown>) {
  const { createServer } = await import('./server.js');
  const server = await createServer();
  const client = new Client({ name: 'session-retry-test', version: '1' });
  const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
  try {
    await server.connect(serverTransport);
    await client.connect(clientTransport);
    return await client.callTool({ name, arguments: args });
  } finally {
    await client.close();
    await server.close();
  }
}

const sendSelfNote = () => callTool('teams_send_message', { content: 'Fixture note' });

function switchSession(oid: string) {
  otherRequest.runInAsyncScope(() => {
    store.clearAllLocalData();
    store.writeSessionState(credentials(oid, 'replacement').state, store.readSessionSnapshot().revision);
  });
}

function stalledResponse(status: number, signal?: AbortSignal | null) {
  const body = new ReadableStream({
    start(stream) { signal?.addEventListener('abort', () => stream.error(signal.reason), { once: true }); },
  });
  return new Response(body, { status });
}

function noteResponses(onFirstReply: () => void = () => {}) {
  const bearers: string[] = [];
  vi.stubGlobal('fetch', async (url: string, options: RequestInit) => {
    expect(decodeURIComponent(new URL(url).pathname)).toContain('/48:notes/messages');
    const bearer = new Headers(options.headers).get('authorization');
    if (bearer === null) throw new Error('Expected authenticated note request');
    bearers.push(bearer);
    if (bearers.length === 1) {
      onFirstReply();
      return new Response('Expired fixture token', { status: 401 });
    }
    return Response.json({ OriginalArrivalTime: 1764000000000 });
  });
  return bearers;
}

describe('MCP auth recovery for an in-flight send', () => {
  it.each([
    [second, 'first response'],
    [second, 'refresh completion'],
    [first, 'first response'],
    [first, 'refresh completion'],
  ])('does not retry across reinstall as %s at %s', async (replacement, changeAt) => {
    const original = credentials(first, 'original');
    store.writeSessionState(original.state, store.readSessionSnapshot().revision);
    const bearers = noteResponses(() => { if (changeAt === 'first response') switchSession(replacement); });
    refresh.mockImplementation(async () => {
      if (changeAt === 'refresh completion') switchSession(replacement);
      return ok(undefined);
    });

    expect(await sendSelfNote()).toMatchObject({
      isError: true, content: [{ text: expect.stringContaining('AUTH_INTERACTION_REQUIRED') }],
    });
    expect(bearers).toEqual([`Bearer ${original.bearer}`]);
  });

  it('keeps the receipt when Teams acknowledged a note before a reset', async () => {
    store.writeSessionState(credentials(first, 'original').state, 'missing');
    const fetch = vi.fn(async () => {
      switchSession(second);
      return Response.json({ OriginalArrivalTime: 1764000000000 });
    });
    vi.stubGlobal('fetch', fetch);
    expect(await sendSelfNote()).toMatchObject({ content: [{ text: expect.stringContaining('"success": true') }] });
    expect(fetch).toHaveBeenCalledOnce();
  });

  it.each([200, 403])('withholds old thread data after a reset during a mark returning %i', async status => {
    store.writeSessionState(credentials(first, 'original').state, 'missing');
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      if (init.method === 'PUT') {
        switchSession(second);
        return new Response(null, { status });
      }
      if (!new URL(url).pathname.endsWith('/messages')) return Response.json({});
      return Response.json({ messages: [{ id: '1764000000000', messagetype: 'Text', content: 'Retired thread data' }] });
    });
    const result = await callTool('teams_get_thread', { conversationId: '19:fixture@thread.v2', markRead: true });
    expect(result.content).not.toMatchObject([{ text: expect.stringContaining('Retired thread data') }]);
    if (status === 200) {
      expect(result).toMatchObject({ content: [{ text: expect.stringContaining('"markedAsRead": true') }] });
    } else {
      expect(result).toMatchObject({ isError: true, content: [{ text: expect.stringContaining('AUTH_INTERACTION_REQUIRED') }] });
    }
  });

  it('keeps favorites and calendar usable when only the chatsvc bearer has expired', async () => {
    const { state } = credentials(first, 'original');
    const { requireCsaAuth, requireSkypeSpacesAuth, requireMessageAuth } = await import('./utils/auth-guards.js');
    const token = jwt({ oid: first, tid: tenant, exp: Math.floor(Date.now() / 1000) + 3600 });
    state.origins[0].localStorage.push(
      { name: 'fixture-chatsvcagg.teams.microsoft.com', value: JSON.stringify({ secret: token }) },
      { name: 'fixture-spaces', value: JSON.stringify({ target: 'api.spaces.skype.com', secret: token }) },
    );
    const cookies = state.cookies.map(cookie => cookie.name === 'authtoken' ? { ...cookie, expires: 1 } : cookie);
    store.writeSessionState({ ...state, cookies }, 'missing');
    expect(requireMessageAuth()).toMatchObject({ ok: false, error: { code: 'AUTH_REQUIRED' } });
    expect(requireCsaAuth()).toMatchObject({ ok: true, value: { csaToken: token } });
    expect(requireSkypeSpacesAuth()).toMatchObject({ ok: true, value: { spacesToken: token } });
    const result = await callTool('m365_status', {});
    expect(result.content).toMatchObject([{ text: expect.stringMatching(
      /"messaging":\s*\{\s*"available": false[\s\S]*"favorites":\s*\{\s*"available": true[\s\S]*"calendar":\s*\{\s*"available": true/,
    ) }]);
  });

  it.each([false, true])('handles a first-contact 404 with a slow body; reset during request: %s', async reset => {
    vi.useFakeTimers();
    store.writeSessionState(credentials(first, 'original').state, 'missing');
    const conversationId = `19:${first}_${second}@unq.gbl.spaces`;
    const paths: string[] = [];
    const events = new EventEmitter();
    const dispatched = once(events, 'dispatch');
    vi.stubGlobal('fetch', async (url: string, init: RequestInit) => {
      const path = decodeURIComponent(new URL(url).pathname);
      paths.push(path);
      if (paths.length === 1) {
        if (reset) switchSession(second);
        events.emit('dispatch');
        return stalledResponse(404, init.signal);
      }
      return paths.length === 2 ? Response.json({}, { status: 201 }) : Response.json({ OriginalArrivalTime: 1764000000000 });
    });
    const result = callTool('teams_send_message', { conversationId, content: 'Fixture note' });
    await dispatched;
    await vi.advanceTimersByTimeAsync(35_000);
    if (reset) {
      expect(await result).toMatchObject({ isError: true, content: [{ text: expect.stringContaining('AUTH_INTERACTION_REQUIRED') }] });
      expect(paths).toEqual([expect.stringContaining(`${conversationId}/messages`)]);
    } else {
      expect(await result).toMatchObject({ content: [{ text: expect.stringContaining('"success": true') }] });
      expect(paths).toEqual([
        expect.stringContaining(`${conversationId}/messages`),
        expect.stringMatching(/\/threads$/),
        expect.stringContaining(`${conversationId}/messages`),
      ]);
    }
  });

  it.each([false, true])('does not retry or return the retired mailbox after reset; stalled body: %s', async stall => {
    vi.useFakeTimers();
    store.writeSessionState(credentials(first, 'original').state, 'missing');
    const events = new EventEmitter();
    const dispatched = once(events, 'dispatch');
    const fetch = vi.fn(async (_url: string, init: RequestInit) => {
      if (fetch.mock.calls.length > 1) return Response.json({ EntitySets: [] });
      switchSession(second);
      events.emit('dispatch');
      return stall ? stalledResponse(200, init.signal) : Response.json({ EntitySets: [] });
    });
    vi.stubGlobal('fetch', fetch);
    const result = callTool('outlook_search_email', { query: 'Fixture subject' });
    await dispatched;
    await vi.advanceTimersByTimeAsync(35_000);
    expect(await result).toMatchObject({ isError: true, content: [{ text: expect.stringContaining('AUTH_INTERACTION_REQUIRED') }] });
    expect(fetch).toHaveBeenCalledOnce();
  });

  it.each(['thread', 'activity'])('builds %s links without reloading credentials per message', async surface => {
    const { getThreadMessages } = await import('./api/chatsvc-messaging.js');
    const { getActivityFeed } = await import('./api/chatsvc-activity.js');
    const conversationId = '19:fixture-channel@thread.tacv2';
    store.writeSessionState(credentials(first, 'original').state, 'missing');
    const readFile = vi.spyOn(fs, 'readFileSync');
    async function fetchPage(size: number) {
      vi.stubGlobal('fetch', async () => Response.json({
        messages: Array.from({ length: size }, (_, index) => ({
          id: String(1764000000000 + index), originalarrivaltime: '2025-11-24T14:40:00.000Z',
          messagetype: 'Text', content: 'Fixture message', conversationid: conversationId,
        })),
      }));
      readFile.mockClear();
      const result = surface === 'thread' ? await getThreadMessages(conversationId) : await getActivityFeed();
      expect(result.ok).toBe(true);
      if (!result.ok) throw new Error(result.error.message);
      const links = 'messages' in result.value
        ? result.value.messages.map(message => message.messageLink)
        : result.value.activities.map(activity => activity.activityLink);
      expect(links).toEqual(Array.from({ length: size }, () => expect.stringContaining(`tenantId=${tenant}`)));
      return readFile.mock.calls.filter(([file]) => file === store.SESSION_STATE_PATH).length;
    }
    expect(await fetchPage(1)).toBe(await fetchPage(20));
  });

  it('retries with renewed credentials for the same account', async () => {
    const original = credentials(first, 'original');
    const renewed = credentials(first, 'renewed');
    store.writeSessionState(original.state, store.readSessionSnapshot().revision);
    const bearers = noteResponses();
    refresh.mockImplementation(async () => {
      store.writeSessionState(renewed.state, store.readSessionSnapshot().revision, 'update');
      return ok(undefined);
    });

    expect(await sendSelfNote()).toMatchObject({ content: [{ text: expect.stringContaining('"success": true') }] });
    expect(bearers).toEqual([`Bearer ${original.bearer}`, `Bearer ${renewed.bearer}`]);
  });
});
