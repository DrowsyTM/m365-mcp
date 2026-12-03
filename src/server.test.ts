import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js';
import { expect, it, vi } from 'vitest';

vi.mock('./browser/context.js', async importOriginal => ({
  ...await importOriginal<typeof import('./browser/context.js')>(),
  createBrowserContext: async () => { throw new Error('Browser unavailable'); },
}));

it('returns the tool, HTTP refresh and browser errors to the MCP client', async () => {
  const home = fs.mkdtempSync(path.join(os.tmpdir(), 'm365-server-diagnostics-'));
  vi.stubEnv('HOME', home);
  vi.stubEnv('APPDATA', home);
  vi.stubEnv('USERPROFILE', home);
  vi.resetModules();
  vi.stubGlobal('fetch', vi.fn().mockRejectedValue(new Error('Unexpected network request')));
  try {
    const { CONFIG_DIR, readSessionSnapshot, writeSessionState } = await import('./auth/session-store.js');
    expect(path.dirname(CONFIG_DIR)).toBe(home);
    const oid = '934a0a65-5769-4fa2-aa6d-298bedb6443a';
    const tid = 'ac5e4990-4840-46ba-acec-92ab71dede30';
    const token = (payload: Record<string, unknown>) => `eyJ0eXAiOiJKV1QifQ.${Buffer.from(JSON.stringify(payload)).toString('base64url')}.fixture`;
    const claims = { oid, tid, exp: Math.floor(Date.now() / 1000) + 3600 };
    writeSessionState({
      cookies: [
        { domain: '.teams.microsoft.com', name: 'skypetoken_asm', value: token({ ...claims, skypeid: `orgid:${oid}` }) },
        { domain: '.teams.microsoft.com', name: 'authtoken', value: token(claims) },
      ],
      origins: [{ origin: 'https://teams.microsoft.com', localStorage: [] }],
    }, readSessionSnapshot().revision);

    const { createServer } = await import('./server.js');
    const server = await createServer();
    const client = new Client({ name: 'test', version: '1' });
    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair();
    try {
      await server.connect(serverTransport);
      await client.connect(clientTransport);
      const response = await client.callTool({ name: 'teams_get_favorites', arguments: {} });
      expect(response.isError).toBe(true);
      const [content] = response.content as Array<{ text: string }>;
      const failure = JSON.parse(content.text);
      expect(failure.errorCode).toBe('AUTH_REQUIRED');
      expect(failure.error).toContain('CSA token required for favourites is missing or expired');
      expect(failure.error).toContain('refreshToken: false');
      expect(failure.error).toContain('Browser unavailable');
      expect(content.text).not.toContain('forceNew');
    } finally {
      await client.close();
      await server.close();
    }
  } finally {
    vi.unstubAllGlobals();
    vi.unstubAllEnvs();
    fs.rmSync(home, { recursive: true, force: true });
  }
});
