import { mkdtempSync, rmSync } from 'node:fs';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StreamableHTTPClientTransport } from '@modelcontextprotocol/sdk/client/streamableHttp.js';
import { createLocalJWKSet, exportJWK, generateKeyPair, SignJWT } from 'jose';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { service } from '../src/app.js';
import { plain } from '../src/mcp.js';
import { normalize } from '../src/mime.js';
import { remote, remoteFromEnv } from '../src/remote.js';
import type { Account, MailProvider } from '../src/types.js';

const account: Account = {
  id: 'test',
  email: 'me@example.org',
  displayName: 'Me',
  provider: 'gmail',
  position: 0,
  aliases: [],
  createdAt: 1,
};
const received = (id: string, headers: Record<string, string> = {}) =>
  normalize(
    'test',
    {
      id,
      threadId: 't-' + id,
      internalDate: '5000',
      labelIds: ['INBOX', 'UNREAD'],
      snippet: 'Notes',
      payload: {
        headers: Object.entries({
          Subject: 'Race schedule',
          From: 'Ada <ada@example.org>',
          To: 'Me <me@example.org>, Bo <bo@example.org>',
          Cc: 'Cy <cy@example.org>',
          'Message-ID': `<${id}@example.org>`,
          ...headers,
        }).map(([name, value]) => ({ name, value })),
      },
    },
    () => {},
  );
const replay = vi.fn<MailProvider['replay']>();
let dir: string, svc: ReturnType<typeof service>, client: Client;
beforeEach(async () => {
  dir = mkdtempSync(join(tmpdir(), 'uh-mcp-'));
  replay.mockReset().mockResolvedValue({});
  const mail = new Map([['t-m1', [received('m1')]]]);
  svc = service(dir, 7777, () => ({
    replay,
    list: async () => ({ ids: ['t-m1'] }),
    history: async () => ({ ids: [], historyId: '20' }),
    profile: async () => '10',
    threads: async (ids) => new Map([...mail].filter(([id]) => ids.includes(id))),
    labels: async () => [],
    contacts: async function* () {},
    download: async () => {},
  }));
  svc.store.put('accounts', '', 'test', account);
  svc.store.update('test', 't-m1', mail.get('t-m1')!);
  svc.engine.start();
  await svc.app.listen({ host: '127.0.0.1', port: 0 });
  const { port } = svc.app.server.address() as AddressInfo;
  client = new Client({ name: 'test', version: '1' });
  await client.connect(
    new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${port}/mcp`)),
  );
});
afterEach(async () => {
  await client.close();
  await svc.app.close();
  rmSync(dir, { recursive: true, force: true });
});
async function use(name: string, args: Record<string, unknown> = {}) {
  const result = await client.callTool({ name, arguments: args });
  const [first] = result.content as { type: string; text: string }[];
  return result.isError
    ? { error: first!.text }
    : (JSON.parse(first!.text) as Record<string, any>);
}
const sent = () =>
  replay.mock.calls.filter(([m]) => m.type === 'sendDraft' && !m.sendAt);

it('lists the tools with annotations and never offers team or AI ones', async () => {
  const { tools } = await client.listTools();
  const names = tools.map((t) => t.name);
  expect(new Set(names).size).toBe(names.length);
  for (const name of ['list_threads', 'send_draft', 'undo_send', 'mark_spam', 'get_availability'])
    expect(names).toContain(name);
  for (const name of ['share_thread', 'query_email_and_calendar', 'invite_teammate'])
    expect(names).not.toContain(name);
  expect(tools.every((t) => t.annotations && t.description)).toBe(true);
  expect(tools.find((t) => t.name === 'send_draft')!.annotations).toMatchObject({
    readOnlyHint: false,
    destructiveHint: true,
  });
});

it('reads mail and reports problems as tool errors', async () => {
  const page = await use('list_threads');
  expect(page.threads).toMatchObject([
    { thread_id: 't-m1', subject: 'Race schedule', is_unread: true },
  ]);
  const thread = await use('get_thread', { thread_id: 't-m1' });
  expect(thread.messages[0]).toMatchObject({
    message_id: 'm1',
    from: 'Ada <ada@example.org>',
  });
  expect(await use('get_message', { message_id: 'nope' })).toEqual({
    error: 'Message not found',
  });
  expect(await use('list_threads', { account: 'x@example.org' })).toEqual({
    error: 'That account is not linked',
  });
  expect(await use('list_threads', { split: 'Nope' })).toEqual({
    error: 'No split named "Nope"',
  });
});

it('drafts a reply to all without the user, and never sends on its own', async () => {
  const { draft } = await use('create_or_update_draft', {
    type: 'reply_all',
    thread_id: 't-m1',
    body: 'Fine <with> me\nThanks',
  });
  expect(draft).toMatchObject({
    subject: 'Re: Race schedule',
    to: ['Ada <ada@example.org>'],
    cc: ['Bo <bo@example.org>', 'Cy <cy@example.org>'],
  });
  const edited = await use('create_or_update_draft', {
    draft_id: draft.draft_id,
    body: 'One & two',
  });
  expect(edited.draft).toMatchObject({ cc: draft.cc, body: 'One & two' });
  expect((await use('list_drafts')).drafts).toHaveLength(1);
  expect(sent()).toHaveLength(0);
  expect(
    await use('create_or_update_draft', { to: ['not an address'] }),
  ).toHaveProperty('error');
}, 20000);

it('holds a sent draft for the undo window, and undo keeps it as a draft', async () => {
  const { draft } = await use('create_or_update_draft', {
    to: ['ada@example.org'],
    subject: 'Hi',
    body: 'Hello',
  });
  const id = draft.draft_id;
  expect((await use('undo_send', { undo_token: id })).status).toBe('send_not_found');
  const queued = await use('send_draft', { draft_id: id });
  expect(queued).toMatchObject({ status: 'scheduled', undo_token: id });
  expect(Date.parse(queued.sends_at) - Date.now()).toBeGreaterThan(50_000);
  expect((await use('get_draft_send_status', { draft_id: id })).status).toBe('pending');
  expect(await use('send_draft', { draft_id: id })).toHaveProperty('error');
  expect((await use('undo_send', { undo_token: id })).status).toBe('canceled');
  expect((await use('get_draft_send_status', { draft_id: id })).status).toBe('idle');
  expect(await use('get_draft', { draft_id: id })).toMatchObject({ body: 'Hello' });
  expect(sent()).toHaveLength(0);
}, 20000);

it('stops a send queued from the app, and lets a failed one be retried', async () => {
  const make = async () =>
    (await use('create_or_update_draft', { to: ['ada@example.org'], body: 'Hello' }))
      .draft.draft_id as string;
  const queued = await make();
  svc.engine.enqueue({
    type: 'sendDraft',
    accountId: 'test',
    draftId: queued,
    undoUntil: Date.now() + 20000,
  });
  expect((await use('undo_send', { undo_token: queued })).status).toBe('canceled');
  expect(sent()).toHaveLength(0);
  const failed = await make();
  await use('send_draft', { draft_id: failed });
  svc.store.put('kv', 'test', 'sendFailed:' + failed, 'Rejected');
  expect((await use('get_draft_send_status', { draft_id: failed })).status).toBe('idle');
  expect((await use('send_draft', { draft_id: failed })).status).toBe('scheduled');
  expect((await use('get_draft_send_status', { draft_id: failed })).status).toBe('pending');
}, 20000);

it('changes threads, reminders and snippets', async () => {
  const t = { thread_id: 't-m1' };
  expect(await use('update_thread', { ...t, mark_starred: true, mark_read: true })).toEqual({
    status: 'done',
  });
  expect(await use('update_thread', t)).toEqual({ error: 'Nothing to change' });
  const at = new Date(Date.now() + 86400000).toISOString();
  await use('create_or_update_reminder', { ...t, remind_at: at });
  expect((await use('list_reminders')).reminders).toMatchObject([
    { thread_id: 't-m1', remind_at: at },
  ]);
  expect(await use('discard_reminder', t)).toEqual({ discarded: true });
  expect(await use('discard_reminder', t)).toEqual({ discarded: false });
  const { id } = await use('create_or_update_snippet', { name: 'Hi', body: '<p>Hello</p>' });
  expect(await use('get_snippet', { id })).toMatchObject({ body: '<p>Hello</p>' });
  expect(await use('discard_snippet', { id })).toEqual({ discarded: true });
  expect(await use('discard_snippet', { id })).toEqual({ discarded: false });
}, 20000);

it('turns HTML into readable text', () => {
  expect(plain('<style>x{}</style><p>A &amp;lt; B</p><p>C</p>')).toBe('A &lt; B\nC');
});

it('keeps the MCP hostname to /mcp, with its own token', async () => {
  const pair = await generateKeyPair('RS256');
  const keys = createLocalJWKSet({
    keys: [{ ...(await exportJWK(pair.publicKey)), kid: 'k', alg: 'RS256' }],
  });
  const site = (url: string, audience: string) =>
    remote({ url, audience, team: 'team.cloudflareaccess.com', email: 'me@example.org' }, keys);
  const token = (aud: string) =>
    new SignJWT({ email: 'me@example.org' })
      .setProtectedHeader({ alg: 'RS256', kid: 'k' })
      .setAudience(aud)
      .setIssuer('https://team.cloudflareaccess.com')
      .setExpirationTime('1m')
      .sign(pair.privateKey);
  const own = mkdtempSync(join(tmpdir(), 'uh-mcp-host-'));
  const hosted = service(own, 7777, undefined, 30000, {
    ...site('https://mail.example.org', 'app'),
    mcp: site('https://mcp.example.org', 'ai'),
  });
  try {
    const post = async (host: string, aud: string | undefined, url = '/mcp', extra = {}) =>
      (
        await hosted.app.inject({
          method: 'POST',
          url,
          headers: {
            host,
            accept: 'application/json, text/event-stream',
            ...(aud ? { 'cf-access-jwt-assertion': await token(aud) } : {}),
            ...extra,
          },
          payload: { jsonrpc: '2.0', id: 1, method: 'tools/list' },
        })
      ).statusCode;
    const mcp = 'mcp.example.org';
    expect(await post(mcp, 'ai')).toBe(200);
    expect(await post(mcp, undefined)).toBe(403);
    expect(await post(mcp, 'app')).toBe(403);
    expect(await post('mail.example.org', 'ai')).toBe(403);
    expect(await post(mcp, 'ai', '/mcp', { origin: 'https://evil.example' })).toBe(403);
    for (const url of ['/api/accounts', '/api/test/modifiers', '/', '/mcp/x', '/MCP', '//mcp', '/mcp%2f..%2fapi'])
      expect(await post(mcp, 'ai', url)).toBe(404);
  } finally {
    await hosted.app.close();
    rmSync(own, { recursive: true, force: true });
  }
});

it('refuses a half-configured or shared MCP application', () => {
  const env = {
    ULTRAHUMAN_PUBLIC_URL: 'https://mail.example.org',
    ULTRAHUMAN_ACCESS_TEAM: 'team.cloudflareaccess.com',
    ULTRAHUMAN_ACCESS_AUD: 'app',
    ULTRAHUMAN_ACCESS_EMAIL: 'me@example.org',
  };
  const ULTRAHUMAN_MCP_URL = 'https://mcp.example.org';
  expect(remoteFromEnv(env)?.mcp).toBeUndefined();
  expect(() => remoteFromEnv({ ...env, ULTRAHUMAN_MCP_URL })).toThrow('together');
  expect(() =>
    remoteFromEnv({ ...env, ULTRAHUMAN_MCP_URL, ULTRAHUMAN_MCP_AUD: 'app' }),
  ).toThrow('its own');
  expect(
    remoteFromEnv({ ...env, ULTRAHUMAN_MCP_URL, ULTRAHUMAN_MCP_AUD: 'ai' })?.mcp?.host,
  ).toBe('mcp.example.org');
});
