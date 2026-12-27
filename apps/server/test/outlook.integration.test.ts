import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { service } from '../src/app.js';
import { kql } from '../src/outlook.js';
import type { Account, Attachment, Draft, Label, ListId, Modifier, Thread } from '../src/types.js';
import { graphFake } from './graph-fake.js';

const me = 'me@contoso.example';
let dir: string,
  graph: Awaited<ReturnType<typeof graphFake>>,
  svc: ReturnType<typeof service>,
  a: string;
beforeEach(async () => {
  graph = await graphFake(me);
  vi.stubEnv('MICROSOFT_LOGIN_BASE_URL', graph.origin);
  vi.stubEnv('MICROSOFT_GRAPH_BASE_URL', graph.url);
  vi.stubEnv('MICROSOFT_CLIENT_ID', 'app');
  dir = mkdtempSync(join(tmpdir(), 'uh-outlook-'));
  svc = service(dir, 7777);
});
afterEach(async () => {
  await svc.app.close();
  await graph.close();
  vi.unstubAllEnvs();
  rmSync(dir, { recursive: true, force: true });
});
async function sync() {
  while (await svc.engine.syncPage(a));
}
async function connect() {
  const start = await svc.app.inject({ method: 'POST', url: '/api/accounts/microsoft/start' });
  const auth = new URL(start.json().url);
  const callback = await svc.app.inject('/oauth2/callback?code=c&state=' + auth.searchParams.get('state'));
  expect(callback.statusCode).toBe(200);
  const accounts = (await svc.app.inject('/api/accounts')).json<Account[]>();
  a = accounts.find((x) => x.provider === 'outlook')!.id;
  await sync();
  await sync();
  return { auth, attempt: start.json().attemptId as string };
}
const threads = (list: ListId) => svc.store.page(a, list).threads;
const ids = (list: ListId) => threads(list).map((t) => t.id);
async function run(m: Modifier) {
  const { id } = svc.engine.enqueue(m);
  while (await svc.engine.replayOne(a));
  return svc.engine.getJob(id);
}
const retry = async (id: string) => {
  svc.store.write({ ...svc.store.job(id)!, next: 0 });
  await svc.engine.replayOne(a);
  return svc.engine.getJob(id);
};
const draft = (patch: Partial<Draft> = {}): Draft => ({
  id: 'compose',
  accountId: a,
  kind: 'new',
  from: { email: me },
  to: [{ email: 'ada@example.org' }],
  cc: [],
  bcc: [{ email: 'private@example.org' }],
  subject: 'Plans',
  bodyHtml: '<b>Hello</b>',
  attachments: [],
  updatedAt: Date.now(),
  ...patch,
});
const upload = async (filename: string, bytes: Buffer) =>
  (
    await svc.app.inject({
      method: 'POST',
      url: `/api/${a}/attachments?filename=${filename}&mimeType=text/plain`,
      headers: { 'content-type': 'application/octet-stream' },
      payload: bytes,
    })
  ).json<Attachment>();

it('signs in as a public PKCE client on the localhost redirect Entra allows', async () => {
  const { auth, attempt } = await connect();
  expect(auth.pathname).toBe('/common/oauth2/v2.0/authorize');
  expect(auth.searchParams.get('redirect_uri')).toBe('http://localhost:7777/oauth2/callback');
  expect(auth.searchParams.get('code_challenge_method')).toBe('S256');
  expect(auth.searchParams.get('scope')).toContain('offline_access');
  expect((await svc.app.inject('/api/accounts/microsoft/attempts/' + attempt)).json()).toEqual({
    status: 'connected',
    accountId: a,
  });
  expect((await svc.app.inject('/api/accounts')).json()).toMatchObject([{ provider: 'outlook', email: me }]);
  // Refresh tokens rotate; the replacement has to be kept.
  const saved = () => JSON.parse(readFileSync(join(dir, 'tokens', a + '.json'), 'utf8')).refresh_token;
  const before = saved();
  await svc.auth.token(a, true);
  expect(graph.calls).toContain('TOKEN refresh_token');
  expect(saved()).not.toBe(before);
});
it('explains a missing client id, and keeps same-address accounts at two providers apart', async () => {
  vi.stubEnv('MICROSOFT_CLIENT_ID', '');
  const start = await svc.app.inject({ method: 'POST', url: '/api/accounts/microsoft/start' });
  expect(start.statusCode).toBe(503);
  expect(start.json().error).toMatch(/Microsoft application/);
  vi.stubEnv('MICROSOFT_CLIENT_ID', 'app');
  svc.store.put('accounts', '', 'g', { id: 'g', provider: 'gmail', email: me, position: 0, aliases: [] });
  await connect();
  expect(a).not.toBe('g');
  expect(svc.store.all('accounts', '')).toHaveLength(2);
});
it('backfills every folder once, then follows changes, moves and purges by delta', async () => {
  const clients = graph.folder('Clients');
  const root = graph.add({ conversationId: "C'1", subject: 'Race schedule' });
  graph.add({
    conversationId: "C'1",
    subject: 'Re: Race schedule',
    parentFolderId: 'F-sent',
    isRead: true,
    from: { emailAddress: { address: me } },
    toRecipients: [{ emailAddress: { address: 'ada@example.org' } }],
  });
  const other = graph.add({ inferenceClassification: 'other', categories: ['Travel'], flag: { flagStatus: 'flagged' } });
  const filed = graph.add({ parentFolderId: clients });
  for (let i = 0; i < 120; i++) graph.add({ isRead: true });
  await connect();
  expect(svc.store.page(a, 'inbox', undefined, 200).threads).toHaveLength(122);
  expect(threads('other').map((t) => t.id)).toEqual([other.conversationId]);
  expect(ids('starred')).toEqual([other.conversationId]);
  expect(ids('label:category:Travel')).toEqual([other.conversationId]);
  expect(ids(`label:folder:${clients}`)).toEqual([filed.conversationId]);
  expect(ids('sent')).toEqual(["C'1"]);
  const race = () => svc.store.project(a, "C'1");
  expect(race()).toMatchObject({ messageCount: 2, unreadCount: 1 });

  const quiet = graph.calls.length;
  await sync();
  // Nothing changed, so no conversation should be fetched again.
  expect(graph.calls.slice(quiet).filter((c) => c === 'GET /me/messages')).toEqual([]);

  graph.add({ conversationId: "C'1", subject: 'Re: Race schedule' });
  root.isRead = true;
  graph.touch(root);
  graph.move(other, 'F-archive');
  graph.remove(filed);
  await sync();
  expect(race()).toMatchObject({ messageCount: 3, unreadCount: 1 });
  expect(ids('done')).toContain(other.conversationId);
  expect(ids('all')).not.toContain(filed.conversationId);
});
it('rescans when the delta token expires and drops what vanished meanwhile', async () => {
  const gone = graph.add(),
    kept = graph.add();
  await connect();
  graph.messages.delete(gone.id);
  const cp = svc.store.get<{ start: string }>('sync', a, 'checkpoint')!;
  const links = Object.fromEntries(
    Object.keys(JSON.parse(cp.start)).map((f) => [f, `${graph.url}/me/mailFolders/${f}/messages/delta?$deltatoken=expired`]),
  );
  svc.store.put('sync', a, 'checkpoint', { ...cp, start: JSON.stringify(links) });
  await sync();
  await sync();
  expect(ids('inbox')).toEqual([kept.conversationId]);
});
it('treats folders nested under Deleted Items as trash and names nested folders by path', async () => {
  const work = graph.folder('Work'),
    child = graph.folder('Bills', work),
    old = graph.folder('Old', 'F-deleted');
  const m = graph.add({ parentFolderId: old });
  await connect();
  expect(ids('trash')).toEqual([m.conversationId]);
  const labels = (await svc.app.inject(`/api/${a}/labels`)).json<Label[]>().filter((l) => l.type === 'user');
  expect(labels).toMatchObject([
    { name: 'Work', kind: 'folder' },
    { id: 'folder:' + child, name: 'Work/Bills', parentId: 'folder:' + work },
    { id: 'category:Travel', kind: 'category' },
  ]);
});
it('maps label edits onto moves, flags, focus and categories without dragging sent mail along', async () => {
  const clients = graph.folder('Clients');
  const root = graph.add({ conversationId: 'C1' });
  const mine = graph.add({
    conversationId: 'C1',
    parentFolderId: 'F-sent',
    isRead: true,
    from: { emailAddress: { address: me } },
    toRecipients: [{ emailAddress: { address: 'ada@example.org' } }],
  });
  const note = graph.add({ conversationId: 'C2', from: { emailAddress: { address: me } } });
  await connect();
  const common = { accountId: a, threadIds: ['C1'] };
  const where = () => [root.parentFolderId, mine.parentFolderId];
  await run({ type: 'markRead', ...common, read: true });
  await run({ type: 'star', ...common, starred: true });
  await run({ type: 'modifyLabels', ...common, add: ['category:Travel'], remove: ['IMPORTANT'] });
  expect(root).toMatchObject({
    isRead: true,
    flag: { flagStatus: 'flagged' },
    categories: ['Travel'],
    inferenceClassification: 'other',
  });
  await run({ type: 'modifyLabels', ...common, add: [], remove: ['INBOX'] });
  expect(where()).toEqual(['F-archive', 'F-sent']);
  await run({ type: 'modifyLabels', ...common, add: ['INBOX', 'UNREAD'], remove: [] });
  expect(where()).toEqual(['F-inbox', 'F-sent']);
  expect([root.isRead, mine.isRead]).toEqual([false, true]);
  await run({ type: 'modifyLabels', ...common, add: ['folder:' + clients], remove: ['INBOX'] });
  expect(where()).toEqual([clients, 'F-sent']);
  await run({ type: 'trash', ...common });
  expect(where()).toEqual(['F-deleted', 'F-deleted']);
  await run({ type: 'untrash', ...common });
  expect(where()).toEqual(['F-inbox', 'F-sent']);
  await run({ type: 'deleteForever', ...common });
  expect([...graph.messages.keys()]).toEqual([note.id]);
  // A note to self is received mail too, so it can leave and re-enter the inbox.
  await run({ type: 'snooze', accountId: a, threadIds: ['C2'], until: Date.now() + 1e6 });
  expect(note.parentFolderId).toBe('F-archive');
  await run({ type: 'snooze', accountId: a, threadIds: ['C2'], until: null });
  expect(note.parentFolderId).toBe('F-inbox');
});
it('creates categories for labels and nested folders for moves', async () => {
  await connect();
  expect((await run({ type: 'createLabel', accountId: a, name: 'VIP' })).createdLabelId).toBe('category:VIP');
  expect(graph.categories).toContain('VIP');
  const job = await run({ type: 'createLabel', accountId: a, name: 'Work/Bills', kind: 'folder' });
  const made = graph.folders.get(job.createdLabelId!.slice(7))!;
  expect(made.displayName).toBe('Bills');
  expect(graph.folders.get(made.parent!)!.displayName).toBe('Work');
});
it('saves one draft in the conversation, uploads each attachment once and sends it', async () => {
  const root = graph.add({ conversationId: 'C1' });
  await connect();
  const small = await upload('a.txt', Buffer.from('small')),
    bytes = Buffer.alloc(7 * 1024 * 1024, 'x'),
    large = await upload('b.txt', bytes);
  const reply = draft({
    kind: 'reply',
    threadId: 'C1',
    inReplyToMessageId: root.id,
    attachments: [small, large],
  });
  expect(await run({ type: 'saveDraft', accountId: a, draft: reply })).toMatchObject({ status: 'done' });
  await run({ type: 'saveDraft', accountId: a, draft: { ...reply, bodyHtml: 'Second' } });
  const drafts = [...graph.messages.values()].filter((m) => m.isDraft);
  expect(drafts).toHaveLength(1);
  expect(drafts[0]).toMatchObject({ conversationId: 'C1', body: { content: 'Second' } });
  expect(drafts[0]!.attachments.map((x) => [x.name, x.size])).toEqual([['a.txt', 5], ['b.txt', bytes.length]]);
  expect(drafts[0]!.attachments[1]!.bytes.equals(bytes)).toBe(true);
  expect(graph.calls.filter((c) => c.endsWith('createUploadSession'))).toHaveLength(1);
  await run({ type: 'saveDraft', accountId: a, draft: { ...reply, attachments: [small] } });
  expect(drafts[0]!.attachments.map((x) => x.name)).toEqual(['a.txt']);

  expect(await run({ type: 'sendDraft', accountId: a, draftId: reply.id })).toMatchObject({ status: 'done' });
  expect(graph.delivered).toHaveLength(1);
  expect(graph.delivered[0]!.bccRecipients).toEqual([{ emailAddress: { address: 'private@example.org' } }]);
  await sync();
  expect(svc.store.project(a, 'C1')).toMatchObject({ messageCount: 2, hasDrafts: false });
  expect(ids('sent')).toEqual(['C1']);
});
it('does not send twice when the answer to a send is lost', async () => {
  await connect();
  await run({ type: 'saveDraft', accountId: a, draft: draft() });
  graph.hooks.intercept = (method, path) => (method === 'POST done' && path.endsWith('/send') ? 'drop' : undefined);
  const { id } = svc.engine.enqueue({ type: 'sendDraft', accountId: a, draftId: 'compose' });
  await svc.engine.replayOne(a);
  expect(svc.engine.getJob(id).status).toBe('pending');
  graph.hooks.intercept = undefined;
  expect((await retry(id)).status).toBe('done');
  expect(graph.delivered).toHaveLength(1);
});
it('finds the draft an interrupted save created instead of making another', async () => {
  await connect();
  graph.hooks.intercept = (method, path) => (method === 'POST done' && path === '/me/messages' ? 'drop' : undefined);
  const { id } = svc.engine.enqueue({ type: 'saveDraft', accountId: a, draft: draft() });
  await svc.engine.replayOne(a);
  graph.hooks.intercept = undefined;
  expect((await retry(id)).status).toBe('done');
  expect(graph.messages.size).toBe(1);
  await run({ type: 'discardDraft', accountId: a, draftId: 'compose' });
  expect([...graph.messages.values()][0]!.parentFolderId).toBe('F-deleted');
});
it('opens bodies, inline images and attachments', async () => {
  const file = { '@odata.type': '#microsoft.graph.fileAttachment', contentType: 'image/png' };
  const m = graph.add({
    body: { contentType: 'html', content: '<img src="cid:logo">' },
    internetMessageHeaders: [{ name: 'List-Unsubscribe', value: '<mailto:leave@example.org?subject=bye>' }],
    attachments: [{ ...file, id: 'I', name: 'logo.png', contentId: 'logo', isInline: true, size: 3, bytes: Buffer.from('png') }],
  });
  await connect();
  const t = (await svc.app.inject(`/api/${a}/threads/${m.conversationId}`)).json<Thread>();
  expect(t.messages![0]).toMatchObject({
    bodyHtml: '<img src="cid:logo">',
    attachments: [{ filename: 'logo.png', contentId: 'logo', isInline: true }],
  });
  expect((await svc.app.inject(t.messages![0]!.attachments[0]!.url!)).body).toBe('png');
  await run({ type: 'unsubscribe', accountId: a, threadId: t.id, messageId: m.id });
  expect(graph.delivered).toMatchObject([
    { subject: 'bye', toRecipients: [{ emailAddress: { address: 'leave@example.org' } }] },
  ]);
});
it('retries only the throttled part of a batch', async () => {
  const m = graph.add();
  await connect();
  let left = 1;
  graph.hooks.intercept = (method, path) =>
    method === 'PATCH' && path.endsWith(m.id) && left-- > 0
      ? { status: 429, headers: { 'Retry-After': '0' }, body: {} }
      : undefined;
  expect(await run({ type: 'markRead', accountId: a, threadIds: [m.conversationId], read: true })).toMatchObject({
    status: 'done',
  });
  expect(m.isRead).toBe(true);
});
it('searches bodies on the server, imports contacts and round-trips automatic replies', async () => {
  const m = graph.add({ body: { contentType: 'text', content: 'orange marmalade' } });
  await connect();
  const found = await svc.app.inject(`/api/${a}/search?remote=1&q=marmalade`);
  expect(found.json().threads.map((t: Thread) => t.id)).toEqual([m.conversationId]);
  await svc.engine.importContacts(a);
  expect(svc.store.contacts(a, 'grace')).toMatchObject([{ email: 'grace@example.org', name: 'Grace', company: 'Navy' }]);
  const vacation = {
    enabled: true,
    firstDay: '2026-05-01',
    lastDay: '2026-05-04',
    subject: '',
    messageText: 'Back <soon>\n& rested',
    contactsOnly: true,
    domainOnly: false,
  };
  const url = `/api/${a}/out-of-office`;
  expect((await svc.app.inject({ method: 'PUT', url, payload: vacation })).json()).toEqual(vacation);
  expect(graph.settings.status).toBe('scheduled');
});
it('never sends the token to another host', async () => {
  graph.add();
  await connect();
  const cp = svc.store.get<{ start: string }>('sync', a, 'checkpoint')!;
  const seen = vi.fn();
  const real = fetch;
  vi.stubGlobal('fetch', (url: string, init: RequestInit) => {
    seen(String(url));
    return real(url, init);
  });
  const p = svc.engine.provider(a);
  await expect(p.list('https://evil.example/v1.0/me/messages', 'x')).rejects.toThrow(/Unexpected/);
  expect(seen).not.toHaveBeenCalled();
  vi.unstubAllGlobals();
  expect(cp.start).toContain(graph.url);
});
it('translates queries it can express and declines the rest', () => {
  expect(kql('from:ada subject:"race day" -digest')).toBe('from:"ada" AND subject:"race day" AND NOT "digest"');
  expect(kql('has:attachment after:2026/05/01')).toBe('hasAttachments:true AND received>=2026-05-01');
  for (const q of ['is:starred', '(a OR b)', 'label:work', 'before:soon']) expect(kql(q)).toBeUndefined();
});
