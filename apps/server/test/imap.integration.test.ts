import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import type { AddressInfo } from 'node:net';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { resolveSrv } from 'node:dns/promises';
import imapkit from 'imapkit';
import { simpleParser } from 'mailparser';
import { SMTPServer } from 'smtp-server';
import { service } from '../src/app.js';
import { preview, upgradeCredentials } from '../src/imap.js';
import type { Account, Draft, Label, ListId, Modifier, Thread } from '../src/types.js';

vi.mock('node:dns/promises', async (load) => ({
  ...(await load<typeof import('node:dns/promises')>()),
  resolveSrv: vi.fn(),
}));

const me = 'me@example.org',
  password = 'correct horse';
const mail = (
  id: string,
  subject: string,
  { from = 'Ada <ada@example.org>', to = me, extra = '', body = 'Hello there' } = {},
) =>
  `From: ${from}\r\nTo: ${to}\r\nSubject: ${subject}\r\nMessage-ID: <${id}@example.org>\r\nDate: Fri, 01 May 2026 10:00:00 +0000\r\n${extra}\r\n${body}\r\n`;
const multipart = [
  'From: Ada <ada@example.org>',
  'To: ' + me,
  'Subject: =?utf-8?Q?R=C3=A9sum=C3=A9?=',
  'Message-ID: <files@example.org>',
  'MIME-Version: 1.0',
  'Content-Type: multipart/mixed; boundary=b',
  '',
  '--b',
  'Content-Type: text/html; charset=iso-8859-1',
  'Content-Transfer-Encoding: quoted-printable',
  '',
  '<p>caf=E9 <b>notes</b></p>',
  '--b',
  'Content-Type: text/csv; name=data.csv',
  'Content-Disposition: attachment; filename=data.csv',
  'Content-Transfer-Encoding: base64',
  '',
  Buffer.from('a,b\r\n1,2\r\n').toString('base64'),
  '--b--',
  '',
].join('\r\n');

let dir: string,
  imap: ReturnType<typeof imapkit>,
  smtp: SMTPServer,
  svc: ReturnType<typeof service>,
  a: string;
let servers: { imap: object; smtp?: object };
let sent: { to: string[]; raw: string }[], refuse: Error | undefined, dropAfterData: boolean, refuseOnly: string | undefined;

async function boot(plugins: string[]) {
  dir = mkdtempSync(join(tmpdir(), 'uh-imap-'));
  sent = [];
  refuse = refuseOnly = undefined;
  dropAfterData = false;
  imap = imapkit({
    plugins,
    users: { [me]: { password } },
    storage: {
      INBOX: {
        messages: [
          { raw: mail('root', 'Race schedule'), internaldate: '01-May-2026 10:00:00 +0000' },
          {
            raw: mail('reply', 'Re: Race schedule', {
              extra: 'In-Reply-To: <root@example.org>\r\nReferences: <root@example.org>\r\n',
            }),
            internaldate: '01-May-2026 11:00:00 +0000',
          },
          {
            raw: mail('news', 'Weekly digest', { extra: 'List-Id: <news.example.org>\r\n' }),
            flags: ['\\Seen'],
            internaldate: '01-May-2026 09:00:00 +0000',
          },
          { raw: multipart, internaldate: '01-May-2026 08:00:00 +0000' },
        ],
      },
      '': {
        separator: '/',
        folders: {
          Sent: { 'special-use': '\\Sent' },
          Drafts: { 'special-use': '\\Drafts' },
          Trash: { 'special-use': '\\Trash' },
          Junk: { 'special-use': '\\Junk' },
          Archive: { 'special-use': '\\Archive' },
          Clients: {},
        },
      },
    },
  } as Parameters<typeof imapkit>[0]);
  const port = await imap.start(0, '127.0.0.1');
  smtp = new SMTPServer({
    allowInsecureAuth: true,
    disabledCommands: ['STARTTLS'],
    onAuth: (auth, _session, done) =>
      auth.username === me && auth.password === password
        ? done(null, { user: me })
        : done(new Error('Invalid login')),
    onRcptTo: (address, _session, done) =>
      done(!refuseOnly || address.address === refuseOnly ? refuse : undefined),
    onData(stream, session, done) {
      const chunks: Buffer[] = [];
      stream.on('data', (chunk: Buffer) => chunks.push(chunk));
      stream.on('end', () => {
        sent.push({
          to: session.envelope.rcptTo.map((r) => r.address),
          raw: Buffer.concat(chunks).toString(),
        });
        if (dropAfterData)
          for (const c of (smtp as unknown as { connections: Set<{ _socket: { destroy(): void } }> }).connections)
            c._socket.destroy();
        else done();
      });
    },
  });
  smtp.on('error', () => {});
  await new Promise<void>((r) => smtp.listen(0, '127.0.0.1', r));
  servers = {
    imap: { host: '127.0.0.1', port, security: 'none' },
    smtp: {
      host: '127.0.0.1',
      port: (smtp.server.address() as AddressInfo).port,
      security: 'none',
    },
  };
  svc = service(dir, 7777);
}
const login = (secret = password, patch: object = {}) =>
  svc.app.inject({
    method: 'POST',
    url: '/api/accounts/imap',
    payload: { email: me, password: secret, name: 'Me', ...servers, ...patch },
  });
async function sync() {
  while (await svc.engine.syncPage(a));
}
async function connect() {
  const res = await login();
  expect(res.statusCode).toBe(200);
  a = res.json<Account>().id;
  await sync();
  await sync();
}
const threads = (list: ListId) => svc.store.page(a, list).threads;
const subjects = (list: ListId) => threads(list).map((t) => t.subject);
const find = (subject: string) => {
  const t = threads('all').concat(threads('trash'), threads('spam')).find((x) => x.subject === subject);
  if (!t) throw Error('No thread ' + subject);
  return t;
};
async function run(m: Modifier) {
  const { id } = svc.engine.enqueue(m);
  while (await svc.engine.replayOne(a));
  return svc.engine.getJob(id);
}
const at = (path: string) =>
  imap.control
    .listMessages(path, { raw: true })
    .map((m) => /^Message-ID: <(.*)@/im.exec(String(m.raw))?.[1]);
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
afterEach(async () => {
  await svc.app.close();
  await new Promise<void>((r) => smtp.close(() => r()));
  await imap.stop();
  vi.unstubAllEnvs();
  rmSync(dir, { recursive: true, force: true });
});

// Servers differ in the extensions they offer, so the same behaviour has to hold without any.
describe.each([
  [
    'a modern server',
    ['ENABLE', 'CONDSTORE', 'MOVE', 'UIDPLUS', 'SPECIAL-USE', 'LIST-EXTENDED', 'LIST-STATUS', 'NAMESPACE', 'ID', 'SASL-IR'],
  ],
  ['bare IMAP4rev1', []],
])('IMAP against %s', (_name, plugins) => {
  beforeEach(() => boot(plugins));

  it('rejects a wrong password without storing anything', async () => {
    const res = await login('nope');
    expect(res.statusCode).toBe(401);
    expect(res.json().error).toContain('did not accept this username and password');
    expect((await svc.app.inject('/api/accounts')).json()).toEqual([]);
    expect(existsSync(join(dir, 'tokens'))).toBe(false);
  });

  it('backfills, threads and classifies mail, and opens bodies and attachments', async () => {
    await connect();
    const [account] = (await svc.app.inject('/api/accounts')).json<Account[]>();
    expect(account).toMatchObject({ provider: 'imap', email: me, displayName: 'Me' });
    const secret = join(dir, 'tokens', a + '.json');
    expect(statSync(secret).mode & 0o777).toBe(0o600);
    expect(JSON.parse(readFileSync(secret, 'utf8')).password).toBe(password);

    expect(subjects('inbox')).toEqual(['Race schedule', 'Weekly digest', 'Résumé']);
    expect(subjects('other')).toEqual(['Weekly digest']);
    expect(find('Race schedule')).toMatchObject({ messageCount: 2, unreadCount: 2, snippet: 'Hello there' });
    expect(find('Weekly digest').unreadCount).toBe(0);
    expect(find('Résumé')).toMatchObject({ snippet: 'café notes', hasAttachments: true });

    const open = (await svc.app.inject(`/api/${a}/threads/${find('Résumé').id}`)).json<Thread>();
    const [m] = open.messages!;
    expect(m!.bodyHtml).toContain('<p>café <b>notes</b></p>');
    expect(m!.attachments).toMatchObject([{ filename: 'data.csv', mimeType: 'text/csv', isInline: false }]);
    expect((await svc.app.inject(m!.attachments[0]!.url!)).body).toBe('a,b\r\n1,2\r\n');

    const labels = (await svc.app.inject(`/api/${a}/labels`)).json<Label[]>();
    expect(labels.filter((l) => l.type === 'user')).toMatchObject([{ name: 'Clients', kind: 'folder' }]);
  });

  it('picks up new, changed, moved and deleted mail from other clients', async () => {
    await connect();
    imap.control.addMessage('INBOX', {
      raw: mail('late', 'Re: Race schedule', { extra: 'References: <root@example.org> <reply@example.org>\r\n' }),
    });
    const [root, , news] = imap.control.listMessages('INBOX');
    imap.control.setFlags('INBOX', [root!.uid], ['\\Seen', '\\Flagged'], 'add');
    imap.control.moveMessages('INBOX', [news!.uid], 'Clients');
    await sync();
    expect(find('Race schedule')).toMatchObject({ messageCount: 3, unreadCount: 2, isStarred: true });
    expect(subjects('inbox')).not.toContain('Weekly digest');
    expect(subjects('label:folder:Clients')).toEqual(['Weekly digest']);
    imap.control.expungeMessages('Clients', imap.control.listMessages('Clients').map((m) => m.uid));
    await sync();
    expect(subjects('all')).not.toContain('Weekly digest');
  });

  it('re-indexes a folder whose UIDs were reassigned', async () => {
    await connect();
    const before = threads('inbox').map((t) => t.id);
    imap.control.resetUidValidity('INBOX', { uids: 'shuffle', seed: 1 });
    // The server hangs up on sessions holding the old view; the next poll reconnects.
    await sync().catch(() => {});
    await sync();
    expect(threads('inbox').map((t) => t.id)).toEqual(before);
    expect(find('Résumé').snippet).toBe('café notes');
  });

  it('writes read state, stars, importance, archive, undo, folders, spam, trash and delete', async () => {
    await connect();
    const id = find('Race schedule').id,
      common = { accountId: a, threadIds: [id] };
    const flags = () => imap.control.listMessages('INBOX').slice(0, 2).map((m) => m.flags);
    await run({ type: 'markRead', ...common, read: true });
    await run({ type: 'star', ...common, starred: true });
    for (const f of flags()) expect(f).toEqual(expect.arrayContaining(['\\Seen', '\\Flagged']));
    await run({ type: 'modifyLabels', ...common, add: [], remove: ['IMPORTANT'] });
    await sync();
    expect(subjects('other')).toContain('Race schedule');

    await run({ type: 'modifyLabels', ...common, add: [], remove: ['INBOX'] });
    expect(at('Archive')).toEqual(['root', 'reply']);
    expect(at('INBOX')).toEqual(['news', 'files']);
    // Undo straight away, before any poll: the index must already know the new location.
    await run({ type: 'modifyLabels', ...common, add: ['INBOX'], remove: [] });
    expect(at('Archive')).toEqual([]);
    expect(at('INBOX')).toEqual(expect.arrayContaining(['root', 'reply']));

    await run({ type: 'modifyLabels', ...common, add: ['folder:Clients'], remove: ['INBOX'] });
    expect(at('Clients')).toEqual(['root', 'reply']);
    await run({ type: 'modifyLabels', ...common, add: ['SPAM'], remove: ['INBOX'] });
    expect(at('Junk')).toEqual(['root', 'reply']);
    await run({ type: 'trash', ...common });
    expect(at('Trash')).toEqual(['root', 'reply']);
    await sync();
    expect(subjects('trash')).toEqual(['Race schedule']);
    // The same conversation throughout, despite a new UID for every move.
    expect(find('Race schedule').id).toBe(id);
    await run({ type: 'deleteForever', ...common });
    expect(at('Trash')).toEqual([]);
    expect(at('INBOX')).toEqual(['news', 'files']);
  });

  it('files a copy when a folder is added without leaving the inbox', async () => {
    await connect();
    const t = find('Weekly digest');
    await run({ type: 'modifyLabels', accountId: a, threadIds: [t.id], add: ['folder:Clients'], remove: [] });
    expect(at('Clients')).toEqual(['news']);
    expect(at('INBOX')).toContain('news');
    await sync();
    expect(find('Weekly digest')).toMatchObject({ messageCount: 1 });
    expect(subjects('label:folder:Clients')).toEqual(['Weekly digest']);
  });

  it('creates and renames folders', async () => {
    await connect();
    const job = await run({ type: 'createLabel', accountId: a, name: 'Work/Invoices' });
    expect(job.createdLabelId).toBe('folder:Work/Invoices');
    const t = find('Weekly digest');
    await run({ type: 'modifyLabels', accountId: a, threadIds: [t.id], add: [job.createdLabelId!], remove: ['INBOX'] });
    await svc.engine.providerTask(a, (p) => p.renameLabel!(job.createdLabelId!, 'Work/Bills'));
    await sync();
    expect(at('Work/Bills')).toEqual(['news']);
    expect(subjects('label:folder:Work/Bills')).toEqual(['Weekly digest']);
  });

  it('replaces a saved draft, sends without exposing Bcc and files the Sent copy', async () => {
    await connect();
    const parent = find('Race schedule');
    const reply = draft({
      kind: 'reply',
      threadId: parent.id,
      subject: 'Re: Race schedule',
      inReplyToMessageId: svc.store.messages(a, parent.id).at(-1)!.id,
    });
    await run({ type: 'saveDraft', accountId: a, draft: reply });
    await run({ type: 'saveDraft', accountId: a, draft: { ...reply, bodyHtml: '<b>Second</b>' } });
    expect(imap.control.listMessages('Drafts')).toHaveLength(1);
    await sync();
    expect(find('Race schedule')).toMatchObject({ messageCount: 3, hasDrafts: true });

    expect(await run({ type: 'sendDraft', accountId: a, draftId: reply.id })).toMatchObject({ status: 'done' });
    expect(imap.control.listMessages('Drafts')).toHaveLength(0);
    expect(sent).toHaveLength(1);
    expect(sent[0]!.to).toEqual(['ada@example.org', 'private@example.org']);
    expect(sent[0]!.raw).not.toMatch(/bcc|private@/i);
    const parsed = await simpleParser(sent[0]!.raw);
    expect(parsed.inReplyTo).toBe('<reply@example.org>');
    expect(parsed.text).toContain('Second');
    const [copy] = imap.control.listMessages('Sent', { raw: true });
    expect(String(copy!.raw)).toMatch(/^Bcc: private@example.org/im);
    await sync();
    expect(find('Race schedule')).toMatchObject({ messageCount: 3, hasDrafts: false });
    // Trashing and restoring must not drop my own reply into the inbox.
    await run({ type: 'trash', accountId: a, threadIds: [parent.id] });
    await run({ type: 'untrash', accountId: a, threadIds: [parent.id] });
    expect(imap.control.listMessages('Sent')).toHaveLength(1);
    expect(at('Trash')).toEqual([]);
  });

  it('never sends twice when the connection drops after the message was handed over', async () => {
    await connect();
    await run({ type: 'saveDraft', accountId: a, draft: draft() });
    dropAfterData = true;
    const job = await run({ type: 'sendDraft', accountId: a, draftId: 'compose' });
    expect(job).toMatchObject({ status: 'failed' });
    expect(job.lastError).toMatch(/could not be confirmed/);
    expect(sent).toHaveLength(1);
    expect(imap.control.listMessages('Drafts')).toHaveLength(1);
  });

  it('keeps the draft and reports a rejected recipient', async () => {
    await connect();
    await run({ type: 'saveDraft', accountId: a, draft: draft() });
    refuse = Object.assign(new Error('No such user'), { responseCode: 550 });
    expect(await run({ type: 'sendDraft', accountId: a, draftId: 'compose' })).toMatchObject({
      status: 'failed',
      lastError: 'The mail server rejected this message',
    });
    expect(threads('drafts')).toHaveLength(1);
    expect(sent).toHaveLength(0);
  });

  it('says which recipient was refused when the others got the message', async () => {
    await connect();
    await run({ type: 'saveDraft', accountId: a, draft: draft() });
    refuse = Object.assign(new Error('No such user'), { responseCode: 550 });
    refuseOnly = 'private@example.org';
    expect(await run({ type: 'sendDraft', accountId: a, draftId: 'compose' })).toMatchObject({
      status: 'failed',
      lastError: 'Sent, but refused for private@example.org',
    });
    expect(sent.map((m) => m.to)).toEqual([['ada@example.org']]);
    expect(imap.control.listMessages('Sent')).toHaveLength(1);
  });

  it('retries when the outgoing server is down, then sends once', async () => {
    await connect();
    await run({ type: 'saveDraft', accountId: a, draft: draft() });
    const file = join(dir, 'tokens', a + '.json'),
      saved = readFileSync(file, 'utf8'),
      down = JSON.parse(saved);
    down.smtp.port = 1;
    writeFileSync(file, JSON.stringify(down));
    const { id } = svc.engine.enqueue({ type: 'sendDraft', accountId: a, draftId: 'compose' });
    await svc.engine.replayOne(a);
    expect(svc.engine.getJob(id).status).toBe('pending');
    writeFileSync(file, saved);
    const job = svc.store.job(id)!;
    svc.store.write({ ...job, next: 0 });
    await svc.engine.replayOne(a);
    expect(svc.engine.getJob(id).status).toBe('done');
    expect(sent).toHaveLength(1);
  });

  it('finds body text on the server and leaves header queries to the local index', async () => {
    await connect();
    imap.control.addMessage('INBOX', { raw: mail('deep', 'Notes', { body: 'x '.repeat(3000) + 'marmalade' }) });
    await sync();
    const search = async (q: string) =>
      (await svc.app.inject(`/api/${a}/search?remote=1&q=${encodeURIComponent(q)}`))
        .json<{ threads: Thread[] }>()
        .threads.map((t) => t.subject);
    expect(await search('marmalade')).toEqual(['Notes']);
    expect(await search('subject:digest')).toEqual(['Weekly digest']);
    expect(await search('marmalade -from:ada')).toEqual([]);
  });

  it('recovers after the server closes the connection', async () => {
    await connect();
    imap.control.disconnect({ user: me }, { reset: true });
    imap.control.addMessage('INBOX', { raw: mail('after', 'Back again') });
    await sync().catch(() => {});
    await sync();
    expect(subjects('inbox')).toContain('Back again');
  });

  it('refuses the Google calendar proxy', async () => {
    await connect();
    expect((await svc.app.inject(`/api/${a}/calendars`)).statusCode).toBe(404);
  });
});

it('decodes previews cut in the middle of an encoded character', async () => {
  await boot([]);
  const euro = Buffer.from('price €').toString('base64');
  expect(preview(Buffer.from(euro.slice(0, -3)), { type: 'text/plain', encoding: 'base64' })).toBe('price');
  expect(preview(Buffer.from('caf=C3=A'), { type: 'text/plain', encoding: 'quoted-printable' })).toBe('caf');
  expect(
    preview(Buffer.from('<style>p{color:red}</style><p>Hi&nbsp;&amp; bye</p><a href="x'), { type: 'text/html' }),
  ).toBe('Hi & bye');
});
it('refuses plaintext connections to anything but loopback', async () => {
  await boot([]);
  for (const kind of ['imap', 'smtp'])
    expect(
      (await login(password, { [kind]: { host: 'mail.example.org', port: 143, security: 'none' } })).statusCode,
    ).toBe(400);
});
it('does not fall back to plaintext when a server lacks STARTTLS', async () => {
  await boot([]);
  for (const kind of ['imap', 'smtp'] as const)
    expect(
      (await login(password, { [kind]: { ...servers[kind], security: 'starttls' } })).statusCode,
    ).toBe(503);
  expect((await svc.app.inject('/api/accounts')).json()).toEqual([]);
});
it('connects without an outgoing server and explains why sending fails', async () => {
  await boot([]);
  const res = await login(password, { smtp: undefined });
  expect(res.statusCode).toBe(200);
  a = res.json<Account>().id;
  await sync();
  await run({ type: 'saveDraft', accountId: a, draft: draft() });
  expect(await run({ type: 'sendDraft', accountId: a, draftId: 'compose' })).toMatchObject({
    status: 'failed',
    lastError: expect.stringContaining('only receives mail'),
  });
  expect(sent).toEqual([]);
});
it('signs in to a relay with its own credentials', async () => {
  await boot([]);
  smtp.onAuth = (auth, _session, done) =>
    auth.username === 'relay' && auth.password === 'key'
      ? done(null, { user: 'relay' })
      : done(new Error('Invalid login'));
  expect((await login()).json().error).toContain('outgoing (SMTP)');
  const relay = { ...servers.smtp, username: 'relay', password: 'key' };
  expect((await login(password, { smtp: relay })).statusCode).toBe(200);
});
it('finds published servers and keeps older saved accounts working', async () => {
  await boot([]);
  vi.mocked(resolveSrv).mockImplementation(async (name) => {
    if (name === '_imaps._tcp.example.org')
      return [
        { name: 'backup.example.org', port: 993, priority: 10, weight: 1 },
        { name: 'imap.example.org', port: 993, priority: 0, weight: 1 },
      ];
    if (name === '_submissions._tcp.example.org')
      return [{ name: '', port: 0, priority: 0, weight: 0 }];
    if (name === '_submission._tcp.example.org')
      return [{ name: 'smtp.example.org', port: 587, priority: 0, weight: 1 }];
    throw new Error('ENOTFOUND');
  });
  const servers = async (email: string) =>
    (await svc.app.inject('/api/accounts/imap/servers?email=' + email)).json();
  expect(await servers(me)).toEqual({
    imap: { host: 'imap.example.org', port: 993, security: 'tls' },
    smtp: { host: 'smtp.example.org', port: 587, security: 'starttls' },
  });
  expect(await servers('me@nothing.example')).toEqual({});
  expect(upgradeCredentials({ username: me, password }).imap.host).toBe('imap.migadu.com');
});
