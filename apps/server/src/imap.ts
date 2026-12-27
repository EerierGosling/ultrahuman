import { createHash } from 'node:crypto';
import { resolveSrv } from 'node:dns/promises';
import { createWriteStream } from 'node:fs';
import { pipeline } from 'node:stream/promises';
import type Database from 'better-sqlite3';
import {
  ImapFlow,
  type FetchMessageObject,
  type ListResponse,
  type MailboxObject,
  type MessageAddressObject,
  type MessageStructureObject,
} from 'imapflow';
import SMTPConnection from 'nodemailer/lib/smtp-connection/index.js';
import { messageId, mime } from './mime.js';
import { flags, labelChange, maxStoredBodyBytes, searchTerms } from './model.js';
import { unsubscribe } from './unsubscribe.js';
import {
  Fault,
  type Account,
  type Attachment,
  type Draft,
  type EmailAddress,
  type HistoryPage,
  type Label,
  type MailPage,
  type MailProvider,
  type Message,
  type Modifier,
  type ReplayContext,
  type ReplayResult,
} from './types.js';

export interface MailServer {
  host: string;
  port: number;
  /** Plaintext is accepted for loopback servers only; see validation.ts. */
  security: 'tls' | 'starttls' | 'none';
}
export interface MailCredentials {
  username: string;
  password: string;
  imap: MailServer;
  /** Absent for an account that only receives. A relay may have its own sign-in. */
  smtp?: MailServer & { username?: string; password?: string };
}
/** Accounts saved before servers were configurable were all hosted at Migadu. */
export function upgradeCredentials(
  saved: Omit<MailCredentials, 'imap'> & { imap?: MailServer },
): MailCredentials {
  if (saved.imap) return { ...saved, imap: saved.imap };
  return {
    ...saved,
    imap: { host: 'imap.migadu.com', port: 993, security: 'tls' },
    smtp: { host: 'smtp.migadu.com', port: 465, security: 'tls' },
  };
}
/** Servers a domain publishes in DNS (RFC 6186, RFC 8314). The caller shows them for confirmation. */
export async function discoverServers(email: string) {
  const domain = email.slice(email.lastIndexOf('@') + 1);
  const find = async (tls: string, starttls: string) => {
    for (const [service, security] of [
      [tls, 'tls'],
      [starttls, 'starttls'],
    ] as const) {
      const records = await resolveSrv(`${service}._tcp.${domain}`).catch(
        () => [],
      );
      // A target of "." (reported as an empty name) says the service is not offered.
      const [best] = records
        .filter((r) => r.name && r.name !== '.')
        .sort((l, r) => l.priority - r.priority || r.weight - l.weight);
      if (best) return { host: best.name, port: best.port, security };
    }
    return undefined;
  };
  const [imap, smtp] = await Promise.all([
    find('_imaps', '_imap'),
    find('_submissions', '_submission'),
  ]);
  return { imap, smtp };
}
const headerNames = [
  'references',
  'list-id',
  'list-unsubscribe',
  'list-unsubscribe-post',
];
const system: Record<string, string | undefined> = {
  '\\Inbox': 'INBOX',
  '\\Sent': 'SENT',
  '\\Drafts': 'DRAFT',
  '\\Trash': 'TRASH',
  '\\Junk': 'SPAM',
  '\\Archive': undefined,
};
const fallbackName = {
  '\\Sent': 'Sent',
  '\\Drafts': 'Drafts',
  '\\Trash': 'Trash',
  '\\Junk': 'Junk',
  '\\Archive': 'Archive',
};
type Role = keyof typeof fallbackName;
interface Folder {
  path: string;
  name: string;
  /** Archive has no label: a message there is simply Done. */
  label?: string;
  role?: string;
  status?: ListResponse['status'];
}
/** Everything about a message that cannot change while it sits on the server. */
interface Stored {
  internal: number;
  date?: number;
  size?: number;
  from: EmailAddress[];
  to: EmailAddress[];
  cc: EmailAddress[];
  bcc: EmailAddress[];
  replyTo: EmailAddress[];
  subject: string;
  snippet: string;
  rfcId?: string;
  inReplyTo?: string;
  references?: string[];
  listId?: string;
  listUnsubscribe?: string;
  listUnsubscribePost?: string;
  structure?: MessageStructureObject;
}
interface Row {
  path: string;
  uid: number;
  id: string;
  thread: string;
  flags: string;
  json: string;
}
interface FolderState {
  validity: string;
  modseq: string;
  next: number;
  complete: number;
}
type Op = {
  path: string;
  uid: number;
  kind: 'flag' | 'unflag' | 'copy' | 'move' | 'delete';
  value: string;
};

const hash = (...parts: unknown[]) =>
  createHash('sha256').update(JSON.stringify(parts)).digest('hex').slice(0, 32);
/** Message-ID keeps an id stable when IMAP hands out a new UID on every move. */
const identity = (rfcId: string) => hash('message', rfcId.trim());

function connect(credentials: MailCredentials) {
  return new ImapFlow({
    host: credentials.imap.host,
    port: credentials.imap.port,
    secure: credentials.imap.security === 'tls',
    // True refuses to continue in plaintext when the server does not offer STARTTLS.
    ...(credentials.imap.security === 'tls'
      ? {}
      : { doSTARTTLS: credentials.imap.security === 'starttls' }),
    auth: { user: credentials.username, pass: credentials.password },
    logger: false,
    disableAutoIdle: true,
    connectionTimeout: 15000,
    greetingTimeout: 15000,
  });
}
/** Connect and log in. Any failure up to here is certain to have sent nothing. */
async function openSmtp(credentials: MailCredentials) {
  const server = credentials.smtp;
  if (!server)
    throw new Fault(
      422,
      'This account only receives mail. Add an outgoing (SMTP) server to send.',
    );
  const smtp = new SMTPConnection({
    host: server.host,
    port: server.port,
    secure: server.security === 'tls',
    requireTLS: server.security === 'starttls',
    ignoreTLS: server.security === 'none',
    connectionTimeout: 15000,
    greetingTimeout: 15000,
  });
  try {
    await new Promise<void>((resolve, reject) => {
      smtp.once('error', reject);
      smtp.once('end', () => reject(new Error('Connection closed')));
      smtp.connect((error) => {
        if (error) return reject(error);
        smtp.login(
          {
            user: server.username || credentials.username,
            pass: server.password || credentials.password,
          },
          (failure) => (failure ? reject(failure) : resolve()),
        );
      });
    });
  } catch (error) {
    smtp.on('error', () => {});
    smtp.close();
    const fault = loginFault(error, 'outgoing (SMTP)');
    // Lets the sign-in form offer to continue without sending.
    if (fault.statusCode === 503) fault.details = { code: 'smtp_unreachable' };
    throw fault;
  }
  // Later socket errors reach the caller through send(); an unhandled event would end the process.
  smtp.on('error', () => {});
  return smtp;
}
function loginFault(error: unknown, server: string) {
  const failure = error as { authenticationFailed?: boolean; code?: string };
  return failure.authenticationFailed || failure.code === 'EAUTH'
    ? new Fault(401, `The ${server} server did not accept this username and password`)
    : new Fault(503, `Could not connect to the ${server} server. Check its address, port and security.`);
}
export async function verifyMailbox(credentials: MailCredentials) {
  const imap = connect(credentials);
  // Without a listener, a late socket error would take the whole service down.
  imap.on('error', () => {});
  try {
    const results = await Promise.allSettled([
      imap.connect(),
      credentials.smtp &&
        openSmtp(credentials).then((smtp) => smtp.quit()),
    ]);
    const failures = results
      .filter((r) => r.status === 'rejected')
      .map((r) =>
        r.reason instanceof Fault
          ? r.reason
          : loginFault(r.reason, 'incoming (IMAP)'),
      );
    // A definite rejection says more than a timeout on the other server.
    const failure =
      failures.find((f) => f.statusCode === 401) ?? failures[0];
    if (failure) throw failure;
  } finally {
    imap.close();
  }
}

const people = (list: MessageAddressObject[] = []): EmailAddress[] =>
  list
    .filter((a) => a.address)
    .map((a) => ({ email: a.address!, name: a.name || undefined }));
function* leaves(node?: MessageStructureObject): Generator<MessageStructureObject> {
  if (!node) return;
  if (node.childNodes?.length && node.type !== 'message/rfc822')
    for (const child of node.childNodes) yield* leaves(child);
  else yield node;
}
const filename = (n: MessageStructureObject) =>
  n.dispositionParameters?.filename ?? n.parameters?.name;
const isBody = (n: MessageStructureObject) =>
  ['text/plain', 'text/html'].includes(n.type) &&
  n.disposition !== 'attachment' &&
  !filename(n);
/** A message that is not multipart reports no part number, but its body is still section 1. */
const section = (n: MessageStructureObject) => n.part ?? '1';

function headers(raw?: Buffer) {
  const result = new Map<string, string>();
  const text = (raw ?? '').toString().replace(/\r?\n[ \t]+/g, ' ');
  for (const line of text.split(/\r?\n/)) {
    const colon = line.indexOf(':');
    if (colon > 0)
      result.set(line.slice(0, colon).toLowerCase(), line.slice(colon + 1).trim());
  }
  return result;
}
/** Decode the first bytes of a body part. The cut can land anywhere, so tolerate a ragged end. */
export function preview(raw: Buffer, node: MessageStructureObject) {
  let bytes = raw;
  const encoding = node.encoding?.toLowerCase();
  if (encoding === 'base64') {
    const text = raw.toString('latin1').replace(/[^A-Za-z0-9+/]/g, '');
    bytes = Buffer.from(text.slice(0, text.length - (text.length % 4)), 'base64');
  } else if (encoding === 'quoted-printable')
    bytes = Buffer.from(
      raw
        .toString('latin1')
        .replace(/=\r?\n/g, '')
        .replace(/=[0-9A-F]?$/i, '')
        .replace(/=([0-9A-F]{2})/gi, (_, hex: string) =>
          String.fromCharCode(parseInt(hex, 16)),
        ),
      'latin1',
    );
  let text: string;
  try {
    text = new TextDecoder(node.parameters?.charset || 'utf-8').decode(bytes, {
      stream: true,
    });
  } catch {
    text = bytes.toString();
  }
  if (node.type === 'text/html')
    text = text
      .replace(/<!--[\s\S]*?(-->|$)/g, ' ')
      .replace(/<(style|script|head|title)\b[\s\S]*?(<\/\1>|$)/gi, ' ')
      .replace(/<[^>]*(>|$)/g, ' ')
      .replace(/&(nbsp|zwnj|#8203|#847);/g, ' ')
      .replaceAll('&lt;', '<')
      .replaceAll('&gt;', '>')
      .replaceAll('&quot;', '"')
      .replaceAll('&#39;', "'")
      .replaceAll('&amp;', '&');
  return text.replace(/\s+/g, ' ').trim().slice(0, 200);
}

/**
 * IMAP has no conversations, stable ids or account-wide change feed. This keeps a small index
 * of (folder, uid) rows beside the mail store and derives all three from it. Every change bumps
 * a per-thread sequence, and that sequence is the history cursor the engine commits.
 */
export class Imap implements MailProvider {
  private live?: Promise<ImapFlow>;
  private cached?: Folder[];
  constructor(
    readonly account: Account,
    readonly credentials: () => Promise<MailCredentials>,
    readonly db: Database.Database,
  ) {
    db.exec(`
      CREATE TABLE IF NOT EXISTS imap_folders(account TEXT,path TEXT,validity TEXT,modseq TEXT,next INTEGER,complete INTEGER,PRIMARY KEY(account,path));
      CREATE TABLE IF NOT EXISTS imap_index(account TEXT,path TEXT,uid INTEGER,id TEXT,thread TEXT,flags TEXT,json TEXT,PRIMARY KEY(account,path,uid));
      CREATE INDEX IF NOT EXISTS imap_by_thread ON imap_index(account,thread);
      CREATE INDEX IF NOT EXISTS imap_by_id ON imap_index(account,id);
      CREATE TABLE IF NOT EXISTS imap_changes(account TEXT,thread TEXT,seq INTEGER,PRIMARY KEY(account,thread));
      CREATE INDEX IF NOT EXISTS imap_by_seq ON imap_changes(account,seq);
      CREATE TABLE IF NOT EXISTS imap_sent(account TEXT,key TEXT,state TEXT,PRIMARY KEY(account,key));
    `);
  }
  private get a() {
    return this.account.id;
  }

  private client() {
    if (this.live) return this.live;
    const opening = (async () => {
      const client = connect(await this.credentials());
      const drop = () => {
        if (this.live === opening) this.live = undefined;
      };
      client.on('close', drop);
      client.on('error', drop);
      try {
        await client.connect();
      } catch (error) {
        drop();
        client.close();
        throw loginFault(error, 'incoming (IMAP)');
      }
      return client;
    })();
    this.live = opening;
    opening.catch(() => {
      if (this.live === opening) this.live = undefined;
    });
    return opening;
  }
  async close() {
    const live = this.live;
    this.live = undefined;
    (await live?.catch(() => undefined))?.close();
  }
  private async locked<T>(path: string, fn: (c: ImapFlow) => Promise<T>) {
    const client = await this.client();
    const lock = await client.getMailboxLock(path);
    try {
      return await fn(client);
    } finally {
      lock.release();
    }
  }
  /** imapflow reports a refused command as false; only a dropped connection is worth a retry. */
  private confirm(client: ImapFlow, result: unknown) {
    if (!result)
      throw client.usable
        ? new Fault(422, 'The mail server refused this change')
        : new Fault(503, 'Mail server connection lost');
  }

  private async folders(refresh = false): Promise<Folder[]> {
    if (this.cached && !refresh) return this.cached;
    const client = await this.client();
    const list = await client.list({
      statusQuery: {
        messages: true,
        uidNext: true,
        uidValidity: true,
        highestModseq: true,
      },
    });
    const folders = list
      .filter(
        (f) =>
          !f.flags.has('\\Noselect') &&
          !f.flags.has('\\NonExistent') &&
          // Views over other folders would index every message twice.
          !['\\All', '\\Flagged', '\\Important'].includes(f.specialUse ?? ''),
      )
      .map((f): Folder => {
        const known = !!f.specialUse && f.specialUse in system;
        return {
          path: f.path,
          name: f.path
            .split(f.delimiter || '/')
            .filter((part, i) => i > 0 || part.toUpperCase() !== 'INBOX' || f.specialUse === '\\Inbox')
            .join('/'),
          label: known ? system[f.specialUse!] : 'folder:' + f.path,
          role: known ? f.specialUse : undefined,
          status: f.status,
        };
      });
    const rank = (f: Folder) =>
      ({
        '\\Inbox': 0,
        '\\Sent': 1,
        '\\Drafts': 2,
        '\\Archive': 3,
        '\\Junk': 8,
        '\\Trash': 9,
      })[f.role ?? ''] ?? 5;
    folders.sort((l, r) => rank(l) - rank(r));
    this.cached = folders;
    return folders;
  }
  private async special(role: Role) {
    const find = (list: Folder[]) => list.find((f) => f.role === role);
    const hit = find(await this.folders()) ?? find(await this.folders(true));
    if (hit) return hit.path;
    const { path } = await (await this.client()).mailboxCreate(fallbackName[role]);
    // The name alone may not be recognised as special-use, so remember what it is for.
    const folder: Folder = {
      path,
      name: fallbackName[role],
      role,
      label: system[role],
    };
    this.cached = [
      ...(await this.folders(true)).filter((f) => f.path !== path),
      folder,
    ];
    return path;
  }
  async labels(): Promise<Label[]> {
    const accountId = this.a;
    const folders = (await this.folders(true)).filter((f) => !f.role);
    const byName = new Map(folders.map((f) => [f.name, f.label!]));
    return [
      ...['INBOX', 'SENT', 'DRAFT', 'TRASH', 'SPAM', 'STARRED', 'IMPORTANT', 'UNREAD'].map(
        (id): Label => ({ id, accountId, name: id, type: 'system' }),
      ),
      ...folders.map(
        (f): Label => ({
          id: f.label!,
          accountId,
          name: f.name,
          type: 'user',
          kind: 'folder',
          parentId:
            byName.get(f.name.slice(0, Math.max(0, f.name.lastIndexOf('/')))) ??
            null,
        }),
      ),
    ];
  }
  private async label(path: string) {
    const label = (await this.labels()).find((l) => l.id === 'folder:' + path);
    if (!label) throw new Fault(503, 'Provider did not confirm label');
    return label;
  }
  private async createLabel(name: string) {
    const existing = (await this.labels()).find(
      (l) => l.type === 'user' && l.name.toLowerCase() === name.toLowerCase(),
    );
    if (existing) return existing;
    const parts = name.split('/').filter(Boolean);
    if (!parts.length) throw new Fault(400, 'Invalid folder name');
    const { path } = await (await this.client()).mailboxCreate(parts);
    return this.label(path);
  }
  async renameLabel(id: string, name: string) {
    const from = id.replace(/^folder:/, '');
    if (!(await this.folders(true)).some((f) => f.path === from && !f.role))
      throw new Fault(404, 'Folder not found');
    const { newPath } = await (
      await this.client()
    ).mailboxRename(from, name.split('/').filter(Boolean));
    this.db.transaction(() => {
      // Labels are derived from the path, so every thread in the folder has to be projected again.
      this.bump(this.threadsIn(from));
      for (const table of ['imap_index', 'imap_folders'])
        this.db
          .prepare(`UPDATE OR REPLACE ${table} SET path=? WHERE account=? AND path=?`)
          .run(newPath, this.a, from);
    })();
    return this.label(newPath);
  }

  private bump(threads: Iterable<string>) {
    const next = this.db.prepare(
      'INSERT OR REPLACE INTO imap_changes VALUES(?,?,(SELECT coalesce(max(seq),0)+1 FROM imap_changes WHERE account=?))',
    );
    for (const thread of new Set(threads)) next.run(this.a, thread, this.a);
  }
  private threadsIn(path: string) {
    return this.db
      .prepare('SELECT DISTINCT thread FROM imap_index WHERE account=? AND path=?')
      .pluck()
      .all(this.a, path) as string[];
  }
  private rows(column: 'thread' | 'id', values: string[]) {
    return this.db
      .prepare(
        `SELECT path,uid,id,thread,flags,json FROM imap_index WHERE account=? AND ${column} IN (SELECT value FROM json_each(?)) ORDER BY path,uid`,
      )
      .all(this.a, JSON.stringify(values)) as Row[];
  }
  private changes(after: number, limit: number) {
    return this.db
      .prepare(
        'SELECT thread,seq FROM imap_changes WHERE account=? AND seq>? ORDER BY seq LIMIT ?',
      )
      .all(this.a, after, limit) as { thread: string; seq: number }[];
  }
  private state(path: string) {
    return this.db
      .prepare(
        'SELECT validity,modseq,next,complete FROM imap_folders WHERE account=? AND path=?',
      )
      .get(this.a, path) as FolderState | undefined;
  }
  private save(path: string, s: FolderState) {
    this.db
      .prepare('INSERT OR REPLACE INTO imap_folders VALUES(?,?,?,?,?,?)')
      .run(this.a, path, s.validity, s.modseq, s.next, s.complete);
  }
  private forget(path: string, uids?: number[]) {
    this.db.transaction(() => {
      if (!uids) {
        this.bump(this.threadsIn(path));
        for (const table of ['imap_index', 'imap_folders'])
          this.db
            .prepare(`DELETE FROM ${table} WHERE account=? AND path=?`)
            .run(this.a, path);
        return;
      }
      const drop = this.db.prepare(
        'DELETE FROM imap_index WHERE account=? AND path=? AND uid=? RETURNING thread',
      );
      this.bump(
        uids.flatMap((uid) => {
          const row = drop.get(this.a, path, uid) as { thread: string } | undefined;
          return row ? [row.thread] : [];
        }),
      );
    })();
  }

  /**
   * Bring one folder's index up to date. With a limit, a first-time backfill stops after that many
   * messages; returns whether more remain. Interrupted work resumes from what is already indexed.
   */
  private scan(path: string, limit = Infinity) {
    return this.locked(path, async (c) => {
      // Re-select: counters from an earlier selection go stale, and STATUS may not be used on it.
      const box: MailboxObject = await c.mailboxOpen(path);
      const now = {
        validity: String(box.uidValidity),
        // Read before listing so a change made meanwhile is seen again rather than missed.
        modseq: box.noModseq ? '' : String(box.highestModseq ?? ''),
        next: box.uidNext,
        exists: box.exists,
      };
      let state = this.state(path);
      if (!state || state.validity !== now.validity) {
        if (state) this.forget(path);
        state = { validity: now.validity, modseq: now.modseq, next: 1, complete: 0 };
        this.save(path, state);
      }
      const known = () =>
        new Map(
          (
            this.db
              .prepare('SELECT uid,flags FROM imap_index WHERE account=? AND path=?')
              .all(this.a, path) as { uid: number; flags: string }[]
          ).map((r) => [r.uid, r.flags]),
        );
      const uidsOnServer = async (range?: string) => {
        if (!box.exists) return [];
        const uids = await c.search(range ? { uid: range } : { all: true }, {
          uid: true,
        });
        if (!Array.isArray(uids)) throw new Fault(503, 'Mailbox listing failed');
        return uids;
      };
      const ingest = async (uids: number[]) => {
        // Newest first, in groups small enough to commit progress along the way.
        const order = [...uids].sort((l, r) => r - l);
        for (let i = 0; i < order.length; i += 200)
          await this.ingest(c, path, order.slice(i, i + 200));
      };
      const reconcile = async () => {
        const remote = await uidsOnServer(),
          local = known(),
          present = new Set(remote);
        const gone = [...local.keys()].filter((uid) => !present.has(uid));
        if (gone.length) this.forget(path, gone);
        return remote.filter((uid) => !local.has(uid)).sort((l, r) => r - l);
      };
      if (!state.complete) {
        const missing = await reconcile();
        await ingest(missing.slice(0, limit));
        if (missing.length > limit) return true;
        this.save(path, { ...state, next: now.next, complete: 1 });
        return false;
      }
      if (now.next > state.next) {
        const local = known();
        await ingest(
          (await uidsOnServer(`${state.next}:*`)).filter(
            // "n:*" always matches the last message, even when it is older than n.
            (uid) => uid >= state.next && !local.has(uid),
          ),
        );
      }
      if (box.exists && (!now.modseq || !state.modseq || now.modseq !== state.modseq)) {
        const local = known(),
          updates: [number, string][] = [];
        for await (const m of c.fetch(
          '1:*',
          { uid: true, flags: true },
          {
            uid: true,
            ...(now.modseq && state.modseq
              ? { changedSince: BigInt(state.modseq) }
              : {}),
          },
        )) {
          const value = this.flagText(m);
          if (local.has(m.uid) && local.get(m.uid) !== value)
            updates.push([m.uid, value]);
        }
        const set = this.db.prepare(
          'UPDATE imap_index SET flags=? WHERE account=? AND path=? AND uid=? RETURNING thread',
        );
        this.db.transaction(() =>
          this.bump(
            updates.map(
              ([uid, value]) =>
                (set.get(value, this.a, path, uid) as { thread: string }).thread,
            ),
          ),
        )();
      }
      const count = this.db
        .prepare('SELECT count(*) FROM imap_index WHERE account=? AND path=?')
        .pluck()
        .get(this.a, path);
      if (count !== now.exists) await ingest(await reconcile());
      this.save(path, {
        validity: now.validity,
        modseq: now.modseq,
        next: now.next,
        complete: 1,
      });
      return false;
    });
  }
  private flagText(m: FetchMessageObject) {
    return [...(m.flags ?? [])].filter((f) => f !== '\\Recent').sort().join(' ');
  }
  private async ingest(c: ImapFlow, path: string, uids: number[]) {
    if (!uids.length) return;
    const messages = await c.fetchAll(
      uids,
      {
        uid: true,
        flags: true,
        envelope: true,
        internalDate: true,
        size: true,
        bodyStructure: true,
        headers: headerNames,
      },
      { uid: true },
    );
    // Parts are numbered per message, so ask once per distinct number.
    const parts = new Map<string, Map<number, MessageStructureObject>>();
    for (const m of messages) {
      const bodies = [...leaves(m.bodyStructure)].filter(isBody);
      const node = bodies.find((n) => n.type === 'text/plain') ?? bodies[0];
      if (!node) continue;
      const key = section(node);
      if (!parts.has(key)) parts.set(key, new Map());
      parts.get(key)!.set(m.uid, node);
    }
    const snippets = new Map<number, string>();
    for (const [key, nodes] of parts)
      for (const m of await c.fetchAll(
        [...nodes.keys()],
        { uid: true, bodyParts: [{ key, start: 0, maxLength: 2048 }] },
        { uid: true },
      )) {
        const raw = m.bodyParts?.get(key),
          node = nodes.get(m.uid);
        if (raw && node) snippets.set(m.uid, preview(raw, node));
      }
    this.db.transaction(() => {
      const put = this.db.prepare(
        'INSERT OR REPLACE INTO imap_index VALUES(?,?,?,?,?,?,?)',
      );
      const touched: string[] = [];
      for (const m of messages) {
        const env = m.envelope ?? {},
          h = headers(m.headers);
        const time = (value?: Date | string) => {
          const at = value === undefined ? NaN : +new Date(value);
          return Number.isFinite(at) ? at : undefined;
        };
        const stored: Stored = {
          internal: time(m.internalDate) ?? time(env.date) ?? Date.now(),
          date: time(env.date),
          size: m.size,
          from: people(env.from),
          to: people(env.to),
          cc: people(env.cc),
          bcc: people(env.bcc),
          replyTo: people(env.replyTo),
          subject: env.subject ?? '',
          snippet: snippets.get(m.uid) ?? '',
          rfcId: env.messageId || undefined,
          inReplyTo: env.inReplyTo || undefined,
          references: h.get('references')?.match(/<[^>]+>/g) ?? undefined,
          listId: h.get('list-id'),
          listUnsubscribe: h.get('list-unsubscribe'),
          listUnsubscribePost: h.get('list-unsubscribe-post'),
          structure: m.bodyStructure,
        };
        const id = stored.rfcId
          ? identity(stored.rfcId)
          : hash('anonymous', stored.date, stored.from, stored.subject, m.size);
        const thread = this.threadFor(id, stored);
        put.run(this.a, path, m.uid, id, thread, this.flagText(m), JSON.stringify(stored));
        touched.push(thread);
      }
      this.bump(touched);
    })();
  }
  /** Join the conversation of any indexed relative, else name one after the oldest reference. */
  private threadFor(id: string, m: Stored) {
    const refs = [
      ...(m.references ?? []),
      ...(m.inReplyTo?.match(/<[^>]+>/g) ?? []),
    ].map(identity);
    const find = this.db
      .prepare('SELECT thread FROM imap_index WHERE account=? AND id=? LIMIT 1')
      .pluck();
    for (const ref of [id, ...refs]) {
      const thread = find.get(this.a, ref) as string | undefined;
      if (thread) return thread;
    }
    return hash('thread', refs[0] ?? id);
  }

  /** Copies of one message (a list post you also sent, a note to self) are shown as one. */
  private message(copies: Row[], folders: Map<string, Folder>): Message {
    const placed = copies.map((row) => ({
      row,
      label: folders.get(row.path)?.label,
      flags: new Set(row.flags.split(' ')),
    }));
    // A surviving copy outweighs one that was thrown away.
    const alive = placed.filter((p) => p.label !== 'TRASH' && p.label !== 'SPAM');
    const shown = alive.length ? alive : placed;
    const received = shown.filter((p) => p.label !== 'SENT');
    const m = JSON.parse(shown[0]!.row.json) as Stored;
    const { id, thread } = shown[0]!.row;
    const labels = new Set(shown.flatMap((p) => p.label ?? []));
    const isDraft =
      labels.has('DRAFT') || shown.some((p) => p.flags.has('\\Draft'));
    if (isDraft) labels.add('DRAFT');
    else if (m.from[0]?.email.toLowerCase() === this.account.email.toLowerCase())
      labels.add('SENT');
    if (!isDraft && (received.length ? received : shown).some((p) => !p.flags.has('\\Seen')))
      labels.add('UNREAD');
    if (shown.some((p) => p.flags.has('\\Flagged'))) labels.add('STARRED');
    // No server-side importance over IMAP: treat bulk mail as Other unless the user said otherwise.
    const marked = (flag: string) => shown.some((p) => p.flags.has(flag));
    if (
      marked('$Important') ||
      (!marked('$NotImportant') && !m.listId && !m.listUnsubscribe)
    )
      labels.add('IMPORTANT');
    const attachments = [...leaves(m.structure)]
      .filter((n) => !isBody(n))
      .map((n): Attachment => {
        const cid = n.id?.replace(/^<|>$/g, '') || undefined;
        return {
          id: section(n),
          messageId: id,
          filename:
            filename(n) ||
            cid ||
            (n.type === 'message/rfc822' ? 'message.eml' : n.type === 'text/calendar' ? 'invite.ics' : 'attachment'),
          mimeType: n.type,
          // The server reports the encoded size.
          size: Math.round((n.size ?? 0) * (n.encoding?.toLowerCase() === 'base64' ? 0.73 : 1)),
          contentId: cid,
          isInline: n.disposition === 'inline' || (!!cid && n.disposition !== 'attachment'),
          url: '/api/' + [this.a, 'attachments', id, section(n)].map(encodeURIComponent).join('/'),
        };
      });
    return flags({
      id,
      threadId: thread,
      accountId: this.a,
      internalDate: m.internal,
      date: m.date,
      labelIds: [...labels],
      from: m.from[0] ?? { email: '' },
      to: m.to,
      cc: m.cc,
      bcc: m.bcc,
      replyTo: m.replyTo,
      subject: m.subject,
      snippet: m.snippet,
      rfc822MessageId: m.rfcId,
      inReplyTo: m.inReplyTo,
      references: m.references,
      listId: m.listId,
      listUnsubscribe: m.listUnsubscribe,
      listUnsubscribePost: m.listUnsubscribePost,
      attachments,
      hasAttachments: attachments.length > 0,
      sizeEstimate: m.size,
      isUnread: false,
      isStarred: false,
      isDraft: false,
      isSent: false,
    });
  }
  async threads(ids: string[], full = false) {
    const folders = new Map((await this.folders()).map((f) => [f.path, f]));
    const threads = new Map<string, Map<string, Row[]>>();
    for (const row of this.rows('thread', ids)) {
      if (!threads.has(row.thread)) threads.set(row.thread, new Map());
      const messages = threads.get(row.thread)!;
      messages.set(row.id, [...(messages.get(row.id) ?? []), row]);
    }
    const result = new Map<string, Message[]>();
    for (const [thread, messages] of threads) {
      const list: Message[] = [];
      for (const copies of messages.values()) {
        const m = this.message(copies, folders);
        if (full) await this.body(m, copies[0]!);
        list.push(m);
      }
      result.set(thread, list);
    }
    return result;
  }
  private async body(m: Message, row: Row) {
    const { structure } = JSON.parse(row.json) as Stored;
    const nodes = [...leaves(structure)].filter(isBody);
    if (!nodes.length) return;
    await this.locked(row.path, async (c) => {
      for (const node of nodes) {
        const key = node.type === 'text/html' ? 'bodyHtml' : 'bodyText';
        const room = maxStoredBodyBytes - Buffer.byteLength(m[key] ?? '');
        if (room <= 0) continue;
        const part = await c.download(row.uid, section(node), {
          uid: true,
          maxBytes: room,
        });
        if (!part.content) throw new Fault(404, 'Message no longer on the server');
        const chunks: Buffer[] = [];
        for await (const chunk of part.content) chunks.push(chunk as Buffer);
        m[key] = (m[key] ?? '') + Buffer.concat(chunks).toString();
      }
    });
  }
  async download(id: string, attachment: string, file: string) {
    const [row] = this.rows('id', [id]);
    if (!row) throw new Fault(404, 'Attachment not found');
    await this.locked(row.path, async (c) => {
      const part = await c.download(row.uid, attachment, {
        uid: true,
        decodeText: false,
      });
      if (!part.content) throw new Fault(404, 'Attachment not found');
      await pipeline(
        part.content,
        createWriteStream(file, { flags: 'wx', mode: 0o600 }),
      );
    });
  }

  async profile() {
    return '0';
  }
  async list(page?: string, query?: string): Promise<MailPage> {
    if (query !== undefined) return this.search(query);
    const after = Number(page ?? 0);
    const folders = await this.folders(!page);
    const unfinished = () => folders.find((f) => !this.state(f.path)?.complete);
    let rows = this.changes(after, 200);
    for (let f = unfinished(); !rows.length && f; f = unfinished()) {
      await this.scan(f.path, 200);
      rows = this.changes(after, 200);
    }
    const last = rows.at(-1)?.seq ?? after;
    const more = !!unfinished() || !!this.changes(last, 1).length;
    return {
      ids: rows.map((r) => r.thread),
      ...(more ? { next: String(last) } : { start: String(last) }),
    };
  }
  async history(start: string, page?: string): Promise<HistoryPage> {
    if (!page) await this.poll();
    const after = Number(page ?? start);
    const rows = this.changes(after, 200);
    const last = rows.at(-1)?.seq ?? after;
    return {
      ids: rows.map((r) => r.thread),
      historyId: String(last),
      next: this.changes(last, 1).length ? String(last) : undefined,
    };
  }
  private async poll() {
    const folders = await this.folders(true);
    const count = this.db
      .prepare('SELECT count(*) FROM imap_index WHERE account=? AND path=?')
      .pluck();
    for (const { path, status } of folders) {
      const state = this.state(path);
      if (
        state?.complete &&
        status?.highestModseq !== undefined &&
        String(status.highestModseq) === state.modseq &&
        String(status.uidValidity) === state.validity &&
        status.uidNext === state.next &&
        status.messages === count.get(this.a, path)
      )
        continue;
      await this.scan(path);
    }
    const paths = new Set(folders.map((f) => f.path));
    for (const path of this.db
      .prepare('SELECT path FROM imap_folders WHERE account=?')
      .pluck()
      .all(this.a) as string[])
      if (!paths.has(path)) this.forget(path);
  }
  /** Headers are already indexed locally, so the server is only asked for what needs bodies. */
  private async search(query: string): Promise<MailPage> {
    if (/[(){}]|\b(OR|AROUND)\b/.test(query)) return { ids: [] };
    const criteria: Record<string, string | boolean | Date> = {};
    let bodies = false;
    for (const { field, value, negative } of searchTerms(query)) {
      const key = field || 'text';
      // The search object holds one value per key; leave anything richer to the local index.
      if (negative || key in criteria) return { ids: [] };
      if (key === 'text') {
        criteria.text = value;
        bodies = true;
      } else if (['from', 'to', 'cc', 'bcc', 'subject'].includes(key))
        criteria[key] = value;
      else if (key === 'after' || key === 'before') {
        const date = new Date(value.replaceAll('/', '-'));
        if (!Number.isFinite(+date)) return { ids: [] };
        criteria[key === 'after' ? 'since' : 'before'] = date;
      } else if (key !== 'in' || !['anywhere', 'all'].includes(value))
        return { ids: [] };
    }
    if (!bodies) return { ids: [] };
    const thread = this.db
      .prepare('SELECT thread FROM imap_index WHERE account=? AND path=? AND uid=?')
      .pluck();
    const ids = new Set<string>();
    for (const { path } of await this.folders()) {
      const uids = await this.locked(path, (c) => c.search(criteria, { uid: true }));
      for (const uid of Array.isArray(uids) ? uids : []) {
        const id = thread.get(this.a, path, uid) as string | undefined;
        if (id) ids.add(id);
      }
    }
    return { ids: [...ids] };
  }

  async *contacts() {
    // Address books are not part of IMAP; suggestions build up from the mail itself.
  }
  async aliases() {
    return [
      {
        email: this.account.email,
        name: this.account.displayName,
        isDefault: true,
        isPrimary: true,
      },
    ];
  }
  async draftId(message: Message) {
    return message.id;
  }

  private async execute(ops: Op[]) {
    const touched = new Set<string>();
    // Flags travel with a message, and a copy must be taken before its source moves away.
    for (const kind of ['flag', 'unflag', 'copy', 'move', 'delete'] as const) {
      const groups = new Map<string, Op[]>();
      for (const op of ops.filter((o) => o.kind === kind)) {
        const key = JSON.stringify([op.path, op.value]);
        groups.set(key, [...(groups.get(key) ?? []), op]);
      }
      for (const group of groups.values()) {
        const { path, value } = group[0]!;
        const uids = group.map((o) => o.uid);
        touched.add(path);
        await this.locked(path, async (c) => {
          const uid = { uid: true };
          if (kind === 'flag') {
            const done = await c.messageFlagsAdd(uids, [value], uid);
            // Servers may disallow custom keywords; importance then stays automatic.
            if (value.startsWith('\\')) this.confirm(c, done);
          } else if (kind === 'unflag') {
            const done = await c.messageFlagsRemove(uids, [value], uid);
            if (value.startsWith('\\')) this.confirm(c, done);
          } else if (kind === 'delete')
            this.confirm(c, await c.messageDelete(uids, uid));
          else {
            touched.add(value);
            this.confirm(
              c,
              kind === 'copy'
                ? await c.messageCopy(uids, value, uid)
                : await c.messageMove(uids, value, uid),
            );
          }
        });
      }
    }
    for (const path of touched) await this.scan(path);
  }
  private async modify(m: Modifier) {
    const rows =
      'messageIds' in m
        ? this.rows('id', m.messageIds)
        : 'threadIds' in m
          ? this.rows('thread', m.threadIds)
          : [];
    if (!rows.length) return;
    if (m.type === 'deleteForever')
      return this.execute(
        rows.map(({ path, uid }) => ({ path, uid, kind: 'delete', value: '' })),
      );
    const [add, remove] = labelChange(m);
    if (!add.length && !remove.length) return;
    const folders = await this.folders();
    const labelOf = new Map(folders.map((f) => [f.path, f.label]));
    const ops: Op[] = [];
    const messages = new Map<string, Row[]>();
    for (const row of rows)
      messages.set(row.id, [...(messages.get(row.id) ?? []), row]);
    const sentOnly = (copies: Row[]) => {
      const { from, to, cc } = JSON.parse(copies[0]!.json) as Stored;
      const me = (p: EmailAddress) =>
        p.email.toLowerCase() === this.account.email.toLowerCase();
      return from.some(me) && ![...to, ...cc].some(me);
    };
    for (const copies of messages.values()) {
      const label = (r: Row) => labelOf.get(r.path);
      const push = (r: Row, kind: Op['kind'], value: string) =>
        ops.push({ path: r.path, uid: r.uid, kind, value });
      const isDraft = copies.some(
        (r) => label(r) === 'DRAFT' || r.flags.split(' ').includes('\\Draft'),
      );
      // Thread-wide edits must not drag sent copies and drafts into the inbox or a folder.
      const fixed = isDraft || sentOnly(copies);
      const flag = (name: string, on: boolean) => {
        for (const r of copies)
          if (r.flags.split(' ').includes(name) !== on)
            push(r, on ? 'flag' : 'unflag', name);
      };
      if (remove.includes('UNREAD')) flag('\\Seen', true);
      else if (add.includes('UNREAD') && !fixed) flag('\\Seen', false);
      if (add.includes('STARRED')) flag('\\Flagged', true);
      else if (remove.includes('STARRED')) flag('\\Flagged', false);
      const importance = add.includes('IMPORTANT')
        ? true
        : remove.includes('IMPORTANT')
          ? false
          : undefined;
      if (importance !== undefined) {
        flag('$Important', importance);
        flag('$NotImportant', !importance);
      }

      if (add.includes('TRASH')) {
        const trash = await this.special('\\Trash');
        for (const r of copies) if (r.path !== trash) push(r, 'move', trash);
        continue;
      }
      if (fixed) {
        if (remove.includes('TRASH'))
          for (const r of copies.filter((r) => label(r) === 'TRASH'))
            push(r, 'move', await this.special(isDraft ? '\\Drafts' : '\\Sent'));
        continue;
      }
      if (add.includes('SPAM')) {
        const junk = await this.special('\\Junk');
        for (const r of copies)
          if (r.path !== junk && label(r) !== 'SENT') push(r, 'move', junk);
        continue;
      }
      const free = new Set(copies);
      for (const target of add.filter(
        (l) => l === 'INBOX' || l.startsWith('folder:'),
      )) {
        if (copies.some((r) => label(r) === target)) continue;
        const path = folders.find((f) => f.label === target)?.path;
        if (!path) throw new Fault(404, 'Folder not found');
        // Prefer moving a copy that is leaving its folder anyway, or one that is merely archived.
        const source = [...free].find((r) => {
          const at = label(r);
          return at === undefined || at === 'TRASH' || at === 'SPAM' || remove.includes(at);
        });
        if (source) {
          push(source, 'move', path);
          free.delete(source);
        } else push(copies[0]!, 'copy', path);
      }
      for (const r of free) {
        const at = label(r);
        // Nothing is ever expunged here: the last copy of a message ends up in Archive.
        if (at && remove.includes(at) && !['SENT', 'DRAFT'].includes(at))
          push(r, 'move', await this.special('\\Archive'));
      }
    }
    await this.execute(ops);
    // Even a no-op must be projected again to replace what the UI assumed would happen.
    this.bump(rows.map((r) => r.thread));
  }

  private async findIn(path: string, rfcId: string) {
    const uids = await this.locked(path, (c) =>
      c.search({ header: { 'message-id': rfcId } }, { uid: true }),
    );
    return Array.isArray(uids) && uids.length > 0;
  }
  private async append(role: Role, raw: Buffer, rfcId: string, flagsToSet: string[], check: boolean) {
    const path = await this.special(role);
    if (!check || !(await this.findIn(path, rfcId))) {
      const client = await this.client();
      this.confirm(client, await client.append(path, raw, flagsToSet));
    }
    return path;
  }
  /** Remove a superseded draft, but only from Drafts: the same id may live on elsewhere. */
  private async dropDraft(id: string | undefined) {
    if (!id) return;
    const drafts = await this.special('\\Drafts');
    await this.execute(
      this.rows('id', [id])
        .filter((r) => r.path === drafts)
        .map(({ path, uid }) => ({ path, uid, kind: 'delete', value: '' })),
    );
  }
  private async saveDraft(d: Draft, ctx: ReplayContext): Promise<ReplayResult> {
    const rfcId = messageId(ctx.key),
      id = identity(rfcId);
    const raw = Buffer.from(await mime(d, ctx), 'base64url');
    const path = await this.append('\\Drafts', raw, rfcId, ['\\Draft', '\\Seen'], !!ctx.retry);
    await this.scan(path);
    const [row] = this.rows('id', [id]);
    if (!row) throw new Fault(503, 'Draft not visible on the server yet');
    // Only now is it safe to drop the previous version.
    if (ctx.draft?.providerDraftId !== id)
      await this.dropDraft(ctx.draft?.providerDraftId);
    return { providerDraftId: id, message: { id, threadId: row.thread } };
  }
  /**
   * SMTP cannot be asked whether an earlier attempt went through, so the outcome is journalled:
   * "sending" is written before the handover and stays if the answer was lost.
   */
  private async deliver(d: Draft, ctx: ReplayContext) {
    let journal = this.db
      .prepare('SELECT state FROM imap_sent WHERE account=? AND key=?')
      .pluck()
      .get(this.a, ctx.key) as string | undefined;
    const mark = (state?: string) =>
      state
        ? this.db
            .prepare('INSERT OR REPLACE INTO imap_sent VALUES(?,?,?)')
            .run(this.a, ctx.key, state)
        : this.db
            .prepare('DELETE FROM imap_sent WHERE account=? AND key=?')
            .run(this.a, ctx.key);
    if (journal === 'sending')
      throw new Fault(409, 'Delivery could not be confirmed. Check with the recipient before trying again.');
    if (!journal) {
      const to = [...new Set([...d.to, ...d.cc, ...d.bcc].map((p) => p.email))];
      if (!to.length) throw new Fault(422, 'Add at least one recipient');
      const raw = Buffer.from(await mime(d, ctx, false), 'base64url');
      const smtp = await openSmtp(await this.credentials());
      mark('sending');
      try {
        const refused = await new Promise<string[]>((resolve, reject) => {
          smtp.once('error', reject);
          smtp.once('end', () => reject(new Error('Connection closed')));
          smtp.send({ from: d.from.email, to }, raw, (error, info) =>
            error ? reject(error) : resolve(info.rejected),
          );
        });
        journal = ['sent', ...refused].join(' ');
        mark(journal);
      } catch (error) {
        const { responseCode } = error as { responseCode?: number };
        // Only an explicit answer from the server proves the message was not accepted.
        if (!responseCode)
          throw new Fault(
            409,
            'Delivery could not be confirmed. Check with the recipient before trying again.',
          );
        mark();
        if (responseCode < 500)
          throw new Fault(503, 'Outgoing mail server unavailable');
        throw new Fault(422, 'The mail server rejected this message');
      } finally {
        smtp.close();
      }
    }
    // The Sent copy is filed by the client, and keeps Bcc for the sender's own records.
    const sent = await this.append(
      '\\Sent',
      Buffer.from(await mime(d, ctx), 'base64url'),
      messageId(ctx.key),
      ['\\Seen'],
      true,
    );
    await this.scan(sent);
    // It went out to everyone else, so a blind retry would repeat it for them.
    const refused = journal?.split(' ').slice(1) ?? [];
    if (refused.length)
      throw new Fault(422, 'Sent, but refused for ' + refused.join(', '));
  }
  async replay(m: Modifier, ctx: ReplayContext): Promise<ReplayResult> {
    if (
      (m.type === 'remind' && !m.archive) ||
      (m.type === 'sendDraft' && m.sendAt)
    )
      return {};
    switch (m.type) {
      case 'createLabel':
        return { label: await this.createLabel(m.name) };
      case 'saveDraft':
        return this.saveDraft(m.draft, ctx);
      case 'discardDraft':
        await this.dropDraft(ctx.draft?.providerDraftId);
        return {};
      case 'sendDraft':
        if (!ctx.draft) throw new Fault(409, 'Draft unavailable');
        await this.deliver(ctx.draft, ctx);
        await this.dropDraft(ctx.draft.providerDraftId);
        return {};
      case 'unsubscribe': {
        const action = await unsubscribe(this.account, ctx);
        if ('result' in action) return action.result;
        await this.deliver(action.mail, { ...ctx, parent: undefined });
        return {};
      }
    }
    await this.modify(m);
    return {};
  }
}
