import { createHash } from 'node:crypto';
import { createWriteStream } from 'node:fs';
import { open, readFile, stat } from 'node:fs/promises';
import { pipeline } from 'node:stream/promises';
import { Readable } from 'node:stream';
import { setTimeout as delay } from 'node:timers/promises';
import type { VacationSettings } from '@ultrahuman/core';
import { microsoftEndpoints } from './endpoints.js';
import { transient } from './gmail.js';
import { flags, labelChange, searchTerms } from './model.js';
import { unsubscribe } from './unsubscribe.js';
import {
  Fault,
  type Account,
  type Attachment,
  type Contact,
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

/** Immutable IDs survive folder moves and the draft-to-sent transition. */
const immutable = 'IdType="ImmutableId"';
/** Stamped on drafts so a retry can find what an unacknowledged attempt created. */
const keyProperty =
  'String {6d1f7a52-3c0e-4b7e-9d55-0f5a7c1e2b94} Name UltrahumanKey';
const wellKnown = {
  inbox: 'INBOX',
  sentitems: 'SENT',
  outbox: 'SENT',
  drafts: 'DRAFT',
  deleteditems: 'TRASH',
  junkemail: 'SPAM',
  archive: undefined,
} as const;
const uploadThreshold = 3 * 1024 * 1024;
const uploadChunk = 10 * 320 * 1024;

type Recipient = { emailAddress?: { name?: string; address?: string } };
interface GraphMessage {
  id: string;
  conversationId: string;
  changeKey?: string;
  parentFolderId?: string;
  receivedDateTime?: string;
  sentDateTime?: string;
  lastModifiedDateTime?: string;
  isRead?: boolean;
  isDraft?: boolean;
  flag?: { flagStatus?: string };
  categories?: string[];
  inferenceClassification?: string;
  from?: Recipient;
  toRecipients?: Recipient[];
  ccRecipients?: Recipient[];
  bccRecipients?: Recipient[];
  replyTo?: Recipient[];
  subject?: string | null;
  bodyPreview?: string;
  body?: { contentType: string; content: string };
  hasAttachments?: boolean;
  internetMessageId?: string;
  internetMessageHeaders?: { name: string; value: string }[];
  '@removed'?: unknown;
}
interface GraphAttachment {
  '@odata.type'?: string;
  id: string;
  name?: string;
  contentType?: string | null;
  size?: number;
  isInline?: boolean;
  contentId?: string | null;
}
interface GraphFolder {
  id: string;
  displayName: string;
  parentFolderId?: string;
  childFolderCount?: number;
}
interface Page<T> {
  value: T[];
  '@odata.nextLink'?: string;
  '@odata.deltaLink'?: string;
}
interface Folder {
  id: string;
  name: string;
  label?: string;
  user: boolean;
  parentId?: string;
}
/** Delta links per folder, plus the folders still being walked. */
interface Walk {
  links: Record<string, string>;
  pending: [folder: string, url: string][];
}
interface Call {
  url: string;
  method?: string;
  body?: unknown;
}

const metadataFields = [
  'id',
  'conversationId',
  'changeKey',
  'parentFolderId',
  'receivedDateTime',
  'sentDateTime',
  'lastModifiedDateTime',
  'isRead',
  'isDraft',
  'flag',
  'categories',
  'inferenceClassification',
  'from',
  'toRecipients',
  'ccRecipients',
  'bccRecipients',
  'replyTo',
  'subject',
  'bodyPreview',
  'hasAttachments',
  'internetMessageId',
  'internetMessageHeaders',
].join(',');
const stateFields =
  'id,conversationId,parentFolderId,isDraft,isRead,flag,categories,inferenceClassification,from,toRecipients,ccRecipients';
const attachmentFields =
  'id,name,contentType,size,isInline,microsoft.graph.fileAttachment/contentId';
const e = encodeURIComponent;
const quote = (value: string) => value.replaceAll("'", "''");
const people = (list: Recipient[] = []): EmailAddress[] =>
  list
    .filter((r) => r.emailAddress?.address)
    .map((r) => ({
      email: r.emailAddress!.address!,
      name: r.emailAddress!.name || undefined,
    }));
const recipients = (list: EmailAddress[]): Recipient[] =>
  list.map((a) => ({ emailAddress: { address: a.email, name: a.name } }));

/** Translate the app's Gmail-style query, or give up so the local index answers alone. */
export function kql(query: string) {
  if (/[(){}]|\b(OR|AROUND)\b/.test(query)) return undefined;
  const clauses: string[] = [];
  for (const { field, value, negative } of searchTerms(query)) {
    const text = value.replace(/["\\]/g, ' ').trim();
    if (!text) continue;
    const phrase = `"${text}"`;
    let clause: string;
    if (!field) clause = phrase;
    else if (['from', 'to', 'cc', 'bcc', 'subject'].includes(field))
      clause = `${field}:${phrase}`;
    else if (field === 'filename') clause = `attachment:${phrase}`;
    else if (field === 'has' && text === 'attachment')
      clause = 'hasAttachments:true';
    else if (field === 'is' && (text === 'unread' || text === 'read'))
      clause = `isRead:${text === 'read'}`;
    else if (field === 'in' && ['anywhere', 'all'].includes(text)) continue;
    else if (field === 'after' || field === 'before') {
      const date = Date.parse(text.replaceAll('/', '-'));
      if (!Number.isFinite(date)) return undefined;
      clause = `received${field === 'after' ? '>=' : '<'}${new Date(date).toISOString().slice(0, 10)}`;
    } else return undefined;
    clauses.push((negative ? 'NOT ' : '') + clause);
  }
  return clauses.length ? clauses.join(' AND ') : undefined;
}

export class Outlook implements MailProvider {
  private base = microsoftEndpoints().graph;
  private known?: Promise<Map<string, Folder>>;
  /** Which backfill page first returned each thread, so later pages can skip it but retries cannot. */
  private seen = new Map<string, string>();
  constructor(
    readonly account: Account,
    readonly token: (force?: boolean) => Promise<string>,
    readonly threadOf: (messageId: string) => string | undefined,
  ) {}

  private async request(
    url: string,
    init: RequestInit = {},
    read = true,
  ): Promise<Response> {
    const target = url.startsWith('/') ? this.base + url : url;
    // Paging links come back from the server; the token must not follow them elsewhere.
    if (!target.startsWith(this.base + '/'))
      throw new Fault(502, 'Unexpected Microsoft Graph link');
    let refresh = false;
    for (let attempt = 0; ; attempt++) {
      const auth = await this.token(refresh);
      const res = await fetch(target, {
        ...init,
        headers: {
          Prefer: immutable,
          ...init.headers,
          Authorization: 'Bearer ' + auth,
        },
        signal: AbortSignal.timeout(60000),
      });
      if (res.ok) return res;
      await res.body?.cancel();
      if (res.status === 401 && !refresh) {
        refresh = true;
        continue;
      }
      if (!read || !transient(res.status) || attempt >= 4)
        throw this.fault(res.status);
      await this.backoff(attempt, res.headers.get('retry-after'));
    }
  }
  private fault(status: number) {
    // Exchange reports write races as conflicts; the queue should simply try again.
    return new Fault(
      status === 409 || status === 412 ? 503 : status,
      'Microsoft Graph request failed (' + status + ')',
    );
  }
  private backoff(attempt: number, header?: string | null) {
    const seconds = Number(header);
    return delay(
      Math.max(
        Number.isFinite(seconds) ? Math.min(seconds, 120) * 1000 : 0,
        500 * 2 ** attempt + Math.random() * 300,
      ),
    );
  }
  private async get<T>(url: string, prefer?: string): Promise<T> {
    return (await (
      await this.request(
        url,
        prefer ? { headers: { Prefer: immutable + ', ' + prefer } } : {},
      )
    ).json()) as T;
  }
  private async mutate<T>(url: string, method: string, body?: unknown) {
    const res = await this.request(
      url,
      {
        method,
        ...(body === undefined
          ? {}
          : {
              headers: { 'Content-Type': 'application/json' },
              body: JSON.stringify(body),
            }),
      },
      false,
    );
    const text = await res.text();
    return (text ? JSON.parse(text) : undefined) as T;
  }
  /** Run calls through $batch. Each result is a body, or a Fault for that call alone. */
  private async batch<T>(calls: Call[], prefer?: string): Promise<(T | Fault)[]> {
    const results = new Array<T | Fault>(calls.length);
    let queue = calls.map((_, i) => i);
    for (let attempt = 0; queue.length; attempt++) {
      const throttled: number[] = [];
      let wait: string | undefined;
      for (let at = 0; at < queue.length; at += 20) {
        const group = queue.slice(at, at + 20);
        const response = (await (
          await this.request('/$batch', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              requests: group.map((i) => ({
                id: String(i),
                method: calls[i]!.method ?? 'GET',
                url: calls[i]!.url.startsWith(this.base)
                  ? calls[i]!.url.slice(this.base.length)
                  : calls[i]!.url,
                body: calls[i]!.body,
                headers: {
                  Prefer: prefer ? immutable + ', ' + prefer : immutable,
                  ...(calls[i]!.body === undefined
                    ? {}
                    : { 'Content-Type': 'application/json' }),
                },
              })),
            }),
          })
        ).json()) as {
          responses: {
            id: string;
            status: number;
            headers?: Record<string, string>;
            body?: T;
          }[];
        };
        const byId = new Map(response.responses.map((r) => [Number(r.id), r]));
        for (const i of group) {
          const r = byId.get(i);
          if (!r) throw new Fault(502, 'Incomplete Microsoft Graph batch');
          if (r.status >= 200 && r.status < 300) results[i] = r.body as T;
          else {
            results[i] = this.fault(r.status);
            // A throttled call was never executed, so even a write is safe to repeat.
            if (r.status === 429 || (transient(r.status) && !calls[i]!.method)) {
              throttled.push(i);
              wait ??= r.headers?.['Retry-After'] ?? r.headers?.['retry-after'];
            }
          }
        }
      }
      if (attempt >= 4) break;
      queue = throttled;
      if (queue.length) await this.backoff(attempt, wait);
    }
    return results;
  }
  private async all<T>(url: string): Promise<T[]> {
    const items: T[] = [];
    for (let next: string | undefined = url; next; ) {
      const page: Page<T> = await this.get<Page<T>>(next);
      items.push(...page.value);
      next = page['@odata.nextLink'];
    }
    return items;
  }

  private folders(refresh = false) {
    if (!this.known || refresh) {
      const load = this.loadFolders();
      this.known = load;
      load.catch(() => {
        if (this.known === load) this.known = undefined;
      });
    }
    return this.known;
  }
  private async loadFolders() {
    const names = Object.keys(wellKnown) as (keyof typeof wellKnown)[];
    const system = new Map<string, keyof typeof wellKnown>();
    const found = await this.batch<GraphFolder>(
      names.map((name) => ({ url: `/me/mailFolders/${name}?$select=id` })),
    );
    for (const [i, folder] of found.entries()) {
      if (!(folder instanceof Fault)) system.set(folder.id, names[i]!);
      else if (folder.statusCode !== 404) throw folder;
    }
    const result = new Map<string, Folder>();
    const visit = async (url: string, parent?: Folder) => {
      for (const f of await this.all<GraphFolder>(url)) {
        const known = system.get(f.id);
        // Anything filed below Deleted Items or Junk is deleted or junk too.
        const inherited =
          parent?.label === 'TRASH' || parent?.label === 'SPAM'
            ? parent.label
            : undefined;
        const user = !known && !inherited;
        const folder: Folder = {
          id: f.id,
          name: (parent?.user ? parent.name + '/' : '') + f.displayName,
          label: known
            ? wellKnown[known]
            : (inherited ?? 'folder:' + f.id),
          user,
          parentId: parent?.user ? parent.id : undefined,
        };
        result.set(f.id, folder);
        if (f.childFolderCount)
          await visit(`/me/mailFolders/${e(f.id)}/childFolders?$top=100`, folder);
      }
    };
    await visit('/me/mailFolders?$top=100');
    return result;
  }
  async labels(): Promise<Label[]> {
    const accountId = this.account.id;
    const [folders, categories] = await Promise.all([
      this.folders(true),
      this.all<{ displayName: string }>('/me/outlook/masterCategories'),
    ]);
    return [
      ...['INBOX', 'SENT', 'DRAFT', 'TRASH', 'SPAM', 'STARRED', 'IMPORTANT', 'UNREAD'].map(
        (id): Label => ({ id, accountId, name: id, type: 'system' }),
      ),
      ...[...folders.values()]
        .filter((f) => f.user)
        .map(
          (f): Label => ({
            id: f.label!,
            accountId,
            name: f.name,
            type: 'user',
            kind: 'folder',
            parentId: f.parentId ? 'folder:' + f.parentId : null,
          }),
        ),
      ...categories.map((c) => this.category(c.displayName)),
    ];
  }
  private category(name: string): Label {
    return {
      id: 'category:' + name,
      accountId: this.account.id,
      name,
      type: 'user',
      kind: 'category',
      parentId: null,
    };
  }
  async renameLabel(id: string, name: string): Promise<Label> {
    if (!id.startsWith('folder:'))
      throw new Fault(422, 'Outlook categories cannot be renamed');
    const folder = (await this.folders()).get(id.slice(7));
    if (!folder) throw new Fault(404, 'Folder not found');
    await this.mutate('/me/mailFolders/' + e(folder.id), 'PATCH', {
      displayName: name.split('/').at(-1),
    });
    const label = (await this.labels()).find((l) => l.id === id);
    if (!label) throw new Fault(503, 'Provider did not confirm label');
    return label;
  }

  private outgoing(m: Pick<GraphMessage, 'from' | 'isDraft'>) {
    return (
      !m.isDraft &&
      m.from?.emailAddress?.address?.toLowerCase() ===
        this.account.email.toLowerCase()
    );
  }
  private normalize(m: GraphMessage, folders: Map<string, Folder>): Message {
    const folder = folders.get(m.parentFolderId ?? '')?.label;
    const headers = new Map(
      (m.internetMessageHeaders ?? []).map((h) => [h.name.toLowerCase(), h.value]),
    );
    const labels = new Set<string>(
      (m.categories ?? []).map((name) => 'category:' + name),
    );
    if (folder) labels.add(folder);
    if (m.isDraft) labels.add('DRAFT');
    else if (this.outgoing(m)) labels.add('SENT');
    if (m.isRead === false && !m.isDraft) labels.add('UNREAD');
    if (m.flag?.flagStatus === 'flagged') labels.add('STARRED');
    if (m.inferenceClassification !== 'other') labels.add('IMPORTANT');
    const received = Date.parse(
      (m.isDraft ? m.lastModifiedDateTime : m.receivedDateTime) ?? '',
    );
    const sent = Date.parse(m.sentDateTime ?? '');
    return flags({
      id: m.id,
      threadId: m.conversationId,
      accountId: this.account.id,
      historyId: m.changeKey,
      internalDate: Number.isFinite(received) ? received : Date.now(),
      date: Number.isFinite(sent) ? sent : undefined,
      labelIds: [...labels],
      from: people(m.from ? [m.from] : [])[0] ?? {
        email: m.isDraft ? this.account.email : '',
      },
      to: people(m.toRecipients),
      cc: people(m.ccRecipients),
      bcc: people(m.bccRecipients),
      replyTo: people(m.replyTo),
      subject: m.subject ?? '',
      snippet: m.bodyPreview ?? '',
      rfc822MessageId: m.internetMessageId,
      inReplyTo: headers.get('in-reply-to'),
      references: headers.get('references')?.match(/<[^>]+>/g) ?? undefined,
      listUnsubscribe: headers.get('list-unsubscribe'),
      listUnsubscribePost: headers.get('list-unsubscribe-post'),
      listId: headers.get('list-id'),
      attachments: [],
      hasAttachments: !!m.hasAttachments,
      ...(m.body
        ? m.body.contentType.toLowerCase() === 'html'
          ? { bodyHtml: m.body.content }
          : { bodyText: m.body.content }
        : {}),
      isUnread: false,
      isStarred: false,
      isDraft: false,
      isSent: false,
    });
  }
  private attachment(messageId: string, a: GraphAttachment): Attachment {
    const item = a['@odata.type']?.endsWith('itemAttachment');
    const name = a.name || a.contentId || 'attachment';
    return {
      id: a.id,
      messageId,
      filename: item && !/\.(eml|ics|vcf)$/i.test(name) ? name + '.eml' : name,
      mimeType: a.contentType || (item ? 'message/rfc822' : 'application/octet-stream'),
      size: a.size ?? 0,
      contentId: a.isInline ? (a.contentId?.replace(/^<|>$/g, '') ?? undefined) : undefined,
      isInline: !!a.isInline,
      url:
        '/api/' +
        [this.account.id, 'attachments', messageId, a.id].map(e).join('/'),
    };
  }
  private conversation(id: string, select: string) {
    return `/me/messages?$filter=${e(`conversationId eq '${quote(id)}'`)}&$select=${select}&$top=100`;
  }
  private async conversations(ids: string[], select: string) {
    const pages = await this.batch<Page<GraphMessage>>(
      ids.map((id) => ({ url: this.conversation(id, select) })),
    );
    return Promise.all(
      pages.map(async (page) => {
        if (page instanceof Fault) throw page;
        const next = page['@odata.nextLink'];
        return next
          ? [...page.value, ...(await this.all<GraphMessage>(next))]
          : page.value;
      }),
    );
  }
  async threads(ids: string[], full = false) {
    const result = new Map<string, Message[]>();
    if (!ids.length) return result;
    const raw = await this.conversations(
      ids,
      full ? metadataFields + ',body' : metadataFields,
    );
    let folders = await this.folders();
    if (raw.flat().some((m) => m.parentFolderId && !folders.has(m.parentFolderId)))
      folders = await this.folders(true);
    for (const [i, id] of ids.entries()) {
      if (!raw[i]!.length) continue;
      const messages = raw[i]!.map((m) => this.normalize(m, folders));
      if (full) await this.attach(messages);
      result.set(id, messages);
    }
    return result;
  }
  /** hasAttachments ignores inline images, so a cid: reference also means there is something to list. */
  private async attach(messages: Message[]) {
    const wanted = messages.filter(
      (m) => m.hasAttachments || /\bcid:/i.test(m.bodyHtml ?? ''),
    );
    const lists = await this.batch<Page<GraphAttachment>>(
      wanted.map((m) => ({
        url: `/me/messages/${e(m.id)}/attachments?$select=${attachmentFields}`,
      })),
    );
    for (const [i, list] of lists.entries()) {
      if (list instanceof Fault) throw list;
      const m = wanted[i]!;
      m.attachments = list.value.map((a) => this.attachment(m.id, a));
      m.hasAttachments ||= !!m.attachments.length;
    }
  }

  /** The real cursor is collected by the backfill walk and returned as MailPage.start. */
  async profile() {
    return '';
  }
  private fresh(folder: string) {
    return `/me/mailFolders/${e(folder)}/messages/delta?$select=conversationId,isRead,isDraft,flag,categories,parentFolderId,inferenceClassification&$orderby=${e('receivedDateTime desc')}`;
  }
  /** Advance folder deltas until enough threads changed or every folder is current. */
  private async walk(state: Walk, width: number, target: number) {
    const ids = new Set<string>();
    while (state.pending.length && ids.size < target) {
      const step = state.pending.slice(0, width);
      const pages = await this.batch<Page<GraphMessage>>(
        step.map(([, url]) => ({ url })),
        'odata.maxpagesize=50',
      );
      const again: Walk['pending'] = [];
      for (const [i, page] of pages.entries()) {
        const [folder] = step[i]!;
        if (page instanceof Fault) throw page;
        for (const item of page.value) {
          // Removals carry only the message id. Moves also surface in the target folder.
          const id = item.conversationId ?? this.threadOf(item.id);
          if (id) ids.add(id);
        }
        const next = page['@odata.nextLink'],
          delta = page['@odata.deltaLink'];
        if (next) again.push([folder, next]);
        else if (delta) state.links[folder] = delta;
        else throw new Fault(502, 'Incomplete Microsoft Graph delta');
      }
      state.pending = [...again, ...state.pending.slice(width)];
    }
    return [...ids];
  }
  async list(page?: string, query?: string): Promise<MailPage> {
    if (query !== undefined) return this.search(page, query);
    let state: Walk;
    if (page) state = JSON.parse(page) as Walk;
    else {
      this.seen.clear();
      const folders = [...(await this.folders(true)).values()];
      const rank = (f: Folder) =>
        ['INBOX', 'SENT', 'DRAFT'].indexOf(f.label ?? '') + 1 || 9;
      state = {
        links: {},
        pending: folders
          .sort((l, r) => rank(l) - rank(r))
          .map((f) => [f.id, this.fresh(f.id)]),
      };
    }
    const key = createHash('sha256').update(page ?? '').digest('hex');
    let ids: string[];
    try {
      ids = await this.walk(state, 1, 40);
    } catch (error) {
      // An expired page link restarts the backfill; nothing it holds can be resumed.
      if (page && error instanceof Fault && [404, 410].includes(error.statusCode))
        throw new Fault(400, error.message);
      throw error;
    }
    const fresh = ids.filter((id) => (this.seen.get(id) ?? key) === key);
    for (const id of fresh) this.seen.set(id, key);
    if (state.pending.length) return { ids: fresh, next: JSON.stringify(state) };
    this.seen.clear();
    return { ids: fresh, start: JSON.stringify(state.links) };
  }
  private async search(page: string | undefined, query: string) {
    const text = kql(query);
    if (!page && !text) return { ids: [] };
    const res = await this.get<Page<GraphMessage>>(
      page ??
        `/me/messages?$search=${e(`"${text!.replaceAll('"', '\\"')}"`)}&$select=id,conversationId&$top=50`,
    );
    return {
      ids: [...new Set(res.value.map((m) => m.conversationId))],
      next: res['@odata.nextLink'],
    };
  }
  async history(start: string, page?: string): Promise<HistoryPage> {
    let state: Walk;
    if (page) state = JSON.parse(page) as Walk;
    else {
      const links = JSON.parse(start || '{}') as Record<string, string>;
      const folders = await this.folders(true);
      // A purged folder takes its messages with it and leaves no delta behind.
      if (Object.keys(links).some((id) => !folders.has(id)))
        throw new Fault(404, 'Mail folder removed');
      state = {
        links,
        pending: [...folders.keys()].map((id) => [
          id,
          links[id] ?? this.fresh(id),
        ]),
      };
    }
    let ids: string[];
    try {
      ids = await this.walk(state, 20, 100);
    } catch (error) {
      // Expired or unknown delta tokens cannot be resumed; ask for a full rescan.
      if (error instanceof Fault && [400, 404, 410].includes(error.statusCode))
        throw new Fault(404, 'Outlook change history expired');
      throw error;
    }
    return {
      ids,
      next: state.pending.length ? JSON.stringify(state) : undefined,
      historyId: JSON.stringify(state.links),
    };
  }

  async *contacts(): AsyncIterable<Partial<Contact> & { email: string }> {
    let next: string | undefined =
      '/me/contacts?$select=displayName,emailAddresses,companyName,jobTitle&$top=200';
    while (next) {
      const page: Page<{
        displayName?: string;
        companyName?: string | null;
        jobTitle?: string | null;
        emailAddresses?: { address?: string }[];
      }> = await this.get(next);
      for (const person of page.value)
        for (const { address } of person.emailAddresses ?? [])
          if (address?.includes('@'))
            yield {
              email: address,
              ...(person.displayName ? { name: person.displayName } : {}),
              ...(person.companyName ? { company: person.companyName } : {}),
              ...(person.jobTitle ? { title: person.jobTitle } : {}),
            };
      next = page['@odata.nextLink'];
    }
  }
  async download(messageId: string, id: string, file: string) {
    const res = await this.request(
      `/me/messages/${e(messageId)}/attachments/${e(id)}/$value`,
    );
    if (!res.body) throw new Fault(502, 'Empty attachment response');
    await pipeline(
      Readable.fromWeb(res.body as Parameters<typeof Readable.fromWeb>[0]),
      createWriteStream(file, { flags: 'wx', mode: 0o600 }),
    );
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
  async vacation(value?: VacationSettings): Promise<VacationSettings> {
    const zone = Intl.DateTimeFormat().resolvedOptions().timeZone;
    if (value) {
      const text = value.messageText
        .replaceAll('&', '&amp;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;')
        .replaceAll('\n', '<br>');
      const midnight = (day: string, offset: number) => {
        const date = new Date(day + 'T00:00:00');
        date.setDate(date.getDate() + offset);
        return { dateTime: date.toISOString().slice(0, 19), timeZone: 'UTC' };
      };
      const first = value.firstDay;
      await this.mutate('/me/mailboxSettings', 'PATCH', {
        automaticRepliesSetting: {
          status: !value.enabled
            ? 'disabled'
            : first && value.lastDay
              ? 'scheduled'
              : 'alwaysEnabled',
          externalAudience: value.domainOnly
            ? 'none'
            : value.contactsOnly
              ? 'contactsOnly'
              : 'all',
          internalReplyMessage: text,
          externalReplyMessage: text,
          ...(first && value.lastDay
            ? {
                scheduledStartDateTime: midnight(first, 0),
                scheduledEndDateTime: midnight(value.lastDay, 1),
              }
            : {}),
        },
      });
    }
    type When = { dateTime: string; timeZone: string };
    const { automaticRepliesSetting: s } = await this.get<{
      automaticRepliesSetting: {
        status: string;
        externalAudience?: string;
        internalReplyMessage?: string;
        externalReplyMessage?: string;
        scheduledStartDateTime?: When;
        scheduledEndDateTime?: When;
      };
    }>('/me/mailboxSettings?$select=automaticRepliesSetting');
    const day = (when: When | undefined, offset: number) => {
      if (s.status !== 'scheduled' || !when) return null;
      const date = new Date(
        Date.parse(when.dateTime.slice(0, 19) + 'Z') + offset,
      );
      return new Intl.DateTimeFormat('en-CA', {
        timeZone: zone,
        year: 'numeric',
        month: '2-digit',
        day: '2-digit',
      }).format(date);
    };
    return {
      enabled: s.status !== 'disabled',
      // Exchange replies with the original subject; there is no setting to round-trip.
      subject: '',
      messageText: (s.externalReplyMessage || s.internalReplyMessage || '')
        .replace(/<(style|head)[\s\S]*?<\/\1>/gi, '')
        .replace(/\r?\n/g, '')
        .replace(/<br\s*\/?>|<\/(p|div)>/gi, '\n')
        .replace(/<[^>]+>/g, '')
        .replaceAll('&nbsp;', ' ')
        .replaceAll('&lt;', '<')
        .replaceAll('&gt;', '>')
        .replaceAll('&amp;', '&')
        .trim(),
      contactsOnly: s.externalAudience === 'contactsOnly',
      domainOnly: s.externalAudience === 'none',
      firstDay: day(s.scheduledStartDateTime, 0),
      lastDay: day(s.scheduledEndDateTime, -1),
    };
  }

  private async findByKey(key: string) {
    const filter = `singleValueExtendedProperties/Any(ep: ep/id eq '${keyProperty}' and ep/value eq '${quote(key)}')`;
    const page = await this.get<Page<GraphMessage>>(
      `/me/messages?$filter=${e(filter)}&$select=id,isDraft`,
    );
    return page.value[0];
  }
  private async lookup(id: string) {
    try {
      return await this.get<GraphMessage>(
        `/me/messages/${e(id)}?$select=id,isDraft`,
      );
    } catch (error) {
      if (error instanceof Fault && error.statusCode === 404) return undefined;
      throw error;
    }
  }
  /** The server copy this job should write to, whether from an earlier save or an interrupted attempt. */
  private async existing(ctx: ReplayContext) {
    const id = ctx.draft?.providerDraftId;
    return (
      (id ? await this.lookup(id) : undefined) ??
      (ctx.retry ? await this.findByKey(ctx.key) : undefined)
    );
  }
  private async writeDraft(d: Draft, ctx: ReplayContext, id?: string) {
    const body = {
      subject: d.subject,
      body: { contentType: 'html', content: d.bodyHtml },
      toRecipients: recipients(d.to),
      ccRecipients: recipients(d.cc),
      bccRecipients: recipients(d.bcc),
      ...(d.from.email.toLowerCase() === this.account.email.toLowerCase()
        ? {}
        : { from: recipients([d.from])[0] }),
      singleValueExtendedProperties: [{ id: keyProperty, value: ctx.key }],
    };
    // createReply is what places the draft in the parent's conversation and sets its reply headers.
    if (!id && ctx.parent)
      id = (
        await this.mutate<GraphMessage>(
          `/me/messages/${e(ctx.parent.id)}/createReply`,
          'POST',
        )
      ).id;
    const saved = id
      ? await this.mutate<GraphMessage>('/me/messages/' + e(id), 'PATCH', body)
      : await this.mutate<GraphMessage>('/me/messages', 'POST', body);
    await this.writeAttachments(saved.id, d, ctx);
    return saved;
  }
  private async writeAttachments(id: string, d: Draft, ctx: ReplayContext) {
    const path = `/me/messages/${e(id)}/attachments`;
    const current = await this.all<GraphAttachment>(
      `${path}?$select=${attachmentFields}`,
    );
    const keep = new Set<string>();
    const missing: { a: Attachment; contentId: string }[] = [];
    for (const a of d.attachments) {
      // Regular files carry a derived content id so an unchanged file is not uploaded on every save.
      const contentId =
        a.contentId ??
        'uh-' +
          createHash('sha256')
            .update(JSON.stringify([a.messageId, a.id]))
            .digest('hex')
            .slice(0, 32);
      const match = current.find(
        (c) =>
          !keep.has(c.id) &&
          ((a.messageId === id && c.id === a.id) || c.contentId === contentId),
      );
      if (match) keep.add(match.id);
      else missing.push({ a, contentId });
    }
    // Read replacements first: a source may be one of the attachments about to be removed.
    const files = await Promise.all(
      missing.map(async ({ a }) => {
        const file = await ctx.attachment(a.messageId, a.id);
        return { file, size: (await stat(file)).size };
      }),
    );
    for (const c of current)
      if (!keep.has(c.id)) await this.mutate(`${path}/${e(c.id)}`, 'DELETE');
    for (const [i, { a, contentId }] of missing.entries()) {
      const { file, size } = files[i]!;
      const common = { name: a.filename, contentId, isInline: !!a.contentId };
      if (size < uploadThreshold)
        await this.mutate(path, 'POST', {
          '@odata.type': '#microsoft.graph.fileAttachment',
          ...common,
          contentType: a.mimeType,
          contentBytes: await readFile(file, 'base64'),
        });
      else await this.upload(path, file, size, { ...common, contentType: a.mimeType });
    }
  }
  private async upload(path: string, file: string, size: number, item: object) {
    const { uploadUrl } = await this.mutate<{ uploadUrl: string }>(
      path + '/createUploadSession',
      'POST',
      { AttachmentItem: { attachmentType: 'file', size, ...item } },
    );
    const handle = await open(file, 'r');
    try {
      for (let at = 0; at < size; at += uploadChunk) {
        const length = Math.min(uploadChunk, size - at);
        const { buffer } = await handle.read(Buffer.alloc(length), 0, length, at);
        // The URL is pre-authenticated and on another host: no bearer token here.
        const res = await fetch(uploadUrl, {
          method: 'PUT',
          headers: {
            'Content-Type': 'application/octet-stream',
            'Content-Range': `bytes ${at}-${at + length - 1}/${size}`,
          },
          body: buffer,
          signal: AbortSignal.timeout(120000),
        });
        await res.body?.cancel();
        if (!res.ok) throw this.fault(res.status);
      }
    } finally {
      await handle.close();
    }
  }

  /** One location and one set of flags per message, so label edits become a move plus a patch. */
  private plan(
    m: GraphMessage,
    folders: Map<string, Folder>,
    add: string[],
    remove: string[],
  ) {
    const at = folders.get(m.parentFolderId ?? '')?.label;
    const mine = this.outgoing(m);
    const me = this.account.email.toLowerCase();
    const received = people([...(m.toRecipients ?? []), ...(m.ccRecipients ?? [])]).some(
      (p) => p.email.toLowerCase() === me,
    );
    // Thread-wide edits must not drag sent copies and drafts into the inbox or a folder.
    const fixed = m.isDraft || (mine && !received);
    const folder = add.find((l) => l.startsWith('folder:'));
    let destination: string | undefined;
    if (add.includes('TRASH')) destination = at === 'TRASH' ? undefined : 'deleteditems';
    else if (fixed) {
      if (at === 'TRASH' && remove.includes('TRASH'))
        destination = m.isDraft ? 'drafts' : 'sentitems';
    } else if (add.includes('SPAM')) destination = at === 'SPAM' ? undefined : 'junkemail';
    else if (folder) destination = at === folder ? undefined : folder.slice(7);
    else if (add.includes('INBOX')) destination = at === 'INBOX' ? undefined : 'inbox';
    else if (at && remove.includes(at) && !['SENT', 'DRAFT'].includes(at))
      destination = 'archive';

    const patch: Record<string, unknown> = {};
    if (remove.includes('UNREAD')) patch.isRead = true;
    else if (add.includes('UNREAD') && !fixed) patch.isRead = false;
    if (add.includes('STARRED')) patch.flag = { flagStatus: 'flagged' };
    else if (remove.includes('STARRED')) patch.flag = { flagStatus: 'notFlagged' };
    if (add.includes('IMPORTANT')) patch.inferenceClassification = 'focused';
    else if (remove.includes('IMPORTANT')) patch.inferenceClassification = 'other';
    const before = m.categories ?? [];
    const names = (labels: string[]) =>
      labels.filter((l) => l.startsWith('category:')).map((l) => l.slice(9));
    const dropped = names(remove);
    const after = [
      ...new Set([...before.filter((c) => !dropped.includes(c)), ...names(add)]),
    ];
    if (after.join('\0') !== before.join('\0')) patch.categories = after;
    return { patch, destination };
  }
  private async run(calls: Call[]) {
    for (const result of await this.batch<unknown>(calls))
      // The message may have been purged elsewhere since the action was queued.
      if (result instanceof Fault && result.statusCode !== 404) throw result;
  }
  private async createLabel(name: string, kind: 'folder' | 'category') {
    const labels = await this.labels();
    const find = (list: Label[]) =>
      list.find((l) => l.kind === kind && l.name.toLowerCase() === name.toLowerCase());
    const existing = find(labels);
    if (existing) return existing;
    if (kind === 'category') {
      await this.mutate('/me/outlook/masterCategories', 'POST', {
        displayName: name,
        color: 'none',
      });
      return this.category(name);
    }
    let parent: Label | undefined,
      path = '';
    for (const part of name.split('/').filter(Boolean)) {
      path += (path ? '/' : '') + part;
      const hit = labels.find(
        (l) => l.kind === 'folder' && l.name.toLowerCase() === path.toLowerCase(),
      );
      if (hit) {
        parent = hit;
        continue;
      }
      const made: GraphFolder = await this.mutate<GraphFolder>(
        parent
          ? `/me/mailFolders/${e(parent.id.slice(7))}/childFolders`
          : '/me/mailFolders',
        'POST',
        { displayName: part },
      );
      parent = {
        id: 'folder:' + made.id,
        accountId: this.account.id,
        name: path,
        type: 'user',
        kind: 'folder',
        parentId: parent?.id ?? null,
      };
    }
    this.known = undefined;
    if (!parent) throw new Fault(400, 'Invalid folder name');
    return parent;
  }
  async replay(m: Modifier, ctx: ReplayContext): Promise<ReplayResult> {
    if (
      (m.type === 'remind' && !m.archive) ||
      (m.type === 'sendDraft' && m.sendAt)
    )
      return {};
    switch (m.type) {
      case 'createLabel':
        return { label: await this.createLabel(m.name, m.kind ?? 'category') };
      case 'discardDraft': {
        const id = ctx.draft?.providerDraftId;
        // Never delete by a stale id that has since become a sent message.
        if (id && (await this.lookup(id))?.isDraft)
          await this.run([{ method: 'DELETE', url: '/me/messages/' + e(id) }]);
        return {};
      }
      case 'saveDraft': {
        const found = await this.existing(ctx);
        if (found && !found.isDraft)
          throw new Fault(409, 'This draft was already sent');
        const saved = await this.writeDraft(m.draft, ctx, found?.id);
        return {
          providerDraftId: saved.id,
          message: { id: saved.id, threadId: saved.conversationId },
        };
      }
      case 'sendDraft': {
        if (!ctx.draft) throw new Fault(409, 'Draft unavailable');
        const found = await this.existing(ctx);
        // The immutable id follows the draft into Sent Items, so this is proof of delivery.
        if (found && !found.isDraft) return {};
        if (!found && ctx.retry && ctx.draft.providerDraftId)
          throw new Fault(
            409,
            'Delivery could not be confirmed. Check Sent before trying again.',
          );
        const saved = await this.writeDraft(ctx.draft, ctx, found?.id);
        await this.mutate(`/me/messages/${e(saved.id)}/send`, 'POST');
        return {};
      }
      case 'unsubscribe': {
        const action = await unsubscribe(this.account, ctx);
        if ('result' in action) return action.result;
        const { mail } = action;
        await this.mutate('/me/sendMail', 'POST', {
          message: {
            subject: mail.subject,
            body: { contentType: 'text', content: mail.bodyHtml },
            toRecipients: recipients(mail.to),
          },
        });
        return {};
      }
    }
    const [add, remove] = labelChange(m);
    if (m.type !== 'deleteForever' && !add.length && !remove.length) return {};
    let messages: GraphMessage[];
    if ('messageIds' in m) {
      const found = await this.batch<GraphMessage>(
        m.messageIds.map((id) => ({
          url: `/me/messages/${e(id)}?$select=${stateFields}`,
        })),
      );
      messages = found.flatMap((item) => {
        if (!(item instanceof Fault)) return [item];
        if (item.statusCode === 404) return [];
        throw item;
      });
    } else
      messages = (await this.conversations(m.threadIds, stateFields)).flat();
    const url = (id: string) => '/me/messages/' + e(id);
    if (m.type === 'deleteForever') {
      await this.run(
        messages.map(({ id }) => ({
          method: 'POST',
          url: url(id) + '/permanentDelete',
          body: {},
        })),
      );
      return {};
    }
    const folders = await this.folders();
    const plans = messages.map((item) => ({
      id: item.id,
      ...this.plan(item, folders, add, remove),
    }));
    await this.run(
      plans
        .filter((p) => Object.keys(p.patch).length)
        .map((p) => ({ method: 'PATCH', url: url(p.id), body: p.patch })),
    );
    await this.run(
      plans
        .filter((p) => p.destination)
        .map((p) => ({
          method: 'POST',
          url: url(p.id) + '/move',
          body: { destinationId: p.destination },
        })),
    );
    return {};
  }
}
