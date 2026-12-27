import { createServer, type IncomingMessage } from 'node:http';
import type { AddressInfo } from 'node:net';

/**
 * A stateful stand-in for the parts of Microsoft Graph and Entra that outlook.ts uses, written from
 * the public reference. It refuses requests that break a documented rule, so tests catch those too.
 */
export interface FakeMessage {
  id: string;
  conversationId: string;
  parentFolderId: string;
  subject: string;
  isRead: boolean;
  isDraft: boolean;
  categories: string[];
  flag: { flagStatus: string };
  inferenceClassification: string;
  from?: { emailAddress: { address: string; name?: string } };
  toRecipients: { emailAddress: { address: string } }[];
  ccRecipients: { emailAddress: { address: string } }[];
  bccRecipients: { emailAddress: { address: string } }[];
  body: { contentType: string; content: string };
  receivedDateTime: string;
  internetMessageId: string;
  internetMessageHeaders: { name: string; value: string }[];
  key?: string;
  attachments: {
    '@odata.type': string;
    id: string;
    name: string;
    contentType: string;
    contentId?: string;
    isInline: boolean;
    size: number;
    bytes: Buffer;
  }[];
}
interface Folder {
  id: string;
  displayName: string;
  parent?: string;
  log: { id: string; removed?: boolean }[];
}
type Reply = { status: number; body?: unknown; headers?: Record<string, string> };
const wellKnown: Record<string, string> = {
  inbox: 'F-inbox',
  sentitems: 'F-sent',
  drafts: 'F-drafts',
  deleteditems: 'F-deleted',
  junkemail: 'F-junk',
  archive: 'F-archive',
};
const error = (status: number, code = 'Error'): Reply => ({ status, body: { error: { code } } });

export async function graphFake(email: string) {
  let next = 1,
    url = '';
  const messages = new Map<string, FakeMessage>();
  const folders = new Map<string, Folder>();
  const categories = ['Travel'];
  const uploads = new Map<string, { message: string; item: FakeMessage['attachments'][number]; parts: Buffer[] }>();
  const calls: string[] = [];
  /** Consulted before each call; return a reply to inject a fault. */
  const hooks: { intercept?: (method: string, path: string) => Reply | 'drop' | undefined } = {};
  const settings: Record<string, unknown> = { status: 'disabled' };
  const delivered: FakeMessage[] = [];
  for (const [name, id] of Object.entries(wellKnown)) folders.set(id, { id, displayName: name, log: [] });

  const touch = (m: FakeMessage) => folders.get(m.parentFolderId)!.log.push({ id: m.id });
  const move = (m: FakeMessage, to: string) => {
    folders.get(m.parentFolderId)!.log.push({ id: m.id, removed: true });
    m.parentFolderId = to;
    touch(m);
  };
  const remove = (m: FakeMessage) => {
    folders.get(m.parentFolderId)!.log.push({ id: m.id, removed: true });
    messages.delete(m.id);
  };
  const add = (patch: Partial<FakeMessage> = {}) => {
    const id = 'M' + next++;
    const m: FakeMessage = {
      id,
      conversationId: 'C-' + id,
      parentFolderId: 'F-inbox',
      subject: 'Subject ' + id,
      isRead: false,
      isDraft: false,
      categories: [],
      flag: { flagStatus: 'notFlagged' },
      inferenceClassification: 'focused',
      from: { emailAddress: { address: 'ada@example.org', name: 'Ada' } },
      toRecipients: [{ emailAddress: { address: email } }],
      ccRecipients: [],
      bccRecipients: [],
      body: { contentType: 'html', content: '<p>Hello</p>' },
      receivedDateTime: new Date(Date.UTC(2026, 4, 1) + next * 60000).toISOString(),
      internetMessageId: `<${id}@example.org>`,
      internetMessageHeaders: [],
      attachments: [],
      ...patch,
    };
    messages.set(id, m);
    touch(m);
    return m;
  };
  const folder = (displayName: string, parent?: string) => {
    const id = 'F-' + next++;
    folders.set(id, { id, displayName, parent, log: [] });
    return id;
  };
  const view = (m: FakeMessage) => {
    const { key: _key, attachments, ...rest } = m;
    return {
      ...rest,
      changeKey: 'v',
      sentDateTime: m.receivedDateTime,
      lastModifiedDateTime: m.receivedDateTime,
      bodyPreview: m.body.content.replace(/<[^>]+>/g, ''),
      hasAttachments: attachments.some((a) => !a.isInline),
    };
  };
  const folderView = (f: Folder) => ({
    id: f.id,
    displayName: f.displayName,
    childFolderCount: [...folders.values()].filter((c) => c.parent === f.id).length,
  });

  function call(method: string, target: string, body: any, headers: Record<string, string>): Reply {
    const u = new URL(target, 'http://graph');
    const path = decodeURIComponent(u.pathname),
      q = u.searchParams;
    calls.push(method + ' ' + path);
    const injected = hooks.intercept?.(method, path);
    if (injected && injected !== 'drop') return injected;
    if (path.startsWith('/me/messages') || path.startsWith('/me/mailFolders'))
      if (!/IdType="ImmutableId"/.test(headers.prefer ?? '')) return error(400, 'MissingImmutableId');
    let hit: RegExpExecArray | null;
    if (path === '/me') return { status: 200, body: { displayName: 'Me', mail: email, userPrincipalName: 'x@tenant' } };
    if (path === '/me/outlook/masterCategories') {
      if (method === 'POST') categories.push(body.displayName);
      return { status: 200, body: { value: categories.map((displayName) => ({ displayName })) } };
    }
    if (path === '/me/contacts')
      return {
        status: 200,
        body: { value: [{ displayName: 'Grace', companyName: 'Navy', emailAddresses: [{ address: 'grace@example.org' }] }] },
      };
    if (path === '/me/mailboxSettings') {
      if (method === 'PATCH') Object.assign(settings, body.automaticRepliesSetting);
      return { status: 200, body: { automaticRepliesSetting: settings } };
    }
    if (path === '/me/sendMail') {
      delivered.push(body.message);
      return { status: 202 };
    }
    if ((hit = /^\/me\/mailFolders\/([^/]+)\/messages\/delta$/.exec(path))) {
      const f = folders.get(hit[1]!);
      if (!f) return error(404);
      const token = q.get('$deltatoken'),
        size = Number(/maxpagesize=(\d+)/.exec(headers.prefer ?? '')?.[1] ?? 10),
        skip = Number(q.get('$skiptoken') ?? 0);
      const link = (name: string, value: number, since?: string | null) =>
        `${url}/me/mailFolders/${f.id}/messages/delta?${new URLSearchParams({ [name]: String(value), ...(since ? { since } : {}) })}`;
      if (token || q.get('since')) {
        if (token === 'expired') return error(410, 'SyncStateNotFound');
        const latest = new Map(f.log.slice(Number(token)).map((e) => [e.id, e]));
        return {
          status: 200,
          body: {
            value: [...latest.values()].map((e) =>
              e.removed || !messages.has(e.id)
                ? { id: e.id, '@removed': { reason: 'deleted' } }
                : view(messages.get(e.id)!),
            ),
            '@odata.deltaLink': link('$deltatoken', f.log.length),
          },
        };
      }
      const all = [...messages.values()]
        .filter((m) => m.parentFolderId === f.id)
        .sort((l, r) => r.receivedDateTime.localeCompare(l.receivedDateTime));
      const value = all.slice(skip, skip + size).map((m) => ({ id: m.id, conversationId: m.conversationId }));
      return {
        status: 200,
        body: {
          value,
          ...(skip + size < all.length
            ? { '@odata.nextLink': link('$skiptoken', skip + size) }
            : { '@odata.deltaLink': link('$deltatoken', f.log.length) }),
        },
      };
    }
    if ((hit = /^\/me\/mailFolders(?:\/([^/]+)(\/childFolders)?)?$/.exec(path))) {
      const id = hit[1] && (wellKnown[hit[1]] ?? hit[1]);
      if (id && !folders.has(id)) return error(404);
      if (method === 'POST') return { status: 201, body: folderView(folders.get(folder(body.displayName, id))!) };
      if (method === 'PATCH') folders.get(id!)!.displayName = body.displayName;
      if (id && !hit[2]) return { status: 200, body: folderView(folders.get(id)!) };
      return { status: 200, body: { value: [...folders.values()].filter((f) => f.parent === (id || undefined)).map(folderView) } };
    }
    const apply = (m: FakeMessage) => {
      const { singleValueExtendedProperties: props, ...rest } = body;
      Object.assign(m, rest);
      if (props) m.key = props[0].value;
      touch(m);
      return view(m);
    };
    if (path === '/me/messages') {
      if (method === 'POST') {
        const m = add({ isDraft: true, isRead: true, parentFolderId: 'F-drafts', toRecipients: [], from: { emailAddress: { address: email } } });
        return { status: 201, body: apply(m) };
      }
      const filter = q.get('$filter') ?? '',
        search = q.get('$search');
      const conversation = /^conversationId eq '(.*)'$/.exec(filter)?.[1]?.replaceAll("''", "'"),
        key = /ep\/value eq '(.*)'\)$/.exec(filter)?.[1];
      let list = [...messages.values()];
      if (conversation) list = list.filter((m) => m.conversationId === conversation);
      else if (key) list = list.filter((m) => m.key === key);
      else if (search) {
        const word = /\\"(.*?)\\"/.exec(search)?.[1];
        list = list.filter((m) => word && m.body.content.includes(word));
      } else return error(400, 'UnsupportedQuery');
      return { status: 200, body: { value: list.map(view) } };
    }
    if ((hit = /^\/me\/messages\/([^/]+)(\/.*)?$/.exec(path))) {
      const m = messages.get(hit[1]!),
        action = hit[2];
      if (!m) return error(404, 'ErrorItemNotFound');
      if (!action) {
        if (method === 'DELETE') move(m, 'F-deleted');
        if (method === 'PATCH') {
          const draftOnly = ['subject', 'body', 'toRecipients', 'ccRecipients', 'bccRecipients', 'singleValueExtendedProperties'];
          if (!m.isDraft && draftOnly.some((k) => k in body)) return error(400, 'ErrorInvalidPropertySet');
          apply(m);
        }
        return { status: method === 'DELETE' ? 204 : 200, body: view(m) };
      }
      if (action === '/move') {
        const to = wellKnown[body.destinationId] ?? body.destinationId;
        if (!folders.has(to)) return error(404);
        move(m, to);
        return { status: 201, body: view(m) };
      }
      if (action === '/permanentDelete') {
        remove(m);
        return { status: 204 };
      }
      if (action === '/createReply') {
        const reply = add({
          conversationId: m.conversationId,
          isDraft: true,
          isRead: true,
          parentFolderId: 'F-drafts',
          subject: 'RE: ' + m.subject,
          from: { emailAddress: { address: email } },
          internetMessageHeaders: [{ name: 'In-Reply-To', value: m.internetMessageId }],
        });
        return { status: 201, body: view(reply) };
      }
      if (action === '/send') {
        if (!m.isDraft) return error(400, 'ErrorItemNotSavable');
        m.isDraft = false;
        delivered.push(structuredClone(m));
        move(m, 'F-sent');
        return { status: 202 };
      }
      if (action === '/attachments/createUploadSession') {
        const id = 'U' + next++;
        const { attachmentType: _type, ...item } = body.AttachmentItem;
        uploads.set(id, {
          message: m.id,
          item: { '@odata.type': '#microsoft.graph.fileAttachment', id: 'A' + next++, bytes: Buffer.alloc(0), ...item },
          parts: [],
        });
        return { status: 201, body: { uploadUrl: `${url.replace('/v1.0', '')}/upload/${id}` } };
      }
      if (action === '/attachments') {
        if (method === 'POST') {
          const bytes = Buffer.from(body.contentBytes, 'base64');
          if (bytes.length >= 3 * 1024 * 1024) return error(413, 'ErrorMessageSizeExceeded');
          m.attachments.push({ ...body, id: 'A' + next++, size: bytes.length, bytes });
          return { status: 201, body: {} };
        }
        return { status: 200, body: { value: m.attachments.map(({ bytes: _bytes, ...a }) => a) } };
      }
      if ((hit = /^\/attachments\/([^/]+)(\/\$value)?$/.exec(action))) {
        const a = m.attachments.find((x) => x.id === hit![1]);
        if (!a) return error(404);
        if (method === 'DELETE') {
          m.attachments.splice(m.attachments.indexOf(a), 1);
          return { status: 204 };
        }
        return { status: 200, body: a.bytes };
      }
    }
    return error(501, 'Unhandled ' + method + ' ' + path);
  }

  const read = async (req: IncomingMessage) => {
    const chunks: Buffer[] = [];
    for await (const c of req) chunks.push(c as Buffer);
    return Buffer.concat(chunks);
  };
  const server = createServer(async (req, res) => {
    const raw = await read(req),
      path = req.url!;
    const send = (r: Reply) => {
      const binary = Buffer.isBuffer(r.body);
      res.writeHead(r.status, { 'Content-Type': binary ? 'application/octet-stream' : 'application/json', ...r.headers });
      res.end(r.body === undefined ? undefined : binary ? r.body : JSON.stringify(r.body));
    };
    if (path.endsWith('/oauth2/v2.0/token')) {
      const form = Object.fromEntries(new URLSearchParams(raw.toString()));
      calls.push('TOKEN ' + form.grant_type);
      // A public client that presents a secret is refused.
      if (form.client_secret || form.client_id !== 'app') return send(error(401));
      if (form.grant_type === 'authorization_code' && !form.code_verifier) return send(error(400));
      return send({ status: 200, body: { access_token: 'access', refresh_token: 'refresh' + next++, expires_in: 3600 } });
    }
    if (path.startsWith('/upload/')) {
      const session = uploads.get(path.slice(8))!;
      if (req.headers.authorization || raw.length > 4 * 1024 * 1024) return send(error(401));
      const [, start, , total] = /bytes (\d+)-(\d+)\/(\d+)/.exec(req.headers['content-range']!)!;
      if (Number(start) !== session.parts.reduce((n, p) => n + p.length, 0)) return send(error(416));
      session.parts.push(raw);
      const bytes = Buffer.concat(session.parts);
      if (bytes.length === Number(total))
        messages.get(session.message)!.attachments.push({ ...session.item, size: bytes.length, bytes });
      return send({ status: 200, body: {} });
    }
    if (req.headers.authorization !== 'Bearer access') return send(error(401));
    const target = path.replace('/v1.0', '');
    const headers = req.headers as Record<string, string>;
    const body = raw.length ? JSON.parse(raw.toString()) : undefined;
    if (target === '/$batch') {
      if (body.requests.length > 20) return send(error(400, 'TooManyRequests'));
      return send({
        status: 200,
        body: {
          // Graph does not promise to answer in order.
          responses: body.requests
            .map((r: any) => ({
              id: r.id,
              ...call(
                r.method,
                r.url,
                r.body,
                Object.fromEntries(Object.entries(r.headers ?? {}).map(([k, v]) => [k.toLowerCase(), String(v)])),
              ),
            }))
            .reverse(),
        },
      });
    }
    const result = call(req.method!, target, body, headers);
    // Simulate a lost response: the action happened but the client never hears.
    if (hooks.intercept?.(req.method! + ' done', decodeURIComponent(target.split('?')[0]!)) === 'drop')
      return void req.socket.destroy();
    send(result);
  });
  await new Promise<void>((r) => server.listen(0, '127.0.0.1', r));
  const origin = 'http://127.0.0.1:' + (server.address() as AddressInfo).port;
  url = origin + '/v1.0';
  return {
    url, origin, messages, folders, categories, calls, hooks, delivered, settings, add, folder, move, remove, touch,
    close: () => {
      server.closeAllConnections();
      return new Promise<void>((r) => server.close(() => r()));
    },
  };
}
