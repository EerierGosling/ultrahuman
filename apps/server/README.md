# Ultrahuman local sync service

Run from the monorepo root with Node 22.22 or later. Use the integrated workspace containing both `apps/server` and the test dependency `packages/gmail-mock`.

```sh
npm install
npm run dev -w @ultrahuman/server
curl http://127.0.0.1:7777/api/health
curl http://127.0.0.1:7777/api/accounts
```

An empty installation returns `{"ok":true}` and `[]`. It can run without Google credentials until you connect an account. For compiled operation use `npm run build -w @ultrahuman/server`, then `npm start -w @ultrahuman/server`.

## Connect a real Google account

1. Create or select a Google Cloud project. Enable the Gmail, People and Calendar APIs.
2. Configure the OAuth consent screen (Google Auth Platform branding and audience). For a personal Gmail account choose an external audience, keep the app in testing during development and add the mailbox address as a test user. Add the Gmail full-mail scope, user information email/profile, Contacts read-only, Other Contacts read-only, Gmail settings basic and Calendar under Data Access. Existing accounts must reconnect to grant the additional settings and Calendar permissions.
3. Create an OAuth client with application type **Desktop app**. Copy its client ID and secret into `apps/server/.env` using [.env.example](.env.example). The service also reads a root `.env`. Process environment takes precedence. Desktop clients use the loopback callback on the configured service port. [Google installed-app OAuth guide](https://developers.google.com/identity/protocols/oauth2/native-app)
4. Start the service, run the command below and open the returned `url` in your system browser. Google redirects to the service after consent. Repeat to add another mailbox. Reconnecting the same address retains its local account ID.

```sh
curl -X POST http://127.0.0.1:7777/api/accounts/google/start
```

## Connect an Outlook or Microsoft 365 account

1. In the [Microsoft Entra admin center](https://entra.microsoft.com), open App registrations and create a registration. For Outlook.com as well as work or school mailboxes, choose accounts in any organizational directory and personal Microsoft accounts.
2. Under Authentication, add the **Mobile and desktop applications** platform with the redirect URI `http://localhost/oauth2/callback`. Microsoft ignores the port for `localhost`, so this works with any `ULTRAHUMAN_PORT`. Do not add a Web platform or a client secret; sign-in uses PKCE.
3. Under API permissions, add these delegated Microsoft Graph permissions: `offline_access`, `openid`, `email`, `profile`, `User.Read`, `Mail.ReadWrite`, `Mail.Send`, `MailboxSettings.ReadWrite`, `Contacts.Read`. A work or school tenant may require an administrator to approve them.
4. Put the application (client) ID in `apps/server/.env` as `MICROSOFT_CLIENT_ID`. For a single-tenant registration also set `MICROSOFT_TENANT` to the tenant ID.
5. Restart the service and choose **Sign in with Microsoft**, or `POST /api/accounts/microsoft/start` and open the returned `url`.

Folders and categories both appear as labels. Applying a folder moves the conversation and applying a category tags it. Done moves mail to Archive. Focused and Other map to Important and Other.

## Connect a Migadu mailbox

Choose **Sign in with Migadu** and enter the full email address and the mailbox password. The service signs in to `imap.migadu.com:993` and `smtp.migadu.com:465` over TLS and saves the account only if both succeed. There is nothing to configure in `.env`.

IMAP needs the password on every connection, so it is stored in the account's token file (mode 0600, not encrypted), like the OAuth refresh tokens. Folders appear as labels and Done moves mail to the Archive folder. If the connection drops after a message was handed over, the send fails with "Delivery could not be confirmed" instead of retrying, because a retry could deliver it twice. Check Sent or ask the recipient before sending again.

## Provider differences

| | Gmail | Outlook | Migadu |
| --- | --- | --- | --- |
| Calendar | Yes | No | No |
| Send-as aliases | Yes | Primary address only | Primary address only |
| Automatic reply | Yes | Yes, without a subject | No, set it in Migadu |

## Storage and ports

The server binds to IPv4 loopback. By default it stores mail, attachments and tokens under `~/.ultrahuman/`. Use `ULTRAHUMAN_DATA_DIR` for a separate profile, `ULTRAHUMAN_PORT` to change port 7777, and `ULTRAHUMAN_POLL_MS` to change the 30-second incremental poll. The data directory contains private mail. Token files use mode 0600. A second running service cannot open the same profile.

## Local demo with the Gmail emulator

In two terminals at the integrated repo root, run one command in each.

```sh
npm run dev -w @ultrahuman/gmail-mock
```

```sh
npm run dev:mock -w @ultrahuman/server
```

The mock listens on 7788. The server uses mock credentials and a separate default profile at `~/.ultrahuman-demo/`. Run the following once for a fresh demo profile. It passes the service's one-time OAuth state through its normal callback.

```sh
node --input-type=module <<'JS'
const service = 'http://127.0.0.1:7777'
const start = await fetch(service + '/api/accounts/google/start', {method: 'POST'})
const {url} = await start.json()
const callback = new URL('/oauth2/callback', service)
callback.searchParams.set('state', new URL(url).searchParams.get('state'))
callback.searchParams.set('code', 'demo-code')
console.log(await (await fetch(callback)).text())
JS
```

Fetch `/api/accounts`, then `/api/<account-id>/lists/inbox` to inspect the seeded mailbox as backfill progresses. The server accepts `GOOGLE_API_ORIGIN_OVERRIDE` for a single replacement origin, preserving each endpoint path. Individual Gmail, batch, People, auth, token and userinfo settings are listed in [.env.example](.env.example).

## Verification

```sh
npm run typecheck -w @ultrahuman/server
npm test -w @ultrahuman/server
npm run build -w @ultrahuman/server
```

The default tests use temporary directories, a deterministic Gmail HTTP emulator, a Microsoft Graph fake written from the public reference (`test/graph-fake.ts`), local IMAP and SMTP servers, and fake providers for fault injection. For the opt-in live smoke test, export Google credentials and `ULTRAHUMAN_DATA_DIR` for a profile already connected to Google, then run `ULTRAHUMAN_E2E=1 npm test -w @ultrahuman/server`. Select an account with `ULTRAHUMAN_ACCOUNT`. The live test reads profile, labels and metadata and may refresh the local token.

See [API.md](API.md) for calls and events, and [HANDOFF.md](HANDOFF.md) for integration details.
