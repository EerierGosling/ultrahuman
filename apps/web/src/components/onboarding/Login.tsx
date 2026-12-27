import { Key } from '@ultrahuman/ui'
import '../settings/settings.css'
import { MailWordmark } from '../settings/SettingsGlyph'
import { useEffect, useRef, useState } from 'react'
import type { Account } from '@ultrahuman/core'
import { ApiError } from '../../data/api/client'
import { useRuntime, useAccounts } from '../../data/hooks'
import { native } from '../settings/theme'
import { settings, palette, useSettings } from '../settings/store'
import { endpoints } from '../../data/api/endpoints'
type Flow = {
  /** The outgoing server could not be reached, but the account can still receive. */
  offerReceiving?: boolean
  phase: 'idle' | 'starting' | 'waiting' | 'error'
  url?: string
  message?: string
}
type OAuthProvider = 'google' | 'microsoft'
/** The service answers failures as {error}; show that sentence rather than the JSON around it. */
function reason(error: unknown) {
  if (error instanceof ApiError)
    try {
      const { error: text } = JSON.parse(error.message)
      if (typeof text === 'string') return text
    } catch {
      // Not a structured failure.
    }
  return error instanceof Error
    ? error.message
    : 'Sorry, something went wrong! Please try again later.'
}
interface MailServer {
  host: string
  port: number
  security: 'tls' | 'starttls'
}
const ports = {
  imap: { tls: '993', starttls: '143' },
  smtp: { tls: '465', starttls: '587' },
}
const field = (form: HTMLFormElement, name: string) =>
  form.elements.namedItem(name) as HTMLInputElement
const text = (form: FormData, name: string) =>
  String(form.get(name) ?? '').trim() || undefined
const server = (form: FormData, kind: 'imap' | 'smtp') => {
  const host = text(form, kind + 'Host')
  return (
    host && {
      host,
      port: Number(form.get(kind + 'Port')),
      security: String(form.get(kind + 'Security')),
    }
  )
}
function ServerFields({ kind, label }: { kind: 'imap' | 'smtp'; label: string }) {
  return (
    <div className="MailboxForm-server">
      <label>
        {label} server
        <input
          name={kind + 'Host'}
          placeholder={kind + '.example.com'}
          required={kind === 'imap'}
          autoCapitalize="none"
          spellCheck={false}
        />
      </label>
      <label>
        Port
        <input
          name={kind + 'Port'}
          aria-label={label + ' port'}
          type="number"
          min={1}
          max={65535}
          defaultValue={ports[kind].tls}
          required
        />
      </label>
      <label>
        Security
        <select
          name={kind + 'Security'}
          aria-label={label + ' security'}
          defaultValue="tls"
          onChange={(e) => {
            const port = field(e.currentTarget.form!, kind + 'Port')
            if (Object.values(ports[kind]).includes(port.value))
              port.value = ports[kind][e.currentTarget.value as 'tls' | 'starttls']
          }}
        >
          <option value="tls">TLS</option>
          <option value="starttls">STARTTLS</option>
        </select>
      </label>
    </div>
  )
}
type Props = { onConnected: (account: Account) => void }
export function AuthButtons({
  onConnected,
  login = false,
}: { login?: boolean } & Props) {
  const rt = useRuntime(),
    seq = useRef(0),
    [flow, set] = useState<Flow>({ phase: 'idle' })
  const [known, setKnown] = useState<string[]>([])
  const [restore, offerRestore] = useState<Account[]>([])
  const [mailbox, setMailbox] = useState(false)
  const mailboxForm = useRef<HTMLFormElement>(null)
  const done = useRef(onConnected)
  done.current = onConnected
  function cancel() {
    seq.current++
    set({ phase: 'idle' })
    void native()?.setPendingAuthProvider(null).catch(console.error)
  }
  useEffect(
    () => () => {
      seq.current++
      void native()?.setPendingAuthProvider(null).catch(console.error)
    },
    [],
  )
  useEffect(() => {
    if (flow.phase !== 'waiting' && flow.phase !== 'starting') return
    const token = seq.current
    function check() {
      const account = settings
        .visibleAccounts(rt.accounts.getState().items)
        .find((a) => !known.includes(a.id))
      if (account && seq.current === token) {
        cancel()
        done.current(account)
      }
    }
    check()
    const off = rt.accounts.subscribe(check)
    const changed = rt.bus.subscribe(async (event) => {
      if (event.type !== 'accounts.changed') return
      await rt.loadAccounts()
      if (seq.current !== token || rt.accounts.getState().error) return
      const items = rt.accounts.getState().items
      const added = items.find((a) => !known.includes(a.id))
      if (added) {
        settings.reconnect(added.id)
        cancel()
        done.current(added)
      } else {
        const hidden = items.filter((a) =>
          settings.snapshot().disconnected.includes(a.id),
        )
        cancel()
        offerRestore(hidden)
        set({
          phase: 'error',
          message: hidden.length
            ? 'Choose a locally removed account to show again.'
            : 'This account is already connected.',
        })
      }
    })
    const refresh = () => {
      void rt.loadAccounts()
    }
    window.addEventListener('focus', refresh)
    const timer = setTimeout(() => {
      cancel()
      set({
        phase: 'error',
        message: 'Sorry, this login attempt has expired. Please try again.',
      })
    }, 600000)
    return () => {
      window.removeEventListener('focus', refresh)
      clearTimeout(timer)
      off()
      changed()
    }
  }, [flow.phase, known, rt])
  async function open(url: string, reserved?: Window | null) {
    const parsed = new URL(url)
    if (
      parsed.protocol !== 'https:' &&
      !(
        parsed.protocol === 'http:' &&
        ['localhost', '127.0.0.1'].includes(parsed.hostname)
      )
    )
      throw Error('Invalid sign-in URL')
    if (native()) await native()!.openExternal(url)
    else {
      const popup =
        reserved === undefined ? window.open('about:blank', '_blank') : reserved
      if (!popup) throw Error('Allow pop-ups to open the sign-in page.')
      popup.opener = null
      popup.location.href = url
    }
  }
  function begin() {
    offerRestore([])
    setKnown(rt.accounts.getState().items.map((a) => a.id))
    set({ phase: 'starting' })
    return ++seq.current
  }
  async function connectMailbox(form: FormData) {
    const token = begin()
    try {
      // Completion arrives through accounts.changed, exactly as it does for OAuth.
      const smtp = server(form, 'smtp')
      await rt.api.post(endpoints.imap, {
        email: text(form, 'email'),
        password: String(form.get('password')),
        name: text(form, 'name'),
        username: text(form, 'username'),
        imap: server(form, 'imap'),
        smtp: smtp && {
          ...smtp,
          username: text(form, 'smtpUsername'),
          password: String(form.get('smtpPassword')) || undefined,
        },
        // Outlast the service's own limits so it can say which server failed.
      }, 45_000)
      if (seq.current === token) await rt.loadAccounts()
    } catch (e) {
      if (seq.current !== token) return
      cancel()
      const blocked =
        e instanceof ApiError && e.message.includes('"smtp_unreachable"')
      set({
        phase: 'error',
        offerReceiving: blocked,
        message: blocked
          ? `This server can't reach ${text(form, 'smtpHost')}. Its hosting provider may block outgoing mail ports. You can still connect to receive mail.`
          : reason(e),
      })
    }
  }
  /** Fill in the servers this domain publishes, without touching anything already typed. */
  async function detect(form: HTMLFormElement) {
    const email = field(form, 'email')
    if (!email.value || !email.checkValidity() || field(form, 'imapHost').value)
      return
    const found = await rt.api
      .get<Record<'imap' | 'smtp', MailServer | undefined>>(
        endpoints.imapServers(email.value.trim()),
      )
      .catch(() => undefined)
    if (!found?.imap || field(form, 'imapHost').value) return
    for (const kind of ['imap', 'smtp'] as const) {
      const value = found[kind]
      if (!value || field(form, kind + 'Host').value) continue
      field(form, kind + 'Host').value = value.host
      field(form, kind + 'Port').value = String(value.port)
      field(form, kind + 'Security').value = value.security
    }
  }
  async function start(provider: OAuthProvider) {
    const token = begin()
    const reserved = native() ? undefined : window.open('about:blank', '_blank')
    if (reserved) reserved.opener = null
    try {
      await native()?.setPendingAuthProvider(provider)
      const { url } = await rt.api.post<{ url: string }>(
        provider === 'microsoft'
          ? endpoints.microsoftStart
          : endpoints.oauthStart,
        undefined,
      )
      if (seq.current !== token) {
        reserved?.close()
        return
      }
      set({ phase: 'waiting', url })
      try {
        await open(url, reserved)
      } catch (error) {
        if (seq.current === token)
          set({ phase: 'waiting', url, message: String(error) })
      }
    } catch (e) {
      reserved?.close()
      if (seq.current === token) {
        cancel()
        set({
          phase: 'error',
          message: reason(e),
        })
      }
    }
  }
  const pending = flow.phase === 'waiting' || flow.phase === 'starting'
  const cls = login ? 'LogIn-button' : 'AddAccountOverlay-provider-link'
  return (
    <>
      <div
        className={login ? 'LogIn-providers' : 'AddAccountOverlay-providers'}
      >
        {!pending ? (
          <>
            <button className={cls} onClick={() => start('google')}>
              Sign in with Google
            </button>
            <button className={cls} onClick={() => start('microsoft')}>
              Sign in with Microsoft
            </button>
            <button
              className={cls}
              aria-expanded={mailbox}
              onClick={() => setMailbox(!mailbox)}
            >
              Sign in with IMAP
            </button>
          </>
        ) : (
          <>
            {flow.url && (
              <button
                className={cls}
                onClick={() =>
                  open(flow.url!).catch((e) =>
                    set({ ...flow, message: String(e) }),
                  )
                }
              >
                Open browser again
              </button>
            )}
            <button onClick={cancel}>Cancel</button>
          </>
        )}
      </div>
      {mailbox && (
        // Stay mounted while connecting so a rejected password does not clear the form.
        <form
          ref={mailboxForm}
          className="MailboxForm"
          hidden={pending}
          onSubmit={(e) => {
            e.preventDefault()
            void connectMailbox(new FormData(e.currentTarget))
          }}
        >
          <label>
            Email address
            <input
              name="email"
              type="email"
              autoComplete="username"
              required
              autoFocus
              onBlur={(e) => void detect(e.currentTarget.form!)}
            />
          </label>
          <label>
            Password
            <input name="password" type="password" autoComplete="current-password" required />
          </label>
          <label>
            Your name (optional)
            <input name="name" autoComplete="name" />
          </label>
          <ServerFields kind="imap" label="Incoming (IMAP)" />
          <ServerFields kind="smtp" label="Outgoing (SMTP)" />
          <p>Leave the outgoing server blank to only receive mail.</p>
          <details>
            <summary>Different usernames or passwords</summary>
            <label>
              Username, if it is not your email address
              <input name="username" autoCapitalize="none" spellCheck={false} />
            </label>
            <label>
              Outgoing username
              <input name="smtpUsername" autoCapitalize="none" spellCheck={false} />
            </label>
            <label>
              Outgoing password
              <input name="smtpPassword" type="password" autoComplete="off" />
            </label>
          </details>
          <button type="submit" className="isPrimary">
            Connect
          </button>
        </form>
      )}
      <p
        role={flow.phase === 'error' ? 'alert' : 'status'}
        className="AddAccountOverlay-message"
      >
        {flow.message ?? (pending ? 'Connecting your account…' : '')}
      </p>
      {flow.offerReceiving && (
        <button
          className="isPrimary"
          onClick={() => {
            const form = mailboxForm.current!
            field(form, 'smtpHost').value = ''
            form.requestSubmit()
          }}
        >
          Connect without sending
        </button>
      )}
      {restore.map((a) => (
        <button
          key={a.id}
          onClick={() => {
            settings.reconnect(a.id)
            done.current(a)
          }}
        >
          {a.email}
        </button>
      ))}
    </>
  )
}
export function LogIn({ back, ...props }: Props & { back?: () => void }) {
  return (
    <main className="LogIn-Wrapper">
      {back && (
        <button
          className="LogIn-back"
          aria-label="Back to signed-in account"
          onClick={back}
        >
          ←
        </button>
      )}
      <div className="LogIn">
        <div className="LogIn-inner">
          <div className="LogIn-form">
            <MailWordmark />
            <p className="LogIn-prompt">
              The most productive email app <em>ever made.</em>
            </p>
            <AuthButtons {...props} login />
          </div>
        </div>
      </div>
    </main>
  )
}
export function AddAccountOverlay({
  onSwitch,
  ...props
}: Props & { onSwitch: (a: Account) => void }) {
  useSettings('')
  const list = settings.visibleAccounts(useAccounts()),
    mac = /Mac/.test(navigator.platform)
  return (
    <div className="AddAccountOverlay">
      <p className="AddAccountOverlay-description">
        Your Superhuman Mail subscription covers every one of your accounts:
        work, personal, or otherwise. Hit <Key>{mac ? 'control' : 'alt'}</Key>{' '}
        {!mac && <Key>shift</Key>} <Key>0</Key> to add one from anywhere.
      </p>
      <div className="AddAccountOverlay-accountList">
        {list.map((a, i) => (
          <button
            key={a.id}
            onClick={() => onSwitch(a)}
            className="AddAccountOverlay-connectedAccount"
          >
            <b
              className="account-icon"
              style={{
                background: palette[settings.account(a.id).color ?? 'thistle'],
              }}
            >
              {a.email[0]?.toUpperCase()}
            </b>
            <b className="AddAccountOverlay-connectedAccount-email">
              {a.email}
            </b>
            <Key>
              {mac ? 'control' : 'alt'} {i + 1}
            </Key>
          </button>
        ))}
      </div>
      <AuthButtons {...props} />
    </div>
  )
}
