import { useEffect, useState } from 'react'
import { useRuntime } from '../../data/hooks'
import { endpoints } from '../../data/api/endpoints'

const clients = [
  {
    name: 'Claude',
    href: 'https://claude.ai/settings/connectors',
    steps: 'Add a custom connector and paste the address.',
  },
  {
    name: 'ChatGPT',
    href: 'https://chatgpt.com/#settings/Connectors',
    steps: 'Turn on developer mode, create a connector and paste the address.',
  },
]
export function McpSettings() {
  const rt = useRuntime()
  const [url, setUrl] = useState<string | null>()
  const [message, status] = useState('')
  useEffect(() => {
    let live = true
    rt.api.get<{ url: string | null }>(endpoints.mcp).then(
      (result) => live && setUrl(result.url),
      () => live && status('Sorry, something went wrong! Please try again later.'),
    )
    return () => {
      live = false
    }
  }, [rt])
  const copy = (text: string) =>
    navigator.clipboard.writeText(text).then(
      () => status('Copied to clipboard.'),
      (error) => status(String(error)),
    )
  const command = `claude mcp add --transport http ultrahuman ${url}`
  return (
    <>
      <p>
        Drive Ultrahuman from Claude, ChatGPT, or any AI tool. Then, you can
        build powerful workflows for email and calendar.
      </p>
      {url && (
        <>
          <h2>Server address</h2>
          <div className="Settings-listrow">
            <span>{url}</span>
            <button className="link" onClick={() => copy(url)}>
              Copy
            </button>
          </div>
          {clients.map((client) => (
            <div className="Settings-listrow" key={client.name}>
              <span>
                <b>{client.name}</b>
                <small>{client.steps}</small>
              </span>
              <a href={client.href} target="_blank" rel="noopener noreferrer">
                Open settings
              </a>
            </div>
          ))}
          <div className="Settings-listrow">
            <span>
              <b>Claude Code</b>
              <small>{command}</small>
            </span>
            <button className="link" onClick={() => copy(command)}>
              Copy
            </button>
          </div>
          <p>
            These tools can send email. Keep sending on manual approval in the
            AI app.
          </p>
        </>
      )}
      {url === null && <p>MCP is not set up on this server yet.</p>}
      <p role="status">{message}</p>
    </>
  )
}
