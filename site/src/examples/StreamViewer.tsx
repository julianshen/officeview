import { useState, type FormEvent } from 'react'
import { OfficeFile, type StreamSource } from 'officeview'

/**
 * Open a stream session: your server renders the file and sends the pages over a WebSocket, so the file never
 * reaches the browser. This needs a server that speaks officeview's stream protocol, for example the reference
 * server in the repository: `bun run stream:demo --origin <this page's origin>` serves the corpus at
 * ws://localhost:8787/stream?doc=<file name>.
 */
export default function StreamViewer() {
  const [url, setUrl] = useState('ws://localhost:8787/stream?doc=pypptx-test.pptx')
  // One source object per session: a new object opens a new session.
  const [source, setSource] = useState<StreamSource | null>(null)
  const [notices, setNotices] = useState<string[]>([])

  const open = (e: FormEvent) => {
    e.preventDefault()
    setNotices([])
    setSource({ kind: 'stream', url })
  }

  return (
    <div style={{ height: '100%', display: 'flex', flexDirection: 'column' }}>
      <form onSubmit={open} style={{ display: 'flex', gap: 8, padding: 8, font: '13px system-ui' }}>
        <input value={url} onChange={(e) => setUrl(e.target.value)} aria-label="Stream server URL" style={{ flex: 1 }} />
        <button type="submit">Open</button>
      </form>
      {notices.length > 0 && <div role="status" style={{ padding: '4px 8px', font: '12px system-ui' }}>Notices: {notices.join(', ')}</div>}
      {source ? (
        <OfficeFile data={source} onStreamNotice={(n) => setNotices((list) => [...list, n.code])} />
      ) : (
        <p style={{ margin: 'auto', font: '14px system-ui', color: '#605e5c' }}>Start a stream server, then press Open.</p>
      )}
    </div>
  )
}
