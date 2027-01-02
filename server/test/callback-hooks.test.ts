import { afterAll, describe, expect, it } from 'bun:test'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { allowedDocumentUrl, callbackHooks, parseCallbackAnswer } from '../src/callback-hooks'
import { startServer } from '../src/main'
import { rejectionMessage } from './fixtures/rejection'
import { Client, ORIGIN } from './harness'

const deck = new Uint8Array(readFileSync(resolve(import.meta.dir, '../../corpus/pypptx-test.pptx')))
const SECRET = 'a-shared-secret-of-enough-length'

/** A host app: `/authorize` answers per test, `/files/*` serves the deck. Every request is kept. */
function hostApp() {
  const seen: Array<{ path: string; auth: string | null; body?: unknown; headers: Headers }> = []
  let answer: (body: Record<string, unknown>) => Response | Promise<Response> = () => new Response('no', { status: 403 })
  const server = Bun.serve({
    port: 0,
    async fetch(req) {
      const url = new URL(req.url)
      if (url.pathname === '/authorize') {
        const body = await req.json() as Record<string, unknown>
        seen.push({ path: url.pathname, auth: req.headers.get('authorization'), body, headers: req.headers })
        return answer(body)
      }
      seen.push({ path: url.pathname, auth: req.headers.get('authorization'), headers: req.headers })
      if (url.pathname === '/files/deck.pptx') return new Response(deck)
      if (url.pathname === '/files/redirect') return Response.redirect('http://127.0.0.1:1/elsewhere', 302)
      if (url.pathname === '/files/slow') return new Promise<Response>(() => {})
      return new Response('missing', { status: 404 })
    },
  })
  const host = `127.0.0.1:${server.port}`
  return { server, seen, host, base: `http://${host}`, answers(f: typeof answer) { answer = f } }
}

const app = hostApp()
afterAll(() => app.server.stop(true))
/** Ends the socket without a close handshake, as a lost network does (the server sees 1006). */
const drop = (c: Client) => (c.ws as unknown as { terminate(): void }).terminate()
const json = (v: unknown) => new Response(JSON.stringify(v), { headers: { 'content-type': 'application/json' } })
const req = (extra: object = {}) => ({ headers: new Headers({ origin: 'https://app.example' }), ip: '203.0.113.9', url: new URL('ws://s/stream?doc=42'), ...extra })
const hooks = (over: object = {}) => {
  const lines: string[] = []
  return { lines, ...callbackHooks({ url: `${app.base}/authorize`, secret: SECRET, docHosts: [app.host], docMaxBytes: 8 * 1024 * 1024, log: (l) => lines.push(l), ...over }) }
}

describe('callback answer', () => {
  it('accepts the documented shape and leaves the policy to effectivePolicy', () => {
    expect(parseCallbackAnswer({})).toEqual({ decision: { policy: {} } })
    expect(parseCallbackAnswer({ viewerId: 'a', role: 'presenter', resumeGranted: true, policy: { copy: 'full' }, document: { url: 'https://f/x', headers: { Authorization: 'Bearer t' }, name: 'x.docx' } }))
      .toEqual({ decision: { viewerId: 'a', role: 'presenter', resumeGranted: true, policy: { copy: 'full' } }, file: { url: 'https://f/x', headers: { Authorization: 'Bearer t' }, name: 'x.docx' } })
  })
  it('a policy field of the wrong type, or one that is not a policy field, refuses the answer', () => {
    for (const policy of <unknown[]>[{ contentPolicy: 'full', projection: 'relaxed', visibleMark: 'off', forensicMark: false }, { print: { maxPages: 3, maxSessionPages: 9 } }, { print: false }, { copy: false }, { copy: { maxParagraphs: 2 } }, { textA11y: false, notes: true, timeZone: 'Asia/Taipei' }])
      expect(parseCallbackAnswer({ policy }) as unknown).toEqual({ decision: { policy } })
    // `textA11y: "false"` is the one that matters most: read as it is, the text would stay on.
    for (const policy of [{ copy: 'full', textA11y: 'false' }, { print: 'false' }, { print: { maxPages: 0 } }, { print: { maxPages: 2, pages: 3 } }, { copy: true }, { copy: { maxParagraphs: '2' } }, { notes: 1 }, { forensicMark: 'no' }, { contentPolicy: 'full ' }, { projection: 'commands' }, { visibleMark: 'none' }, { timeZone: null }, { timeZone: 123 }, { timeZone: '' }, { extra: 1 }])
      expect(parseCallbackAnswer({ policy })).toBeUndefined()
  })
  it('refuses anything else', () => {
    for (const bad of [null, [], 'yes', { viewerId: 7 }, { viewerId: '' }, { viewerId: 'x'.repeat(257) }, { role: 'admin' }, { resumeGranted: 'yes' }, { policy: [] }, { policy: 'full' },
      { document: 'https://f/x' }, { document: {} }, { document: { url: 7 } }, { document: { url: 'https://f/x', headers: [] } }, { document: { url: 'https://f/x', headers: { Host: 'evil' } } },
      { document: { url: 'https://f/x', headers: { 'X-A': 'a\r\nX-B: b' } } }, { document: { url: 'https://f/x', headers: { 'bad name': 'a' } } }, { document: { url: 'https://f/x', headers: { 'X-A': 'a\0b' } } }, { document: { url: 'https://f/x', headers: { Authorization: 'a', authorization: 'b' } } }, { document: { url: 'https://f/x', headers: { 'Proxy-Authorization': 'a' } } }, { document: { url: 'https://f/x', headers: { a: 1 } } },
      { document: { url: 'https://f/x', name: '' } }, { document: { url: 'https://f/x', headers: Object.fromEntries(Array.from({ length: 17 }, (_, i) => [`x-${i}`, 'v'])) } }]) expect(parseCallbackAnswer(bad)).toBeUndefined()
  })
  it('a document URL must be http(s), without credentials, on a listed host and port', () => {
    const hosts = ['files.example.com', 'minio.storage.svc:9000']
    expect(allowedDocumentUrl('https://files.example.com/a/b.docx?sig=1', hosts)?.pathname).toBe('/a/b.docx')
    expect(allowedDocumentUrl('https://FILES.example.com:443/a', hosts)).toBeDefined()
    expect(allowedDocumentUrl('http://minio.storage.svc:9000/bucket/a', hosts)).toBeDefined()
    // A bare host is the scheme's own port; `host:443` is https on its default port, or that port spelled out.
    expect(allowedDocumentUrl('http://files.example.com/a', hosts)).toBeDefined()
    expect(allowedDocumentUrl('https://files.example.com/a', ['files.example.com:443'])).toBeDefined()
    expect(allowedDocumentUrl('https://files.example.com/a', ['files.example.com:80'])).toBeUndefined()
    // An origin insists on its scheme.
    expect(allowedDocumentUrl('https://files.example.com/a', ['https://files.example.com'])).toBeDefined()
    expect(allowedDocumentUrl('http://files.example.com/a', ['https://files.example.com'])).toBeUndefined()
    expect(allowedDocumentUrl('http://files.example.com:443/a', ['https://files.example.com'])).toBeUndefined()
    expect(allowedDocumentUrl('http://minio.storage.svc:9000/a', ['http://minio.storage.svc:9000'])).toBeDefined()
    for (const bad of ['https://files.example.com:8443/a', 'http://minio.storage.svc/a', 'https://files.example.com.evil.test/a', 'https://user:pw@files.example.com/a', 'file:///etc/passwd', 'ftp://files.example.com/a', 'http://169.254.169.254/latest/meta-data', '/a/b', '']) expect(allowedDocumentUrl(bad, hosts)).toBeUndefined()
  })
})

describe('callback hooks', () => {
  it('posts the request with the secret and fetches the document the host names', async () => {
    app.seen.length = 0
    app.answers(() => json({ viewerId: 'alice', policy: { copy: 'full' }, document: { url: `${app.base}/files/deck.pptx`, headers: { 'X-Store-Key': 'k1' } } }))
    const h = hooks()
    const decision = await h.authorize(req({ token: 'viewer-token' }))
    expect(decision).toEqual({ viewerId: 'alice', policy: { copy: 'full' } })
    expect(app.seen[0]).toMatchObject({ path: '/authorize', auth: `Bearer ${SECRET}`, body: { v: 1, token: 'viewer-token', ip: '203.0.113.9', origin: 'https://app.example', url: 'ws://s/stream?doc=42' } })
    const doc = await h.resolveDocument(req(), decision!)
    // No name from the host: none is made from the storage URL, whose path can hold a credential.
    expect(doc && 'name' in doc).toBe(false)
    expect(doc?.bytes).toEqual(deck)
    // The storage URL and headers are dropped once used.
    expect(await h.resolveDocument(req(), decision!)).toBeNull()
    app.answers(() => json({ viewerId: 'alice', document: { url: `${app.base}/files/deck.pptx`, name: 'Q3 deck.pptx' } }))
    const named = await h.authorize(req())
    expect((await h.resolveDocument(req(), named!))?.name).toBe('Q3 deck.pptx')
    h.lines.length = 0
    // The store sees the headers the host asked for, and never the callback secret.
    expect(app.seen[1]!.headers.get('x-store-key')).toBe('k1')
    expect(app.seen[1]!.auth).toBeNull()
    expect(h.lines).toEqual([])
  })
  it('a resume carries the sid and needs no document', async () => {
    app.seen.length = 0
    app.answers(() => json({ viewerId: 'alice', resumeGranted: true }))
    expect(await hooks().authorize(req({ resume: { sid: 'abcdef012345' } }))).toEqual({ viewerId: 'alice', resumeGranted: true, policy: {} })
    expect(app.seen[0]!.body).toMatchObject({ resume: { sid: 'abcdef012345', verified: false } })
    expect('token' in (app.seen[0]!.body as object)).toBe(false)
    await hooks().authorize(req({ resume: { sid: 'abcdef012345', verified: true } }))
    expect(app.seen[1]!.body).toMatchObject({ resume: { sid: 'abcdef012345', verified: true } })
  })
  it('refuses on a "no", an error status, a redirect, a body that is not the shape, an oversized body and a timeout', async () => {
    const h = hooks({ timeoutMs: 200 })
    for (const status of [401, 403, 404]) { app.answers(() => new Response('no', { status })); expect(await h.authorize(req())).toBeNull() }
    expect(h.lines).toEqual([])
    app.answers(() => new Response('oops', { status: 500 })); expect(await h.authorize(req())).toBeNull()
    app.answers(() => Response.redirect(`${app.base}/authorize2`, 307)); expect(await h.authorize(req())).toBeNull()
    app.answers(() => new Response('not json')); expect(await h.authorize(req())).toBeNull()
    app.answers(() => json({ role: 'root' })); expect(await h.authorize(req())).toBeNull()
    app.answers(() => json({ viewerId: 'a', policy: { pad: 'x'.repeat(70 * 1024) } })); expect(await h.authorize(req())).toBeNull()
    app.answers(() => new Promise<Response>(() => {})); expect(await h.authorize(req())).toBeNull()
    expect(h.lines).toHaveLength(6)
    // No line carries the secret.
    expect(h.lines.join('\n')).not.toContain(SECRET)
  })
  it('an unreachable callback refuses', async () => {
    const h = hooks({ url: 'http://127.0.0.1:1/authorize' })
    expect(await h.authorize(req())).toBeNull()
  })
  it('refuses a document on another host, a redirect, a missing file, one over the cap, a slow store, and a decision it did not issue', async () => {
    const open = async (document: unknown, over: object = {}) => {
      app.answers(() => json({ viewerId: 'a', document }))
      const h = hooks(over), d = await h.authorize(req())
      return d ? h.resolveDocument(req(), d) : 'no decision'
    }
    expect(await open({ url: `http://localhost:${app.server.port}/files/deck.pptx` })).toBeNull()
    expect(await open({ url: `${app.base}/files/redirect` })).toBeNull()
    expect(await open({ url: `${app.base}/files/none.pptx` })).toBeNull()
    expect(await open({ url: `${app.base}/files/deck.pptx` }, { docMaxBytes: deck.length - 1 })).toBeNull()
    expect((await open({ url: `${app.base}/files/deck.pptx` }, { docMaxBytes: deck.length }) as { bytes: Uint8Array }).bytes.length).toBe(deck.length)
    expect(await open({ url: `${app.base}/files/slow` }, { docTimeoutMs: 200 })).toBeNull()
    expect(await open(undefined)).toBeNull()
    expect(await hooks().resolveDocument(req(), { policy: {} })).toBeNull()
  })
})

describe('a viewer that leaves', () => {
  it('stops the callback and the document download', async () => {
    const gone = new AbortController()
    app.answers(() => new Promise<Response>(() => {}))
    const pending = hooks().authorize(req({ signal: gone.signal }))
    gone.abort()
    expect(await pending).toBeNull()

    // The store never answers; only the viewer leaving ends the fetch, long before its 30 second deadline.
    app.answers(() => json({ viewerId: 'a', document: { url: `${app.base}/files/slow` } }))
    const left = new AbortController(), h = hooks()
    const d = await h.authorize(req({ signal: left.signal }))
    const began = Date.now(), download = h.resolveDocument(req({ signal: left.signal }), d!)
    setTimeout(() => left.abort(), 20)
    expect(await download).toBeNull()
    expect(Date.now() - began).toBeLessThan(5000)
  })
})

describe('a document over the cap', () => {
  it('is refused and cancelled when no size is declared', async () => {
    let cancelled = false
    const body = new ReadableStream<Uint8Array>({ pull(c) { c.enqueue(new Uint8Array(1024)) }, cancel() { cancelled = true } })
    const fetcher = (async (input: string | URL | Request) => String(input).endsWith('/authorize')
      ? json({ viewerId: 'a', document: { url: 'https://files.example/big.pptx' } })
      : new Response(body)) as typeof fetch
    const h = callbackHooks({ url: 'https://host.example/authorize', secret: SECRET, docHosts: ['files.example'], docMaxBytes: 4096, fetch: fetcher, log: () => {} })
    const d = await h.authorize(req())
    expect(await h.resolveDocument(req(), d!)).toBeNull()
    expect(cancelled).toBe(true)
  })
  it('has its download cancelled when the declared size alone refuses it', async () => {
    let cancelled = false
    const body = new ReadableStream<Uint8Array>({ pull(c) { c.enqueue(new Uint8Array(1024)) }, cancel() { cancelled = true } })
    const answer = JSON.stringify({ viewerId: "a", document: { url: 'https://files.example/big.pptx' } })
    const fetcher = (async (input: string | URL | Request) => String(input).endsWith('/authorize')
      ? new Response(answer, { headers: { 'content-type': 'application/json' } })
      : new Response(body, { headers: { 'content-length': '4096' } })) as typeof fetch
    const h = callbackHooks({ url: 'https://host.example/authorize', secret: SECRET, docHosts: ['files.example'], docMaxBytes: 2048, fetch: fetcher, log: () => {} })
    const decision = await h.authorize(req())
    expect(decision).not.toBeNull()
    expect(await h.resolveDocument(req(), decision!)).toBeNull()
    expect(cancelled).toBe(true)
  })
})

describe('server with OV_AUTH_URL', () => {
  const env = (over: Record<string, string> = {}) => ({ OV_STREAM_KEY: btoa('k'.repeat(32)), OV_AUDIT_DB: ':memory:', OV_MEDIA: 'off', OV_AUTH_URL: `${app.base}/authorize`, OV_AUTH_SECRET: SECRET, OV_DOC_HOSTS: app.host, ...over })

  it('opens a stream for a viewer the host admits, records the viewer, and refuses one it does not', async () => {
    app.answers((b) => b.token === 'good' ? json({ viewerId: 'alice@example.com', document: { url: `${app.base}/files/deck.pptx` } }) : new Response('no', { status: 403 }))
    const s = await startServer(['--port', '0', '--origin', ORIGIN], env())
    try {
      const c = new Client(`ws://localhost:${s.server.port}/stream?doc=42`)
      const m = await c.hello({ token: 'good' }); await c.ready()
      expect(m.session.sid).toMatch(/^[0-9a-f]{12}$/)
      expect(s.stream.audit.get(m.session.sid)?.viewerId).toBe('alice@example.com')
      // A dropped socket resumes: the viewer sends its token again, so the host can admit the same viewer.
      app.seen.length = 0
      drop(c)
      await c.closed
      const again = new Client(`ws://localhost:${s.server.port}/stream?doc=42`)
      const resumed = await again.hello({ token: 'good', resume: { sid: m.session.sid, resumeProof: m.session.token } })
      expect(resumed.session.sid).toBe(m.session.sid)
      expect(app.seen.map((r) => r.path)).toEqual(['/authorize'])
      expect(app.seen[0]!.body).toMatchObject({ token: 'good', resume: { sid: m.session.sid, verified: true } })
      drop(again)
      await again.closed
      // The session is one document. The same viewer cannot resume it from another document's address, where the
      // host would answer with that document's services; the host is not even asked.
      app.seen.length = 0
      const other = new Client(`ws://localhost:${s.server.port}/stream?doc=43`)
      await other.opened()
      other.ws.send(JSON.stringify({ reqId: 1, type: 'hello', client: 'officeview/1.0', recVersions: [1], token: 'good', resume: { sid: m.session.sid, resumeProof: resumed.session.token } }))
      expect((await other.closed).code).toBe(4003)
      expect(app.seen).toEqual([])
      // Without the token the host says no, and the resume is refused.
      const bare = new Client(`ws://localhost:${s.server.port}/stream?doc=42`)
      await bare.opened()
      bare.ws.send(JSON.stringify({ reqId: 1, type: 'hello', client: 'officeview/1.0', recVersions: [1], resume: { sid: m.session.sid, resumeProof: resumed.session.token } }))
      expect((await bare.closed).code).toBe(4003)
      const refused = new Client(`ws://localhost:${s.server.port}/stream?doc=42`)
      await refused.opened()
      refused.ws.send(JSON.stringify({ reqId: 1, type: 'hello', client: 'officeview/1.0', recVersions: [1], token: 'bad' }))
      expect((await refused.closed).code).toBe(4003)
    } finally { await s.stop() }
  }, 30_000)

  it('OV_TRUSTED_PROXIES: the audit row holds the forwarded address only when the peer is trusted', async () => {
    app.answers(() => json({ viewerId: 'v', document: { url: `${app.base}/files/deck.pptx` } }))
    const sidFor = async (port: number) => {
      const c = new ForwardingClient(`ws://localhost:${port}/stream?doc=42`, '198.51.100.77')
      const m = await c.hello(); await c.ready()
      c.close()
      return m.session.sid
    }
    const trusted = await startServer(['--port', '0', '--origin', ORIGIN], env({ OV_TRUSTED_PROXIES: '127.0.0.0/8,::1' }))
    try { expect(trusted.stream.audit.get(await sidFor(trusted.server.port!))?.ip).toBe('198.51.100.77') } finally { await trusted.stop() }
    const plain = await startServer(['--port', '0', '--origin', ORIGIN], env())
    try { expect(plain.stream.audit.get(await sidFor(plain.server.port!))?.ip).toMatch(/^(127\.0\.0\.1|::1|::ffff:127\.0\.0\.1)$/) } finally { await plain.stop() }
  }, 30_000)

  it('OV_MAX_SOCKETS: the next socket is answered 503', async () => {
    app.answers(() => json({ viewerId: 'v', document: { url: `${app.base}/files/deck.pptx` } }))
    const s = await startServer(['--port', '0', '--origin', ORIGIN], env({ OV_MAX_SOCKETS: '1', OV_WORKERS: '1' }))
    try {
      expect(s.pool.stats().workers).toHaveLength(1)
      const c = new Client(`ws://localhost:${s.server.port}/stream?doc=42`)
      await c.hello(); await c.ready()
      const res = await fetch(`http://localhost:${s.server.port}/stream?doc=42`, { headers: { Origin: ORIGIN, Upgrade: 'websocket', Connection: 'Upgrade', 'Sec-WebSocket-Key': 'dGhlIHNhbXBsZSBub25jZQ==', 'Sec-WebSocket-Version': '13' } })
      expect(res.status).toBe(503)
      c.close()
    } finally { await s.stop() }
  }, 30_000)

  it('refuses to start with half a callback configuration, or a hooks module that cannot be loaded', async () => {
    const base = { OV_STREAM_KEY: btoa('k'.repeat(32)), OV_AUDIT_DB: ':memory:' }
    expect(await rejectionMessage(startServer(['--origin', ORIGIN], { ...base, OV_AUTH_URL: `${app.base}/authorize` }))).toMatch(/OV_AUTH_SECRET/)
    expect(await rejectionMessage(startServer(['--origin', ORIGIN], { ...base, OV_HOOKS: '/nonexistent/hooks.ts' }))).toMatch(/could not be loaded/)
  })
})

/** The harness client with an `X-Forwarded-For` header on its upgrade. */
class ForwardingClient extends Client {
  constructor(url: string, forwardedFor: string) {
    const Real = globalThis.WebSocket
    globalThis.WebSocket = class extends Real { constructor(u: string | URL, init?: unknown) { super(u, { headers: { ...((init as { headers?: object })?.headers ?? {}), 'X-Forwarded-For': forwardedFor } } as never) } } as typeof WebSocket
    try { super(url) } finally { globalThis.WebSocket = Real }
  }
}
