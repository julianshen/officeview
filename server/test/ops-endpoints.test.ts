import { describe, expect, it } from 'bun:test'
import type { Database } from 'bun:sqlite'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { AuditStore } from '../src/audit-store'
import { ConfigError, loadConfig } from '../src/config'
import { startServer } from '../src/main'
import { metricsText, type OpsSnapshot } from '../src/ops'
import { SERVER_VERSION } from '../src/version'
import { Client, ORIGIN } from './harness'

const corpusDir = resolve(import.meta.dir, '../../corpus')
const freePort = () => { const s = Bun.serve({ port: 0, fetch: () => new Response('') }); const p = s.port!; s.stop(true); return p }
const upgrade = (port: number) => fetch(`http://localhost:${port}/stream?doc=pypptx-test.pptx`, { headers: { Origin: ORIGIN, Upgrade: 'websocket', Connection: 'Upgrade', 'Sec-WebSocket-Key': 'dGhlIHNhbXBsZSBub25jZQ==', 'Sec-WebSocket-Version': '13' } })
const sample = (text: string, name: string) => { const line = text.split('\n').find((l) => l.startsWith(`${name} `) || l.startsWith(`${name}{`)); return line === undefined ? undefined : Number(line.slice(line.lastIndexOf(' ') + 1)) }

describe('metrics text', () => {
  const snap: OpsSnapshot = { version: '1.2.3', draining: false, sockets: 2, sessions: 3, documents: 1, renderCache: { entries: 4, bytes: 5000 }, pool: { workers: 2, running: 1, queued: 0, reservedBytes: 7, recycled: 8, retired: 9 }, sessionsOpened: 10, closes: { 'rate-limited': 2, 'auth-failed': 1 }, upgradesRefused: { '503': 4 } }
  it('is Prometheus text with one HELP and TYPE per metric, labels sorted and escaped', () => {
    const text = metricsText({ ...snap, version: 'a"b\\c' })
    expect(text.endsWith('\n')).toBe(true)
    expect(text).toContain('officeview_build_info{version="a\\"b\\\\c"} 1')
    expect(text).toContain('# TYPE officeview_sessions gauge\nofficeview_sessions 3\n')
    expect(text).toContain('# TYPE officeview_closes_total counter\nofficeview_closes_total{reason="auth-failed"} 1\nofficeview_closes_total{reason="rate-limited"} 2\n')
    expect(text).toContain('officeview_upgrades_refused_total{status="503"} 4')
    expect(sample(text, 'officeview_draining')).toBe(0)
    const names = text.split('\n').filter((l) => l.startsWith('# TYPE ')).map((l) => l.split(' ')[2])
    expect(new Set(names).size).toBe(names.length)
    for (const line of text.split('\n').filter((l) => l && !l.startsWith('#'))) expect(line).toMatch(/^officeview_[a-z_]+(\{[a-z]+="[^\n]*"\})? -?\d+(\.\d+)?$/)
  })
  it('a counter family with no sample yet still has its HELP and TYPE', () => {
    const text = metricsText({ ...snap, closes: {}, upgradesRefused: {} })
    expect(text).toContain('# TYPE officeview_closes_total counter\n# HELP officeview_upgrades_refused_total')
  })
})

describe('operations settings', () => {
  const base = { OV_STREAM_KEY: btoa('k'.repeat(32)), OV_AUDIT_DB: ':memory:' }
  const code = (env: Record<string, string>, argv: string[] = []) => { try { loadConfig({ ...base, ...env }, argv); return 'ok' } catch (e) { return (e as ConfigError).code } }
  it('metrics are off, the drain window is 30 s and no image is named by default', () => {
    const c = loadConfig(base, [])
    expect(c.metricsPort).toBeUndefined()
    expect(c.drainSeconds).toBe(30)
    expect(c.image).toBeUndefined()
  })
  it('reads the three settings and refuses bad values', () => {
    const c = loadConfig({ ...base, OV_METRICS_PORT: '9090', OV_DRAIN_SECONDS: '0', OV_IMAGE: 'ghcr.io/x/officeview-server@sha256:abc' }, [])
    expect(c).toMatchObject({ metricsPort: 9090, drainSeconds: 0, image: 'ghcr.io/x/officeview-server@sha256:abc' })
    expect(code({ OV_METRICS_PORT: '0' })).toBe('bad-arg')
    expect(code({ OV_METRICS_PORT: '8787' })).toBe('bad-arg')
    expect(code({ OV_METRICS_PORT: '9000' }, ['--port', '9000'])).toBe('bad-arg')
    expect(code({ OV_DRAIN_SECONDS: '3601' })).toBe('bad-arg')
    expect(code({ OV_DRAIN_SECONDS: '-1' })).toBe('bad-arg')
    expect(code({ OV_IMAGE: 'two words' })).toBe('bad-arg')
    expect(code({ OV_IMAGE: 'x'.repeat(201) })).toBe('bad-arg')
  })
})

describe('audit store readiness probe', () => {
  it('passes on a store with room and leaves nothing behind; fails on one at its page limit', () => {
    const dir = mkdtempSync(join(tmpdir(), 'ov-probe-')), store = AuditStore.open(join(dir, 'audit.db'))
    try {
      const db = (store as unknown as { db: Database }).db
      const tables = () => db.query("SELECT count(*) AS n FROM sqlite_master WHERE name = 'ov_ready_probe'").get() as { n: number }
      store.probeWritable(); store.probeWritable()
      expect(tables().n).toBe(0)
      // No page can be added: taking the write lock still works, a write does not.
      const pages = (db.query('PRAGMA page_count').get() as { page_count: number }).page_count
      db.exec(`PRAGMA max_page_count = ${pages}`)
      db.exec('BEGIN IMMEDIATE'); db.exec('ROLLBACK')
      expect(() => store.probeWritable()).toThrow()
      // The failed probe released its lock.
      db.exec('BEGIN IMMEDIATE'); db.exec('ROLLBACK')
      expect(tables().n).toBe(0)
    } finally { store.close(); rmSync(dir, { recursive: true, force: true }) }
  })
})

describe('operations port and shutdown', () => {
  it('without OV_METRICS_PORT nothing listens, and the stream port still answers only /stream', async () => {
    const s = await startServer(['--demo', '--port', '0', '--doc-dir', corpusDir], { OV_MEDIA: 'off' })
    try {
      expect(s.ops).toBeUndefined()
      for (const path of ['/healthz', '/readyz', '/metrics']) expect((await fetch(`http://localhost:${s.server.port}${path}`)).status).toBe(404)
    } finally { await s.stop() }
  })

  it('serves health, readiness and metrics; the audit row names the build', async () => {
    const port = freePort()
    const s = await startServer(['--demo', '--port', '0', '--doc-dir', corpusDir], { OV_MEDIA: 'off', OV_METRICS_PORT: String(port), OV_IMAGE: 'registry.example/officeview-server@sha256:0123' })
    try {
      const get = (path: string, init?: RequestInit) => fetch(`http://localhost:${port}${path}`, init)
      expect(await (await get('/healthz')).text()).toBe('ok\n')
      // Ready only once a render worker has loaded, not merely started: until then it says why.
      const answers: string[] = []
      for (let i = 0; i < 200; i++) {
        const r = await get('/readyz'), text = await r.text()
        answers.push(`${r.status} ${text.trim()}`)
        if (r.status === 200) break
        await new Promise((done) => setTimeout(done, 50))
      }
      expect(answers.at(-1)).toBe('200 ready')
      for (const early of answers.slice(0, -1)) expect(early).toBe('503 not ready: no-render-worker')
      expect((await get('/stream')).status).toBe(404)
      expect((await get('/metrics', { method: 'POST' })).status).toBe(405)
      const before = await (await get('/metrics')).text()
      expect(sample(before, 'officeview_sessions')).toBe(0)
      expect(sample(before, 'officeview_workers')).toBeGreaterThan(0)
      expect(before).toContain(`officeview_build_info{version="${SERVER_VERSION}"} 1`)

      const c = new Client(`ws://localhost:${s.server.port}/stream?doc=pypptx-test.pptx`)
      const m = await c.hello(); await c.ready()
      expect(s.stream.audit.get(m.session.sid)?.server).toEqual({ version: SERVER_VERSION, image: 'registry.example/officeview-server@sha256:0123' })
      expect((await fetch(`http://localhost:${s.server.port}/stream`, { headers: { Origin: 'http://elsewhere.example', Upgrade: 'websocket' } })).status).toBe(403)
      const after = await (await get('/metrics')).text()
      expect(sample(after, 'officeview_sessions')).toBe(1)
      expect(sample(after, 'officeview_sockets')).toBe(1)
      expect(sample(after, 'officeview_sessions_opened_total')).toBe(1)
      expect(after).toContain('officeview_upgrades_refused_total{status="403"} 1')
      // A resume while the first socket is still open closes that one 4409; the close is counted.
      const second = new Client(`ws://localhost:${s.server.port}/stream?doc=pypptx-test.pptx`)
      await second.hello({ resume: { sid: m.session.sid, resumeProof: m.session.token } })
      expect((await c.closed).code).toBe(4409)
      expect(await (await get('/metrics')).text()).toContain('officeview_closes_total{reason="superseded"} 1')
      second.close()
    } finally { await s.stop() }
    expect(await fetch(`http://localhost:${port}/healthz`).then(() => 'up', () => 'down')).toBe('down')
  }, 30_000)

  it('shutdown: readiness fails and new sockets get 503 at once; open sessions are served through the window, then closed 1012', async () => {
    const port = freePort()
    const s = await startServer(['--demo', '--port', '0', '--doc-dir', corpusDir], { OV_MEDIA: 'off', OV_METRICS_PORT: String(port) })
    const streamPort = s.server.port!
    const c = new Client(`ws://localhost:${streamPort}/stream?doc=pypptx-test.pptx`)
    const m = await c.hello(); await c.ready()
    let closedAt = 0
    void c.closed.then(() => { closedAt = performance.now() })
    const t0 = performance.now()
    const done = s.shutdown(600)
    expect(s.stream.draining).toBe(true)
    expect(await (await fetch(`http://localhost:${port}/readyz`)).text()).toBe('not ready: draining\n')
    expect((await fetch(`http://localhost:${port}/healthz`)).status).toBe(200)
    expect((await upgrade(streamPort)).status).toBe(503)
    expect(sample(await (await fetch(`http://localhost:${port}/metrics`)).text(), 'officeview_draining')).toBe(1)
    // Still served inside the window.
    await new Promise((ok) => setTimeout(ok, 150))
    expect(closedAt).toBe(0)
    expect(s.stream.table.get(m.session.sid)).toBeDefined()
    expect(await c.closed).toEqual({ code: 1012, reason: 'service-restart' })
    expect(closedAt - t0).toBeGreaterThanOrEqual(550)
    await done
    // The session was torn down, not kept for a resume, and a second stop is the same stop.
    expect(s.stream.table.size).toBe(0)
    expect(s.stream.stats().counters.closes['service-restart']).toBe(1)
    await s.stop()
  }, 30_000)

  it('shutdown with no open socket stops without waiting for the window', async () => {
    const s = await startServer(['--demo', '--port', '0', '--doc-dir', corpusDir], { OV_MEDIA: 'off' })
    const t0 = performance.now()
    await s.shutdown(20_000)
    expect(performance.now() - t0).toBeLessThan(10_000)
  }, 30_000)

  it('a session that ends inside the window lets the drain finish early', async () => {
    const s = await startServer(['--demo', '--port', '0', '--doc-dir', corpusDir], { OV_MEDIA: 'off' })
    const c = new Client(`ws://localhost:${s.server.port}/stream?doc=pypptx-test.pptx`)
    await c.hello(); await c.ready()
    const t0 = performance.now()
    const done = s.shutdown(20_000)
    setTimeout(() => c.close(), 100)
    await done
    expect(performance.now() - t0).toBeLessThan(10_000)
    expect((await c.closed).code).not.toBe(1012)
  }, 30_000)
})
