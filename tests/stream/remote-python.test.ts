/** Python cells on the viewer's side of a stream session: the one message the server adds, and the notice line. */
import { describe, expect, it } from 'vitest'
import { gzipSync } from 'node:zlib'
import { pythonNoticeKey } from '../../src/core/python'
import { encodeMessage } from '../../src/stream/frame'
import { encodeManifest, type Manifest } from '../../src/stream/manifest'
import { openFollowing } from '../../src/stream/remote/open'
import { StreamSession, type StreamNotice } from '../../src/stream/remote/session'

const b64url = (o: object) => btoa(JSON.stringify(o)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
const settle = (ms = 20) => new Promise((r) => setTimeout(r, ms))
const manifestWith = (notices: string[]): Manifest => ({
  v: 1, docRef: 'a'.repeat(24), kind: 'xlsx', name: 'book.xlsx',
  units: { count: 1, list: [{ w: 960, h: 540 }] },
  layoutFingerprint: 'f'.repeat(64),
  session: { sid: '0123456789ab', token: `h.${b64url({ jti: 'j1' })}.s`, expiresSec: 300, resume: 'session' },
  policy: { contentPolicy: 'visible-only', protection: 'final-raster', semantic: 'visible-only', contentPolicyId: 'visible-only@1', viewerMarkId: 'fixed' },
  can: { search: true, copy: false, print: true, textA11y: false, present: false, notes: false, links: false },
  caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
  recorder: { commands: 'ovsd-1', textMode: 'text', scalesBuckets: [1, 2], requiredFaces: [], projection: 'final-raster' },
  limits: { maxUnitPx: 8192, maxAssetBytes: 8 * 1024 * 1024, wsFrameBytes: 1 << 20, tilePx: 512 },
  notices,
})

class FakeSocket extends EventTarget {
  binaryType: BinaryType = 'blob'
  readyState = 0
  sent: Array<Record<string, any>> = []
  send(d: string) { this.sent.push(JSON.parse(d)) }
  close() { if (this.readyState === 3) return; this.readyState = 3; queueMicrotask(() => this.dispatchEvent(Object.assign(new Event('close'), { code: 1005, reason: '' }))) }
  open() { this.readyState = 1; this.dispatchEvent(new Event('open')) }
  deliver(data: ArrayBuffer | string) { this.dispatchEvent(Object.assign(new Event('message'), { data })) }
  frame(kind: number, reqId: number, payload: Uint8Array) {
    for (const f of encodeMessage({ ver: 1, kind: kind as never, reqId, payload, compress: (b) => new Uint8Array(gzipSync(b)) })) this.deliver(f.slice().buffer)
  }
}

async function opened(notices: string[]) {
  const sock = new FakeSocket(), seen: StreamNotice[] = []
  const p = StreamSession.open({ kind: 'stream', url: 'wss://x/stream' }, { client: () => sock as never, faces: async () => [], onNotice: (n) => seen.push(n) })
  sock.open(); await settle()
  sock.frame(1, sock.sent.find((x) => x.type === 'hello')!.reqId, encodeManifest(manifestWith(notices)))
  const s = await p
  let changes = 0
  s.onManifestChange(() => { changes++ })
  seen.length = 0
  return { s, sock, seen, changes: () => changes }
}
const tell = async (sock: FakeSocket, message: object) => { sock.deliver(JSON.stringify(message)); await settle(5) }

describe('python-state in a stream session', () => {
  it('fresh results: the running notice becomes "ready", the views are told, and the session goes on', async () => {
    const { s, sock, seen, changes } = await opened(['forensic-off', 'python-running'])
    await tell(sock, { type: 'python-state', state: 'ready' })
    expect(s.manifest.notices).toEqual(['forensic-off', 'python-ready'])
    expect(seen).toEqual([{ code: 'python-ready' }])
    expect(changes()).toBe(1)
    expect(sock.readyState).toBe(1)
  })

  it('nothing changed: the saved results stand, and the line says they are saved', async () => {
    const { s, sock, seen } = await opened(['python-running'])
    await tell(sock, { type: 'python-state', state: 'saved' })
    expect(s.manifest.notices).toEqual(['python-not-run'])
    expect(seen).toEqual([{ code: 'python-not-run' }])
  })

  it('a message the session was not waiting for, said twice, or malformed changes nothing', async () => {
    const idle = await opened(['forensic-off'])
    await tell(idle.sock, { type: 'python-state', state: 'ready' })
    expect(idle.s.manifest.notices).toEqual(['forensic-off'])
    expect(idle.changes()).toBe(0)

    const waiting = await opened(['python-running'])
    for (const bad of [{ type: 'python-state' }, { type: 'python-state', state: 'fresh' }, { type: 'python-state', state: 1 }]) await tell(waiting.sock, bad)
    expect(waiting.s.manifest.notices).toEqual(['python-running'])
    await tell(waiting.sock, { type: 'python-state', state: 'ready' })
    await tell(waiting.sock, { type: 'python-state', state: 'saved' })
    expect(waiting.s.manifest.notices).toEqual(['python-ready'])
    expect(waiting.changes()).toBe(1)
    expect(waiting.sock.readyState).toBe(1)
  })
})

describe('the Python line of a remote view', () => {
  it('names one line for what the manifest says, and none when it says nothing', () => {
    expect(pythonNoticeKey(['forensic-off'])).toBeUndefined()
    expect(pythonNoticeKey(['python-not-run'])).toBe('core.python')
    expect(pythonNoticeKey(['forensic-off', 'python-running'])).toBe('stream.pythonRunning')
    expect(pythonNoticeKey(['python-ready'])).toBe('stream.pythonReady')
    expect(pythonNoticeKey(['python-ran'])).toBe('stream.pythonRan')
    expect(pythonNoticeKey(['python-partial'])).toBe('stream.pythonPartial')
  })
})

describe('opening again when fresh Python results are ready', () => {
  const held = <T,>() => { let ok!: (v: T) => void, no!: (e: unknown) => void; const p = new Promise<T>((a, b) => { ok = a; no = b }); return { p, ok, no } }
  interface Doc { name: string; closed: number; close(): void }
  const doc = (name: string): Doc => ({ name, closed: 0, close() { this.closed++ } })
  function setup(second: () => Promise<Doc> = async () => doc('fresh')) {
    const first = held<Doc>(), seen: string[] = []
    let tell!: (n: StreamNotice) => void, again = 0
    const opened = openFollowing<Doc>((onNotice) => { tell = onNotice; return first.p }, () => { again++; return second() }, (n) => seen.push(n.code))
    return { first, seen, opened, tell: (code: string) => tell({ code } as StreamNotice), again: () => again }
  }

  it('told after the first open: the source is opened once more, once, and a view is told of the second document', async () => {
    const t = setup(), saved = doc('saved')
    t.first.ok(saved)
    const opened = await t.opened
    expect(opened).toBe(saved)
    const fresh: Doc[] = []
    const stop = opened.onFresh((d) => fresh.push(d))
    t.tell('python-running')
    await settle()
    expect(t.again()).toBe(0)
    t.tell('python-ready'); t.tell('python-ready')
    await settle()
    expect(t.again()).toBe(1)
    expect(fresh.map((d) => d.name)).toEqual(['fresh'])
    expect(t.seen).toEqual(['python-running', 'python-ready', 'python-ready'])
    // A view that comes later is told at once; one that stopped listening is not told.
    stop()
    const late: Doc[] = []
    opened.onFresh((d) => late.push(d))
    expect(late).toEqual(fresh)
    expect(fresh.length).toBe(1)
    // The first document owns the second: closing it closes both, once each.
    opened.close()
    expect([saved.closed, fresh[0].closed]).toEqual([1, 1])
  })

  it('told while the first open is still resolving: the second open waits until the first has been handed over', async () => {
    const t = setup()
    t.tell('python-ready')
    await settle()
    expect(t.again()).toBe(0)
    const order: string[] = []
    void t.opened.then((d) => order.push(d.name))
    t.first.ok(doc('saved'))
    await settle()
    expect(t.again()).toBe(1)
    expect(order).toEqual(['saved'])
  })

  it('a first open that fails is not followed; a second that fails tells no one; one that arrives after the close is closed', async () => {
    const t = setup()
    t.tell('python-ready')
    t.first.no(new Error('refused'))
    await expect(t.opened).rejects.toThrow('refused')
    await settle()
    expect(t.again()).toBe(0)

    const failing = setup(() => Promise.reject(new Error('gone')))
    failing.first.ok(doc('saved'))
    const told: Doc[] = []
    ;(await failing.opened).onFresh((d) => told.push(d))
    failing.tell('python-ready')
    await settle()
    expect(failing.again()).toBe(1)
    expect(told).toEqual([])

    const second = held<Doc>(), slow = setup(() => second.p), late = doc('fresh')
    slow.first.ok(doc('saved'))
    const opened = await slow.opened
    opened.onFresh((d) => told.push(d))
    slow.tell('python-ready')
    await settle()
    opened.close()
    second.ok(late)
    await settle()
    expect(late.closed).toBe(1)
    expect(told).toEqual([])
  })
})
