/** 1d Task 2: StreamSession ordering and guard cases over a scripted socket. */
import { describe, expect, it, vi } from 'vitest'
import { gzipSync } from 'node:zlib'
import { encodeMessage, FRAGMENT_CAP, Reassembler } from '../../src/stream/frame'
import { encodeManifest, type Manifest } from '../../src/stream/manifest'
import { encodeRasterBody, rasterMime } from '../../src/stream/raster'
import { encodeUnit } from '../../src/stream/unit'
import { StreamSession } from '../../src/stream/remote/session'
import { createRemoteDoc } from '../../src/stream/remote/remote-doc'
import { StreamSessionError } from '../../src/stream/remote/errors'
import { AssetTable } from '../../src/stream/record/recorder'
import { encodeAssets } from '../../src/stream/asset-wire'
import { Opcode, OpWriter } from '../../src/stream/ops'

const exampleManifest = (): Manifest => ({
  v: 1, docRef: 'a'.repeat(24), kind: 'pptx', name: 'deck.pptx',
  units: { count: 2, list: [{ w: 960, h: 540 }, { w: 960, h: 540 }] },
  layoutFingerprint: 'f'.repeat(64),
  session: { sid: '0123456789ab', token: 'x.y.z', expiresSec: 300, resume: 'session' },
  policy: { contentPolicy: 'visible-only', protection: 'final-raster', semantic: 'visible-only', contentPolicyId: 'visible-only@1', viewerMarkId: 'fixed' },
  can: { search: true, copy: false, print: true, textA11y: false, present: true, notes: false, links: false },
  caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
  recorder: { commands: 'ovsd-1', textMode: 'text', scalesBuckets: [1, 2], requiredFaces: [{ id: 'carlito-regular', hash: 'f6418f708baede9789daef5d', alias: 'Calibri' }], projection: 'final-raster' },
  limits: { maxUnitPx: 8192, maxAssetBytes: 8 * 1024 * 1024, wsFrameBytes: 1 << 20, tilePx: 512 },
  notices: ['forensic-off'],
})

const b64url = (o: object) => btoa(JSON.stringify(o)).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
const tokenFor = (jti: string) => `h.${b64url({ jti })}.s`
const settle = (ms = 20) => new Promise((r) => setTimeout(r, ms))

class FakeSocket extends EventTarget {
  binaryType: BinaryType = 'blob'
  readyState = 0
  sent: Array<Record<string, any>> = []
  closes: Array<{ code?: number; reason?: string }> = []
  send(d: string) { this.sent.push(JSON.parse(d)) }
  close(code?: number, reason?: string) {
    this.closes.push({ code, reason })
    if (this.readyState === 3) return
    this.readyState = 3
    queueMicrotask(() => this.dispatchEvent(Object.assign(new Event('close'), { code: code ?? 1005, reason: reason ?? '' })))
  }
  open() { this.readyState = 1; this.dispatchEvent(new Event('open')) }
  deliver(data: ArrayBuffer | string) { this.dispatchEvent(Object.assign(new Event('message'), { data })) }
  frame(kind: number, reqId: number, payload: Uint8Array) {
    for (const f of encodeMessage({ ver: 1, kind: kind as never, reqId, payload, compress: (b) => new Uint8Array(gzipSync(b)) })) this.deliver(f.slice().buffer)
  }
  units() { return this.sent.filter((m) => m.type === 'unit') }
}

function pngHeader(w: number, h: number) {
  const b = new Uint8Array(33), v = new DataView(b.buffer)
  b.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]); v.setUint32(8, 13); b.set([73, 72, 68, 82], 12)
  v.setUint32(16, w); v.setUint32(20, h); b.set([8, 6, 0, 0, 0], 24)
  return b
}
const raster = (unitId: number, w = 2, h = 2) => encodeUnit({ unitId, discriminator: 2, body: encodeRasterBody(w, h, pngHeader(w, h)) })

/** The header of a simple lossless WebP of `w × h` (`RIFF`/`WEBP`/`VP8L`): the session reads nothing past it. */
function webpHeader(w: number, h: number): Uint8Array {
  const b = new Uint8Array(26), v = new DataView(b.buffer)
  b.set([0x52, 0x49, 0x46, 0x46], 0); v.setUint32(4, b.length - 8, true); b.set([0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x4c], 8)
  v.setUint32(16, b.length - 20, true); b[20] = 0x2f; v.setUint32(21, (w - 1) | ((h - 1) << 14), true)
  return b
}
const webpRaster = (unitId: number, w = 2, h = 2) => encodeUnit({ unitId, discriminator: 2, body: encodeRasterBody(w, h, webpHeader(w, h)) })

async function opened(m: Partial<Manifest> = {}, extra: { faces?: () => Promise<string[]>; features?: string[] } = {}) {
  const sock = new FakeSocket()
  const manifest: Manifest = { ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: [] }, session: { ...exampleManifest().session, token: tokenFor('j1') }, ...m }
  const p = StreamSession.open({ kind: 'stream', url: 'wss://x/stream' }, { client: () => sock as never, faces: extra.faces ?? (async () => []), ...(extra.features ? { features: extra.features } : {}) })
  sock.open(); await settle()
  const hello = sock.sent.find((x) => x.type === 'hello')!
  sock.frame(1, hello.reqId, encodeManifest(manifest))
  const s = await p
  return { s, sock, manifest }
}

describe('StreamSession (scripted socket)', () => {
  it('sends HELLO, then READY with the manifest token jti', async () => {
    const { sock } = await opened()
    expect(sock.sent[0]).toMatchObject({ type: 'hello', client: 'officeview/1.0', recVersions: [1] })
    expect(sock.sent.find((x) => x.type === 'ready')).toMatchObject({ tokenJti: 'j1' })
  })
  it('a message over 1 MiB closes 4007 before reassembly and fails pending units', async () => {
    const { s, sock } = await opened()
    const push = vi.spyOn(Reassembler.prototype, 'push')
    const p = s.unit(0, 1)
    await settle()
    sock.deliver(new ArrayBuffer(FRAGMENT_CAP + 1))
    const e = await p.then(() => undefined, (x) => x)
    expect(push).not.toHaveBeenCalled()
    expect(sock.closes[0]?.code).toBe(4007)
    expect((e as StreamSessionError).code).toBe('oversized-frame')
    push.mockRestore()
  })
  it('a frame for a reqId the client never issued is dropped; the real one resolves', async () => {
    const { s, sock } = await opened()
    const p = s.unit(0, 1)
    await settle()
    sock.frame(3, 999, raster(0))
    const req = sock.units()[0]!
    sock.frame(3, req.reqId, raster(0))
    expect((await p).kind).toBe('raster')
  })
  it('an aborted unit releases its slot and its late frame is dropped', async () => {
    const { s, sock } = await opened()
    const ac = new AbortController()
    const p = s.unit(0, 1, ac.signal)
    await settle()
    ac.abort()
    await expect(p).rejects.toBeDefined()
    sock.frame(3, sock.units()[0]!.reqId, raster(0))
    await settle()
    expect(s.stats()).toMatchObject({ inFlight: 0, inFlightBytes: 0 })
  })
  it('close() during the handshake closes the socket once, rejects open, sends no READY', async () => {
    const sock = new FakeSocket(), ac = new AbortController()
    const p = StreamSession.open({ kind: 'stream', url: 'wss://x' }, { client: () => sock as never, signal: ac.signal })
    sock.open(); await settle()
    ac.abort(); ac.abort()
    const e = await p.then(() => undefined, (x) => x)
    expect((e as Error).name).toBe('AbortError')
    await settle()
    expect(sock.closes.length).toBe(1)
    expect(sock.sent.some((x) => x.type === 'ready')).toBe(false)
  })
  it('READY is sent at ~1.5 s with every unresolved face missing when hashing stalls', async () => {
    const faces = [{ id: 'carlito-regular', hash: 'f6418f708baede9789daef5d' }, { id: 'carlito-bold', hash: 'bb5d20f79b82599ec7298359' }]
    const sock = new FakeSocket()
    const manifest = { ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: faces }, session: { ...exampleManifest().session, token: tokenFor('j1') } }
    const t0 = Date.now()
    const p = StreamSession.open({ kind: 'stream', url: 'wss://x' }, { client: () => sock as never, faces: () => new Promise(() => {}) })
    sock.open(); await settle()
    sock.frame(1, sock.sent[0]!.reqId, encodeManifest(manifest))
    await p
    const ready = sock.sent.find((x) => x.type === 'ready')!
    expect(Date.now() - t0).toBeLessThan(1900)
    expect(ready.missingFaces).toEqual(['carlito-regular', 'carlito-bold'])
  })
  it('at most 8 unit requests are outstanding; the ninth goes out when one settles', async () => {
    const { s, sock } = await opened({ units: { count: 9, list: Array.from({ length: 9 }, () => ({ w: 10, h: 10 })) } })
    const ps = Array.from({ length: 9 }, (_, i) => s.unit(i, 1))
    await settle()
    expect(sock.units().length).toBe(8)
    sock.frame(3, sock.units()[0]!.reqId, raster(0))
    const first = await ps[0]!
    await settle()
    // The slot belongs to the payload until its consumer releases it (review r1).
    expect(sock.units().length).toBe(8)
    first.release()
    await settle()
    expect(sock.units().length).toBe(9)
  })
  it('the 96 MiB aggregate reservation admits one 64 MiB-raster unit at a time', async () => {
    const { s, sock } = await opened({ units: { count: 2, list: [{ w: 4096, h: 4096 }, { w: 4096, h: 4096 }] } })
    void s.unit(0, 1); void s.unit(1, 1)
    await settle()
    expect(sock.units().length).toBe(1)
    expect(s.stats().inFlightBytes).toBeLessThanOrEqual(96 * 1024 * 1024)
  })
  it('session-rotated is re-issued once under the current token; a second one rejects', async () => {
    const { s, sock } = await opened()
    const p = s.unit(0, 1)
    await settle()
    sock.deliver(JSON.stringify({ reqId: sock.units()[0]!.reqId, type: 'refused', code: 'session-rotated' }))
    await settle()
    expect(sock.units().length).toBe(2)
    sock.deliver(JSON.stringify({ reqId: sock.units()[1]!.reqId, type: 'refused', code: 'session-rotated' }))
    expect(((await p.then(() => undefined, (x) => x)) as StreamSessionError).code).toBe('session-rotated')
  })
  it('RENEW: renew-ack carries the new jti and later units use the new token', async () => {
    const { s, sock } = await opened()
    sock.deliver(JSON.stringify({ reqId: 0, type: 'renew', token: tokenFor('j2'), jti: 'j2', exp: 9e9 }))
    await settle()
    expect(sock.sent.find((x) => x.type === 'renew-ack')).toMatchObject({ jti: 'j2' })
    void s.unit(0, 1)
    await settle()
    expect(sock.units()[0]!.token).toBe(tokenFor('j2'))
  })
  it('ended resolves once with the terminal error (and undefined after close())', async () => {
    const a = await opened()
    a.sock.deliver(new ArrayBuffer(FRAGMENT_CAP + 1))
    expect((await a.s.ended)?.code).toBe('oversized-frame')
    const b = await opened()
    b.s.close()
    expect(await b.s.ended).toBeUndefined()
  })
  it('review 1: the admission slot is held until the payload is released', async () => {
    const { s, sock } = await opened()
    const p = s.unit(0, 1)
    await settle()
    sock.frame(3, sock.units()[0]!.reqId, raster(0))
    const u = await p
    expect(s.stats().inFlight).toBe(1)
    u.release(); u.release()
    expect(s.stats()).toMatchObject({ inFlight: 0, inFlightBytes: 0 })
  })
  it('a lossless WebP raster is accepted in a session that asked for it (raster-webp@1)', async () => {
    const { s, sock } = await opened({}, { features: ['raster-webp@1'] })
    const p = s.unit(0, 1)
    await settle()
    sock.frame(3, sock.units()[0]!.reqId, webpRaster(0))
    const u = await p
    expect(u).toMatchObject({ kind: 'raster', w: 2, h: 2 })
    expect(rasterMime((u as { png: Uint8Array }).png)).toBe('image/webp')
    u.release()
    // A PNG is still accepted there (an older server ignores the feature).
    const q = s.unit(0, 1)
    await settle()
    sock.frame(3, sock.units()[1]!.reqId, raster(0))
    const v = await q
    expect(rasterMime((v as { png: Uint8Array }).png)).toBe('image/png')
    v.release()
  })
  it('a WebP raster in a session that did not ask for it fails the unit', async () => {
    const { s, sock } = await opened()
    const p = s.unit(0, 1)
    await settle()
    sock.frame(3, sock.units()[0]!.reqId, webpRaster(0))
    await settle()
    sock.frame(3, sock.units()[1]!.reqId, webpRaster(0))
    expect(((await p.then(() => undefined, (x) => x)) as StreamSessionError).code).toBe('unit-failed')
  })
  it('review 2: a raster larger than the requested unit at its bucket is refused', async () => {
    const { s, sock } = await opened({ units: { count: 1, list: [{ w: 2, h: 2 }] } })
    const p = s.unit(0, 1)
    await settle()
    sock.frame(3, sock.units()[0]!.reqId, raster(0, 40, 40))
    await settle()
    sock.frame(3, sock.units()[1]!.reqId, raster(0, 40, 40))
    expect(((await p.then(() => undefined, (x) => x)) as StreamSessionError).code).toBe('unit-failed')
  })
  it('review 2: assets beyond the per-request allowance fail the unit', async () => {
    const { s, sock } = await opened({ recorder: { ...exampleManifest().recorder, requiredFaces: [], projection: 'commands' } })
    const t = new AssetTable()
    const big = () => new Uint8Array(1200 * 1100 * 4).map((_, i) => (i * 37) & 255)
    t.add({ type: 'bitmap', source: 'image', w: 1200, h: 1100, rgba: big() })
    t.add({ type: 'bitmap', source: 'canvas', w: 1200, h: 1100, rgba: big() })
    const payloads = encodeAssets(t.all())
    expect(payloads.length).toBe(2)
    // Observe the rejection up front: the unit fails while the frames are still being delivered.
    const p = s.unit(0, 1).then(() => undefined, (x) => x)
    await settle()
    for (const id of [0, 1]) {
      const reqId = sock.units()[id]!.reqId
      for (const pl of payloads) sock.frame(2, reqId, pl)
      await settle(400)
    }
    expect(((await p) as StreamSessionError).code).toBe('unit-failed')
  })
  it('PR #64: a re-issued unit does not count the discarded response\'s assets against its allowance', async () => {
    const { s, sock } = await opened({ recorder: { ...exampleManifest().recorder, requiredFaces: [], projection: 'commands' } })
    const t = new AssetTable()
    t.add({ type: 'bitmap', source: 'image', w: 1200, h: 1100, rgba: new Uint8Array(1200 * 1100 * 4).fill(7) })
    const [asset] = encodeAssets(t.all())
    expect(asset!.length * 2).toBeGreaterThan(9 * 1024 * 1024)
    const ops = new OpWriter().op(Opcode.STATE_PUSH).bytes()
    const p = s.unit(0, 1)
    await settle()
    // First response: the asset, then a unit that fails validation (wrong unit id) → re-issued once.
    const first = sock.units()[0]!.reqId
    sock.frame(2, first, asset!)
    sock.frame(4, first, encodeUnit({ unitId: 1, discriminator: 1, body: ops }))
    await settle(400)
    const second = sock.units()[1]!.reqId
    sock.frame(2, second, asset!)
    sock.frame(4, second, encodeUnit({ unitId: 0, discriminator: 1, body: ops }))
    const u = await p
    if (u.kind !== 'commands') throw new Error('commands')
    expect(u.assets.size).toBe(1)
  })
  it('review 3: a command unit never overtakes its ASSET_DEFINE', async () => {
    const { s, sock } = await opened({ recorder: { ...exampleManifest().recorder, requiredFaces: [], projection: 'commands' } })
    const t = new AssetTable()
    t.add({ type: 'bitmap', source: 'image', w: 300, h: 300, rgba: new Uint8Array(300 * 300 * 4).fill(7) })
    const [assetPayload] = encodeAssets(t.all())
    const w = new OpWriter().op(Opcode.STATE_PUSH)
    const p = s.unit(0, 1)
    await settle()
    const reqId = sock.units()[0]!.reqId
    sock.frame(2, reqId, assetPayload!)
    sock.frame(4, reqId, encodeUnit({ unitId: 0, discriminator: 1, body: w.bytes() }))
    const u = await p
    if (u.kind !== 'commands') throw new Error('commands')
    expect(u.assets.size).toBe(1)
  })
  it('a resume sends the viewer token again beside the session proof; a source without one sends none', async () => {
    for (const token of ['viewer-secret', undefined]) {
      const first = new FakeSocket(), second = new FakeSocket()
      let calls = 0
      const manifest = { ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: [] }, session: { ...exampleManifest().session, token: tokenFor('j1') } }
      const p = StreamSession.open({ kind: 'stream', url: 'wss://x', ...(token !== undefined ? { token } : {}) }, { client: () => (calls++ === 0 ? first : second) as never })
      first.open(); await settle()
      first.frame(1, first.sent[0]!.reqId, encodeManifest(manifest))
      const s = await p
      first.dispatchEvent(Object.assign(new Event('close'), { code: 1006, reason: '' }))
      await settle(400)
      second.open(); await settle()
      const hello = second.sent.find((x) => x.type === 'hello') as unknown as { token?: string; resume?: { sid: string; resumeProof: string } }
      expect(hello.resume).toEqual({ sid: manifest.session.sid, resumeProof: manifest.session.token })
      expect(hello.token).toBe(token)
      expect('token' in hello).toBe(token !== undefined)
      s.close()
    }
  })
  it('a server restart (1012) and a refused resume end the session as one that can be opened again; other ends do not', async () => {
    const manifest = { ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: [] }, session: { ...exampleManifest().session, token: tokenFor('j1') } }
    const start = async () => {
      const first = new FakeSocket(), second = new FakeSocket()
      let calls = 0
      const p = StreamSession.open({ kind: 'stream', url: 'wss://x' }, { client: () => (calls++ === 0 ? first : second) as never })
      first.open(); await settle()
      first.frame(1, first.sent[0]!.reqId, encodeManifest(manifest))
      return { s: await p, first, second, calls: () => calls }
    }
    const closeWith = (sock: FakeSocket, code: number) => sock.dispatchEvent(Object.assign(new Event('close'), { code, reason: '' }))

    // The drain: no resume is tried against a server that said it is going away.
    const a = await start()
    closeWith(a.first, 1012)
    const restart = await a.s.ended
    expect(restart).toMatchObject({ code: 'connect-failed', reopen: true })
    await settle(400)
    expect(a.calls()).toBe(1)

    // A drop, then the server refuses the resume: it no longer holds the session.
    const b = await start()
    closeWith(b.first, 1006)
    await settle(400)
    b.second.open(); await settle()
    closeWith(b.second, 4003)
    expect(await b.s.ended).toMatchObject({ code: 'auth-failed', reopen: true })

    // Refused while open (the host revoked the viewer, say) is final.
    const c = await start()
    closeWith(c.first, 4003)
    const refused = await c.s.ended
    expect(refused?.code).toBe('auth-failed')
    expect(refused?.reopen).toBeUndefined()
    const d = await start()
    closeWith(d.first, 4005)
    expect((await d.s.ended)?.reopen).toBeUndefined()
  })
  it('a server restart (1012) while the open is still resolving fonts rejects the open as one to try again, not as an abort', async () => {
    const manifest = { ...exampleManifest(), session: { ...exampleManifest().session, token: tokenFor('j1') } }
    expect(manifest.recorder.requiredFaces.length).toBeGreaterThan(0)
    const sock = new FakeSocket()
    let faces!: (missing: string[]) => void
    const p = StreamSession.open({ kind: 'stream', url: 'wss://x' }, { client: () => sock as never, faces: () => new Promise((r) => { faces = r }) })
    sock.open(); await settle()
    sock.frame(1, sock.sent[0]!.reqId, encodeManifest(manifest))
    await settle()
    sock.dispatchEvent(Object.assign(new Event('close'), { code: 1012, reason: '' }))
    faces([])
    await expect(p).rejects.toMatchObject({ code: 'connect-failed', reopen: true })
  })
  it('a session that ends takes its listener off the host signal', async () => {
    const manifest = { ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: [] }, session: { ...exampleManifest().session, token: tokenFor('j1') } }
    const sock = new FakeSocket(), controller = new AbortController()
    const removed = vi.spyOn(controller.signal, 'removeEventListener')
    const p = StreamSession.open({ kind: 'stream', url: 'wss://x' }, { client: () => sock as never, signal: controller.signal })
    sock.open(); await settle()
    sock.frame(1, sock.sent[0]!.reqId, encodeManifest(manifest))
    const s = await p
    s.close(); await settle()
    expect(removed).toHaveBeenCalledWith('abort', expect.any(Function))
  })
  it('review 7: a resume whose transport factory throws keeps retrying, then fails', async () => {
    const sock = new FakeSocket()
    let calls = 0
    const manifest = { ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: [] }, session: { ...exampleManifest().session, token: tokenFor('j1') } }
    let closedWith: StreamSessionError | undefined
    const p = StreamSession.open({ kind: 'stream', url: 'wss://x' }, { client: () => { if (calls++ === 0) return sock as never; throw new Error('no network') }, onState: (st, e) => { if (st === 'closed') closedWith = e } })
    sock.open(); await settle()
    sock.frame(1, sock.sent[0]!.reqId, encodeManifest(manifest))
    const s = await p
    sock.dispatchEvent(Object.assign(new Event('close'), { code: 1006, reason: '' }))
    await settle(2200)
    expect(calls).toBe(4)
    expect(closedWith?.code).toBe('connect-failed')
    // The server could not be reached to resume: a new session may open once it can be.
    expect(await s.ended).toMatchObject({ code: 'connect-failed', reopen: true })
  })
})

/** R16: the per-send hook fires once per server-charged unit send. */
describe('StreamSession unit onSend (R16)', () => {
  it('fires once on the first send', async () => {
    const { s, sock } = await opened({ units: { count: 1, list: [{ w: 2, h: 2 }] } })
    const onSend = vi.fn()
    const p = s.unit(0, 1, undefined, onSend)
    await settle()
    expect(sock.units().length).toBe(1)
    expect(onSend).toHaveBeenCalledTimes(1)
    sock.frame(3, sock.units()[0]!.reqId, raster(0))
    ;(await p).release()
    expect(onSend).toHaveBeenCalledTimes(1)
  })
  it('a validation re-send is charged again: 2 sends, 2 charges', async () => {
    const { s, sock } = await opened({ units: { count: 1, list: [{ w: 2, h: 2 }] } })
    const onSend = vi.fn()
    const p = s.unit(0, 1, undefined, onSend)
    await settle()
    sock.frame(3, sock.units()[0]!.reqId, raster(0, 40, 40))
    await settle()
    expect(sock.units().length).toBe(2)
    expect(onSend).toHaveBeenCalledTimes(2)
    sock.frame(3, sock.units()[1]!.reqId, raster(0))
    ;(await p).release()
  })
  it('a stale-jti re-send is not charged: 2 sends, 1 charge', async () => {
    const { s, sock } = await opened()
    const onSend = vi.fn()
    const p = s.unit(0, 1, undefined, onSend)
    void p.catch(() => {})
    await settle()
    sock.deliver(JSON.stringify({ reqId: sock.units()[0]!.reqId, type: 'refused', code: 'session-rotated' }))
    await settle()
    expect(sock.units().length).toBe(2)
    expect(onSend).toHaveBeenCalledTimes(1)
  })
  it('RemoteOfficeDoc.paint: a replay failure re-requests and charges the re-send: 2 charges', async () => {
    const { s, sock } = await opened({ units: { count: 1, list: [{ w: 2, h: 2 }] } })
    let decodes = 0
    const backend = {
      name: 'fake',
      createCanvas: (w: number, h: number) => Object.assign(document.createElement('canvas'), { width: w, height: h }),
      decodeImage: async () => { if (decodes++ === 0) throw new Error('bad png'); return document.createElement('canvas') },
    } as never
    const doc = createRemoteDoc(s, { backend })
    const onSend = vi.fn()
    const canvas = document.createElement('canvas')
    const p = doc.paint(0, 1, 1, canvas, undefined, { onSend })
    await settle()
    sock.frame(3, sock.units()[0]!.reqId, raster(0))
    await settle()
    expect(sock.units().length).toBe(2)
    expect(onSend).toHaveBeenCalledTimes(2)
    sock.frame(3, sock.units()[1]!.reqId, raster(0))
    await p
    expect(onSend).toHaveBeenCalledTimes(2)
  })
})

describe('StreamSession HELLO features (Stage 4a Task 11)', () => {
  async function helloOf(o: { features?: readonly string[]; token?: string }) {
    const sock = new FakeSocket()
    const p = StreamSession.open({ kind: 'stream', url: 'wss://x/stream', ...(o.token ? { token: o.token } : {}) }, { client: () => sock as never, faces: async () => [], ...(o.features ? { features: o.features } : {}) })
    void p.catch(() => {})
    sock.open(); await settle()
    const hello = sock.sent.find((x) => x.type === 'hello')!
    sock.frame(1, hello.reqId, encodeManifest({ ...exampleManifest(), recorder: { ...exampleManifest().recorder, requiredFaces: [] }, session: { ...exampleManifest().session, token: tokenFor('j1') } }))
    ;(await p).close()
    return hello
  }
  it("default HELLO is Stage 3's", async () => {
    expect(Object.keys(await helloOf({})).sort()).toEqual(['client', 'recVersions', 'reqId', 'type'])
    expect(Object.keys(await helloOf({ token: 't.o.k' })).sort()).toEqual(['client', 'recVersions', 'reqId', 'token', 'type'])
    expect(Object.keys(await helloOf({ features: [] })).sort()).toEqual(['client', 'recVersions', 'reqId', 'type'])
  })
  it('opt-in HELLO carries the feature', async () => {
    expect((await helloOf({ features: ['sheet-tiles@1'] })).features).toEqual(['sheet-tiles@1'])
  })
})
