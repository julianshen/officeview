/**
 * Lossless WebP page images and sheet tiles (`raster-webp@1`): the wire check, the encoder's exactness, and what a
 * session that asks for it is sent. A session that does not ask is unchanged (every other test file).
 */
import { rejectionMessage } from './fixtures/rejection'
import { afterAll, describe, expect, test } from 'bun:test'
import decodeWebp from '@jsquash/webp/decode'
import { decodeRasterBody, encodeRasterBody, RASTER_WEBP_FEATURE, rasterMime, RasterBodyError, webpLosslessSize } from '../../src/stream/raster'
import { SHEET_TILES_FEATURE, TILE_PX } from '../../src/stream/sheet-wire'
import { AuditTable } from '../src/audit'
import { AuditStore } from '../src/audit-store'
import { DEFAULT_CAPS } from '../src/admission'
import { markRaster, markRasterWebp, transcodeWebp, webpEncodeEstimate } from '../src/mark/mark-raster'
import { decodePng, encodePng } from '../src/mark/png'
import { encodeWebpLossless, WEBP_HEAP_KEEP, WEBP_HEAP_PER_RGBA, webpEncoderState } from '../src/mark/webp'
import { Pool } from '../src/pool'
import { Client, disposePool, start } from './harness'
import { grid500x100 } from './sheet-fixtures'

afterAll(async () => { await disposePool() })

const WEBP = [RASTER_WEBP_FEATURE]
const pixels = async (webp: Uint8Array) => { const d = await decodeWebp(webp.slice().buffer as ArrayBuffer); return { w: d.width, h: d.height, rgba: new Uint8Array(d.data.buffer, d.data.byteOffset, d.data.length) } }
/** A page-like test image: white, dark text-like runs, one colour block, and a transparent corner with colour under it. */
function sample(w: number, h: number): Uint8Array {
  const a = new Uint8Array(w * h * 4).fill(255)
  for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) {
    const i = (y * w + x) * 4
    if (y % 24 > 8 && y % 24 < 18 && (x * 7 + y * 3) % 11 < 4) { a[i] = a[i + 1] = a[i + 2] = 20 + ((x * 31 + y) % 90) }
    if (x > w * 0.6 && y > h * 0.6) { a[i] = 40; a[i + 1] = 90; a[i + 2] = 200 }
    if (x < 8 && y < 8) { a[i] = 12; a[i + 1] = 34; a[i + 2] = 56; a[i + 3] = 0 }
  }
  return a
}

describe('the raster body (wire)', () => {
  test('a lossless WebP is accepted only when the session asked for it', async () => {
    const w = 96, h = 64, webp = await encodeWebpLossless(w, h, sample(w, h))
    expect(rasterMime(webp)).toBe('image/webp')
    expect(webpLosslessSize(webp)).toEqual({ w, h })
    const body = encodeRasterBody(w, h, webp)
    expect(decodeRasterBody(body, { webp: true })).toMatchObject({ w, h })
    expect(() => decodeRasterBody(body)).toThrow(RasterBodyError)
    // A PNG is still accepted either way.
    const png = encodePng(w, h, sample(w, h))
    expect(rasterMime(png)).toBe('image/png')
    expect(decodeRasterBody(encodeRasterBody(w, h, png), { webp: true })).toMatchObject({ w, h })
  })
  test('anything but a simple lossless WebP of the declared size is refused', async () => {
    const w = 96, h = 64, webp = await encodeWebpLossless(w, h, sample(w, h))
    const reason = (b: Uint8Array, bw = w, bh = h) => { try { decodeRasterBody(encodeRasterBody(bw, bh, b), { webp: true }); return 'decoded' } catch (e) { return (e as Error).message } }
    const patch = (at: number, bytes: number[]) => { const b = webp.slice(); b.set(bytes, at); return b }
    expect(reason(webp, w + 1, h)).toBe('ihdr-size')
    // Lossy (`VP8 `) and extended (`VP8X`: metadata, animation) containers.
    expect(reason(patch(12, [0x56, 0x50, 0x38, 0x20]))).toBe('webp-lossless')
    expect(reason(patch(12, [0x56, 0x50, 0x38, 0x58]))).toBe('webp-lossless')
    // Bytes after the one chunk (where a metadata chunk would sit), and a wrong RIFF size.
    expect(reason(Uint8Array.from([...webp, 0, 0]))).toBe('webp-length')
    expect(reason(patch(4, [1, 0, 0, 0]))).toBe('webp-length')
    expect(reason(webp.subarray(0, 20))).toBe('signature')
    expect(reason(webp, w, h)).toBe('decoded')
    expect(() => decodeRasterBody(encodeRasterBody(w, h, webp), { webp: true, maxRgbaBytes: w * h * 4 - 1 })).toThrow('decoded-cap')
  })
})

describe('the encoder', () => {
  test('decodes to the input RGBA byte for byte, transparent pixels included', async () => {
    const w = 200, h = 120, rgba = sample(w, h)
    const back = await pixels(await encodeWebpLossless(w, h, rgba))
    expect([back.w, back.h]).toEqual([w, h])
    expect(Buffer.from(back.rgba).equals(Buffer.from(rgba))).toBe(true)
    expect(await rejectionMessage(encodeWebpLossless(w, h, rgba.subarray(4)))).toMatch('Invalid RGBA')
  })
  test('a marked page has the same pixels as WebP and as PNG', async () => {
    const w = 640, h = 480, rgba = new Uint8Array(w * h * 4).fill(255)
    for (let i = 0; i < rgba.length; i += 4) if ((i / 4) % 97 < 9) { rgba[i] = rgba[i + 1] = rgba[i + 2] = 30 }
    const png = encodePng(w, h, rgba), kBasis = new Uint8Array(32).fill(5)
    const code = Int8Array.from({ length: 512 }, (_, i) => ((i * 7919) % 13 < 6 ? 1 : -1))
    const asPng = markRaster({ png, w, h, kBasis, code }), asWebp = await markRasterWebp({ png, w, h, kBasis, code })
    if ('unmarked' in asPng || 'unmarked' in asWebp) throw new Error('the page should carry the mark')
    expect(asWebp.carriers).toBe(asPng.carriers)
    const a = decodePng(asPng.png).rgba, b = (await pixels(asWebp.png)).rgba
    expect(Buffer.from(b).equals(Buffer.from(a))).toBe(true)
    // The mark is there: the marked pixels differ from the canonical page.
    expect(Buffer.from(a).equals(Buffer.from(rgba))).toBe(false)
    // A page too small to carry the mark still leaves as WebP, with the canonical pixels.
    const small = encodePng(16, 16, new Uint8Array(16 * 16 * 4).fill(255))
    const none = await markRasterWebp({ png: small, w: 16, h: 16, kBasis, code })
    expect('unmarked' in none && none.unmarked).toBe('capacity')
    expect(rasterMime(none.png)).toBe('image/webp')
    expect(Buffer.from((await pixels((await transcodeWebp({ png, w, h })).png)).rgba).equals(Buffer.from(rgba))).toBe(true)
  })
})

test('a marked page whose WebP would be larger is returned as the marked PNG', async () => {
  // Isolated noisy pixels: the fast WebP setting does worse than PNG here.
  const w = 512, h = 512, rgba = new Uint8Array(w * h * 4).fill(255)
  let x = 7
  for (let i = 0; i < w * h; i++) { x = (Math.imul(x, 1664525) + 1013904223) >>> 0; if ((x >>> 16) % 20 === 0) { rgba[i * 4] = x & 255; rgba[i * 4 + 1] = (x >>> 8) & 255; rgba[i * 4 + 2] = (x >>> 24) & 255 } }
  const png = encodePng(w, h, rgba), kBasis = new Uint8Array(32).fill(3), code = new Int8Array(512).fill(1)
  const asPng = markRaster({ png, w, h, kBasis, code }), out = await markRasterWebp({ png, w, h, kBasis, code })
  const webp = await encodeWebpLossless(w, h, decodePng(asPng.png).rgba)
  console.log(`noisy 512²: marked PNG ${asPng.png.length}, marked WebP ${webp.length}`)
  expect(webp.length).toBeGreaterThan(asPng.png.length)
  expect(out.png.length).toBe(asPng.png.length)
  expect(rasterMime(out.png)).toBe('image/png')
  expect(Buffer.from(decodePng(out.png).rgba).equals(Buffer.from(decodePng(asPng.png).rgba))).toBe(true)
})

test('the encoder keeps a small heap and drops a large one; its need stays under the admission estimate', async () => {
  const white = (w: number, h: number) => new Uint8Array(w * h * 4).fill(255)
  await encodeWebpLossless(1024, 1024, sample(1024, 1024))
  const small = webpEncoderState()
  expect(small.heapBytes).toBeGreaterThan(0)
  expect(small.heapBytes).toBeLessThanOrEqual(WEBP_HEAP_KEEP)
  // The heap one encode needs (16 MiB is the encoder's own start size) is within what the estimate charges for it.
  expect(small.heapBytes - 16 * 1024 * 1024).toBeLessThanOrEqual(1024 * 1024 * 4 * WEBP_HEAP_PER_RGBA)
  await encodeWebpLossless(8, 8, white(8, 8))
  expect(webpEncoderState().starts).toBe(small.starts)
  // A page-sized encode grows the heap past the keep size: the instance is dropped with it, and the next encode starts one.
  await encodeWebpLossless(1632, 2112, sample(1632, 2112))
  expect(webpEncoderState()).toEqual({ heapBytes: 0, starts: small.starts })
  await encodeWebpLossless(8, 8, white(8, 8))
  expect(webpEncoderState().starts).toBe(small.starts + 1)
  expect(webpEncodeEstimate(1632, 2112, 0)).toBe(1632 * 2112 * 4 * (2 + WEBP_HEAP_PER_RGBA))
  // The default per-session limit admits the WebP encode of a Letter or A4 page at scale 2 (with a 2 MiB PNG), not Legal's.
  for (const [w, h] of [[1632, 2112], [1588, 2246]] as const) expect(webpEncodeEstimate(w, h, 2 * 1024 * 1024)).toBeLessThanOrEqual(DEFAULT_CAPS.sessionTransientBytes)
  expect(webpEncodeEstimate(1632, 2688, 0)).toBeGreaterThan(DEFAULT_CAPS.sessionTransientBytes)
})

describe('a session that asks for WebP', () => {
  const unitOf = async (url: string, features?: string[]) => {
    const c = new Client(url)
    const m = await c.hello(features ? { features } : {})
    await c.ready()
    c.unit(10, 0, 1)
    const { unit } = await c.unitMessages(10)
    return { c, m, unit }
  }
  test('without the forensic mark: the same pixels as the PNG session, in fewer bytes', async () => {
    const h = await start({ policy: { forensicMark: false } })
    const png = await unitOf(h.url), held = h.stream.stats().cache.bytes, webp = await unitOf(h.url, WEBP)
    const p = decodeRasterBody(png.unit.body), w = decodeRasterBody(webp.unit.body, { webp: true })
    // The kept transcode is charged to the render cache beside its PNG.
    expect(h.stream.stats().cache.bytes).toBe(held + w.png.length)
    expect([rasterMime(p.png), rasterMime(w.png)]).toEqual(['image/png', 'image/webp'])
    expect([w.w, w.h]).toEqual([p.w, p.h])
    expect(Buffer.from((await pixels(w.png)).rgba).equals(Buffer.from(decodePng(p.png).rgba))).toBe(true)
    expect(w.png.length).toBeLessThan(p.png.length)
    // A second WebP session is served the shared transcode.
    const again = await unitOf(h.url, WEBP)
    expect(Buffer.from(decodeRasterBody(again.unit.body, { webp: true }).png).equals(Buffer.from(w.png))).toBe(true)
    expect(h.stream.stats().cache.bytes).toBe(held + w.png.length)
    for (const x of [png, webp, again]) x.c.close()
    await h.stop()
  }, 60_000)

  test('an image whose WebP encode would not be admitted is sent as PNG, marked or not, and never refused', async () => {
    // The test page is 0.69 megapixels: its PNG encode is charged about 11 MiB and its WebP encode about 24 MiB.
    const caps = { ...DEFAULT_CAPS, sessionTransientBytes: 16 * 1024 * 1024 }
    for (const forensicMark of [false, true]) {
      const small = new Pool({ workers: 1, caps }), h = await start({ policy: { forensicMark }, pool: small })
      const webp = await unitOf(h.url, WEBP)
      const w = decodeRasterBody(webp.unit.body, { webp: true })
      expect(webpEncodeEstimate(w.w, w.h, 0)).toBeGreaterThan(small.jobByteLimit)
      expect(rasterMime(w.png)).toBe('image/png')
      webp.c.close()
      await h.stop(); await small.dispose()
    }
  }, 60_000)

  test('with the forensic mark: a marked WebP, and the same delivery record as a PNG session', async () => {
    const store = AuditStore.open(':memory:')
    const h = await start({ policy: { visibleMark: 'fixed', forensicMark: true }, audit: new AuditTable({ store }) })
    const plain = await start({ policy: { forensicMark: false } })
    const png = await unitOf(h.url), webp = await unitOf(h.url, WEBP), canonical = await unitOf(plain.url)
    const w = decodeRasterBody(webp.unit.body, { webp: true })
    expect(rasterMime(w.png)).toBe('image/webp')
    expect(rasterMime(decodeRasterBody(png.unit.body).png)).toBe('image/png')
    const [a, b] = [store.deliveries(png.m.session.sid), store.deliveries(webp.m.session.sid)]
    expect(b).toHaveLength(1)
    expect({ status: b[0]!.status, refSha256: b[0]!.refSha256 }).toEqual({ status: 'l1', refSha256: a[0]!.refSha256 })
    // The mark is in the WebP: its pixels differ from the canonical page's, by the mark's small amplitude only.
    const marked = (await pixels(w.png)).rgba, ref = decodePng(decodeRasterBody(canonical.unit.body).png).rgba
    let changed = 0, worst = 0
    for (let i = 0; i < ref.length; i++) { const d = Math.abs(marked[i]! - ref[i]!); if (d) { changed++; worst = Math.max(worst, d) } }
    expect(changed).toBeGreaterThan(0)
    expect(worst).toBeLessThanOrEqual(4)
    for (const x of [png, webp, canonical]) x.c.close()
    await h.stop(); await plain.stop()
  }, 60_000)

  test('print pages stay PNG', async () => {
    const h = await start({ policy: { forensicMark: false, print: { maxPages: 2 } } })
    const c = new Client(h.url)
    await c.hello({ features: WEBP }); await c.ready()
    const r = await c.print(10, 0, 0)
    expect(r.end).toMatchObject({ type: 'print-done' })
    expect(rasterMime(decodeRasterBody(r.pages[0]!.subarray(4)).png)).toBe('image/png')
    c.close(); await h.stop()
  }, 60_000)

  test('sheet tiles are WebP with the PNG session\'s pixels', async () => {
    const h = await start({ doc: await grid500x100(), policy: { forensicMark: false } })
    const req = { sheetId: '0', viewGen: 0, zoomStep: 5, dpr: 1, palette: 'light', tiles: [{ col: 0, row: 0 }, { col: 1, row: 0 }] }
    const a = new Client(h.url), b = new Client(h.url)
    await a.hello({ features: [SHEET_TILES_FEATURE] }); await a.ready()
    await b.hello({ features: [SHEET_TILES_FEATURE, RASTER_WEBP_FEATURE] }); await b.ready()
    const png = await a.tiles(10, req), webp = await b.tiles(10, req, { webp: true })
    expect(webp.end).toEqual({ reqId: 10, type: 'tiles-done', refused: [] })
    expect(webp.tiles).toHaveLength(2)
    let pngBytes = 0, webpBytes = 0
    for (const t of webp.tiles) {
      const p = png.tiles.find((x) => x.col === t.col && x.row === t.row)!
      expect([rasterMime(t.png), rasterMime(p.png), t.w, t.h]).toEqual(['image/webp', 'image/png', TILE_PX, TILE_PX])
      expect(Buffer.from((await pixels(t.png)).rgba).equals(Buffer.from(decodePng(p.png).rgba))).toBe(true)
      pngBytes += p.png.length; webpBytes += t.png.length
    }
    expect(webpBytes).toBeLessThan(pngBytes / 2)
    a.close(); b.close(); await h.stop()
  }, 60_000)
})
