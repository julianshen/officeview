import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import { decodeRasterBody, encodeRasterBody, pngChunkTypes, RasterBodyError, webpLosslessSize } from '../../src/stream/raster'

const png = (w: number, h: number) => new Uint8Array(createCanvas(w, h).toBuffer('image/png'))

describe('UNIT_RASTER body', () => {
  it('round-trips', () => {
    const p = png(5, 3)
    expect(decodeRasterBody(encodeRasterBody(5, 3, p))).toEqual({ w: 5, h: 3, png: p })
    expect(pngChunkTypes(p)[0]).toBe('IHDR')
    expect(pngChunkTypes(p).at(-1)).toBe('IEND')
  })
  it('rejects an IHDR that disagrees with the body header', () => {
    expect(() => decodeRasterBody(encodeRasterBody(5, 4, png(5, 3)))).toThrow(/ihdr-size/)
  })
  it('admits w×h×4 against the cap before decoding', () => {
    expect(() => decodeRasterBody(encodeRasterBody(5, 3, png(5, 3)), { maxRgbaBytes: 59 })).toThrow(/decoded-cap/)
  })
  it('rejects truncation, a wrong length and a non-PNG', () => {
    const b = encodeRasterBody(5, 3, png(5, 3))
    expect(() => decodeRasterBody(b.subarray(0, 11))).toThrow(RasterBodyError)
    expect(() => decodeRasterBody(b.subarray(0, b.length - 1))).toThrow(/length/)
    const notPng = b.slice(); notPng[12] = 0
    expect(() => decodeRasterBody(notPng)).toThrow(/signature/)
  })
})

describe('webpLosslessSize', () => {
  const webp = (w: number, h: number, extra = 0, versionBits = 0) => {
    const data = 5 + extra, b = new Uint8Array(20 + data + (data & 1)), v = new DataView(b.buffer)
    b.set([0x52, 0x49, 0x46, 0x46], 0); v.setUint32(4, b.length - 8, true); b.set([0x57, 0x45, 0x42, 0x50, 0x56, 0x50, 0x38, 0x4c], 8)
    v.setUint32(16, data, true); b[20] = 0x2f; v.setUint32(21, ((w - 1) | ((h - 1) << 14) | (versionBits << 29)) >>> 0, true)
    return b
  }
  const code = (f: () => unknown) => { try { f() } catch (e) { return (e as Error).message } return 'accepted' }
  it('reads the size, with an odd chunk padded to an even length', () => {
    expect(webpLosslessSize(webp(640, 480, 1))).toEqual({ w: 640, h: 480 })
    expect(webpLosslessSize(webp(16384, 1, 2))).toEqual({ w: 16384, h: 1 })
  })
  it('refuses a non-zero version, a lossy or extended file, trailing bytes and a cut file', () => {
    expect(code(() => webpLosslessSize(webp(2, 2, 1, 1)))).toBe('webp-version')
    for (const fourcc of ['VP8 ', 'VP8X']) { const b = webp(2, 2, 1); b.set([...fourcc].map((c) => c.charCodeAt(0)), 12); expect(code(() => webpLosslessSize(b))).toBe('webp-lossless') }
    const long = new Uint8Array(28); long.set(webp(2, 2, 1))
    expect(code(() => webpLosslessSize(long))).toBe('webp-length')
    expect(code(() => webpLosslessSize(webp(2, 2, 9).subarray(0, 30)))).toBe('webp-length')
  })
})
