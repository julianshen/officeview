/** UNIT_RASTER unit body (discriminator 2): `u32 w + u32 h + u32 len + image`. The image is a PNG, or, only in a
 * session whose HELLO listed `raster-webp@1`, a lossless WebP in the simple container (`RIFF`/`WEBP`/`VP8L`, so no
 * metadata chunk can ride along). The decoder admits `w × h × 4` from the image's own header before any pixel decode
 * (§14). The field keeps its name `png` in both cases; `rasterMime` tells the two apart. */
export class RasterBodyError extends Error { constructor(m: string) { super(m); this.name = 'RasterBodyError' } }
export const UNIT_RASTER_DECODED_CAP = 64 * 1024 * 1024
const SIG = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]
/** HELLO feature: the client decodes lossless WebP page images and sheet tiles. A server that knows it answers
 * `UNIT_RASTER` and `XLSX_TILE` bodies in WebP; one that does not ignores it and sends PNG. Print, notes and
 * show-plan rasters are always PNG. */
export const RASTER_WEBP_FEATURE = 'raster-webp@1'
const ascii = (b: Uint8Array, at: number, text: string) => { for (let i = 0; i < text.length; i++) if (b[at + i] !== text.charCodeAt(i)) return false; return true }
/** True for a `RIFF`…`WEBP` container (any flavour); `webpLosslessSize` checks the flavour. */
const isWebp = (b: Uint8Array) => b.length >= 12 && ascii(b, 0, 'RIFF') && ascii(b, 8, 'WEBP')
/** The MIME type of a raster body's image bytes, by their signature. */
export const rasterMime = (image: Uint8Array): 'image/png' | 'image/webp' => (isWebp(image) ? 'image/webp' : 'image/png')
/**
 * The size a simple lossless WebP declares: `RIFF` + u32 size + `WEBP` + `VP8L` + u32 chunk size + 0x2f + 14-bit
 * `w − 1`, 14-bit `h − 1`, 1 alpha bit, 3-bit version 0. The one `VP8L` chunk must fill the file, which rules out the
 * extended container (`VP8X`: metadata, animation) and lossy data (`VP8 `). Reads the header only.
 */
export function webpLosslessSize(b: Uint8Array): { w: number; h: number } {
  if (b.length < 25 || !isWebp(b)) throw new RasterBodyError('signature')
  const v = new DataView(b.buffer, b.byteOffset, b.byteLength)
  if (!ascii(b, 12, 'VP8L') || b[20] !== 0x2f) throw new RasterBodyError('webp-lossless')
  const chunk = v.getUint32(16, true)
  if (v.getUint32(4, true) !== b.length - 8 || chunk + (chunk & 1) !== b.length - 20) throw new RasterBodyError('webp-length')
  const bits = v.getUint32(21, true)
  if (bits >>> 29 !== 0) throw new RasterBodyError('webp-version')
  return { w: (bits & 0x3fff) + 1, h: ((bits >>> 14) & 0x3fff) + 1 }
}

export function encodeRasterBody(w: number, h: number, png: Uint8Array): Uint8Array {
  const out = new Uint8Array(12 + png.length), v = new DataView(out.buffer)
  v.setUint32(0, w, true); v.setUint32(4, h, true); v.setUint32(8, png.length, true); out.set(png, 12)
  return out
}

/** `webp`: the session's HELLO listed `RASTER_WEBP_FEATURE`, so a lossless WebP is accepted as well as a PNG. */
export function decodeRasterBody(body: Uint8Array, opts: { maxRgbaBytes?: number; webp?: boolean } = {}): { w: number; h: number; png: Uint8Array } {
  if (body.length < 12) throw new RasterBodyError('truncated')
  const v = new DataView(body.buffer, body.byteOffset, body.byteLength)
  const w = v.getUint32(0, true), h = v.getUint32(4, true), len = v.getUint32(8, true)
  if (len !== body.length - 12) throw new RasterBodyError('length')
  const png = body.subarray(12)
  let iw: number, ih: number
  if (opts.webp && isWebp(png)) ({ w: iw, h: ih } = webpLosslessSize(png))
  else {
    if (png.length < 33 || SIG.some((b, i) => png[i] !== b)) throw new RasterBodyError('signature')
    const p = new DataView(png.buffer, png.byteOffset, png.byteLength)
    if (p.getUint32(8) !== 13 || String.fromCharCode(...png.subarray(12, 16)) !== 'IHDR') throw new RasterBodyError('ihdr')
    iw = p.getUint32(16); ih = p.getUint32(20)
  }
  if (iw !== w || ih !== h || w < 1 || h < 1) throw new RasterBodyError('ihdr-size')
  if (w * h * 4 > (opts.maxRgbaBytes ?? UNIT_RASTER_DECODED_CAP)) throw new RasterBodyError('decoded-cap')
  return { w, h, png }
}

/** PNG chunk types in order (tests assert metadata-free output). */
export function pngChunkTypes(png: Uint8Array): string[] {
  const out: string[] = [], v = new DataView(png.buffer, png.byteOffset, png.byteLength)
  for (let at = 8; at + 8 <= png.length;) { const len = v.getUint32(at); out.push(String.fromCharCode(...png.subarray(at + 4, at + 8))); at += 12 + len }
  return out
}
