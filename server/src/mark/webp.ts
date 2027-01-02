/**
 * Lossless WebP for page images and sheet tiles (a session whose HELLO listed `raster-webp@1`).
 *
 * The encoder is libwebp compiled to WebAssembly (`@jsquash/webp`), not the canvas backend's: it takes straight RGBA
 * (a canvas premultiplies, which changes pixels that are not opaque), it lets the effort be chosen, and it runs in a
 * Bun worker. `exact` keeps the colour of fully transparent pixels, so the decoded RGBA equals the input byte for byte.
 */
import encode from '@jsquash/webp/encode'
import { webpLosslessSize } from '../../../src/stream/raster'

/**
 * [call] libwebp `method` 0 (its fastest) with `quality` 80. For lossless data `quality` is effort, and above 75 the
 * encoder looks back over the whole image for repeats instead of 16 rows, which is what finds the repeated visible
 * mark and repeated letter shapes. Measured on real pages and tiles (`scripts/stream-compress/README.md`): close to
 * the size of method 4 on tiles at under half its time.
 */
export const WEBP_OPTIONS = Object.freeze({ lossless: 1, method: 0, quality: 80, exact: 1 })

/** `rgba`: straight (not premultiplied) RGBA, `w × h × 4` bytes. The result is a simple `VP8L` file of that size. */
export async function encodeWebpLossless(w: number, h: number, rgba: Uint8ClampedArray | Uint8Array): Promise<Uint8Array> {
  if (!Number.isSafeInteger(w) || !Number.isSafeInteger(h) || w <= 0 || h <= 0 || w > 16383 || h > 16383 || rgba.length !== w * h * 4) throw new Error('Invalid RGBA for encodeWebpLossless')
  const data = new Uint8ClampedArray(rgba.buffer, rgba.byteOffset, rgba.length)
  const out = new Uint8Array(await encode({ data, width: w, height: h, colorSpace: 'srgb' } as ImageData, WEBP_OPTIONS))
  // Fail closed: only the simple lossless container of the right size leaves here (no metadata chunk can ride along).
  const size = webpLosslessSize(out)
  if (size.w !== w || size.h !== h) throw new Error('encodeWebpLossless: size mismatch')
  return out
}
