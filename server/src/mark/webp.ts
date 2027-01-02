/**
 * Lossless WebP for page images and sheet tiles (a session whose HELLO listed `raster-webp@1`).
 *
 * The encoder is libwebp compiled to WebAssembly (`@jsquash/webp`), not the canvas backend's: it takes straight RGBA
 * (a canvas premultiplies, which changes pixels that are not opaque), it lets the effort be chosen, and it runs in a
 * Bun worker. `exact` keeps the colour of fully transparent pixels, so the decoded RGBA equals the input byte for byte.
 */
import { readFileSync } from 'node:fs'
import factory from '@jsquash/webp/codec/enc/webp_enc_simd.js'
import { defaultOptions } from '@jsquash/webp/meta.js'
import { webpLosslessSize } from '../../../src/stream/raster'

/**
 * [call] libwebp `method` 0 (its fastest) with `quality` 80. For lossless data `quality` is effort, and above 75 the
 * encoder looks back over the whole image for repeats instead of 16 rows, which is what finds the repeated visible
 * mark and repeated letter shapes. Measured on real pages and tiles (`scripts/stream-compress/README.md`): close to
 * the size of method 4 on tiles at under half its time.
 */
export const WEBP_OPTIONS = Object.freeze({ lossless: 1, method: 0, quality: 80, exact: 1 })

/**
 * The encoder's working memory is its WebAssembly heap, which grows to about 6.7 times the image's RGBA for one
 * encode at `WEBP_OPTIONS` (measured: 23 MiB for 816 × 1056, 88 MiB for 1632 × 2112, 198 MiB for 2448 × 3168; the
 * same at every `quality`, and with `low_memory`) and never shrinks. So this module owns the encoder instance
 * (`@jsquash/webp`'s own entry keeps one for the life of the process): an instance whose heap has grown past
 * `WEBP_HEAP_KEEP` is dropped after its encode, which frees the heap, and the next encode starts a new one (about
 * 2 ms; the compiled module is kept). A worker then holds a large heap only while it encodes a large image, which is
 * the time its admission charge (`webpEncodeEstimate` in mark-raster.ts) covers.
 */
export const WEBP_HEAP_KEEP = 32 * 1024 * 1024
/** Heap bytes per RGBA byte that one encode needs, rounded up from the measured 6.7. */
export const WEBP_HEAP_PER_RGBA = 7
interface Encoder { encode(data: Uint8ClampedArray, w: number, h: number, options: Record<string, number>): Uint8Array | null }
let compiled: WebAssembly.Module | undefined
let live: { encoder: Encoder; memory: WebAssembly.Memory | undefined } | undefined
let starts = 0
async function encoder(): Promise<NonNullable<typeof live>> {
  if (live) return live
  compiled ??= new WebAssembly.Module(readFileSync(new URL(import.meta.resolve('@jsquash/webp/codec/enc/webp_enc_simd.wasm'))))
  const wasm = compiled
  let memory: WebAssembly.Memory | undefined
  const instantiateWasm = (imports: WebAssembly.Imports, done: (instance: WebAssembly.Instance, module: WebAssembly.Module) => void) => {
    const instance = new WebAssembly.Instance(wasm, imports)
    memory = Object.values(instance.exports).find((x): x is WebAssembly.Memory => x instanceof WebAssembly.Memory)
    done(instance, wasm)
    return instance.exports
  }
  const made = await (factory as unknown as (o: object) => Promise<Encoder>)({ noInitialRun: true, instantiateWasm })
  starts++
  return (live = { encoder: made, memory })
}
/** Tests and stats: the live encoder's heap bytes (0 with none) and how many instances were started. */
export const webpEncoderState = () => ({ heapBytes: live?.memory?.buffer.byteLength ?? 0, starts })

/** `rgba`: straight (not premultiplied) RGBA, `w × h × 4` bytes. The result is a simple `VP8L` file of that size. */
export async function encodeWebpLossless(w: number, h: number, rgba: Uint8ClampedArray | Uint8Array): Promise<Uint8Array> {
  if (!Number.isSafeInteger(w) || !Number.isSafeInteger(h) || w <= 0 || h <= 0 || w > 16383 || h > 16383 || rgba.length !== w * h * 4) throw new Error('Invalid RGBA for encodeWebpLossless')
  const data = new Uint8ClampedArray(rgba.buffer, rgba.byteOffset, rgba.length)
  const e = await encoder()
  let out: Uint8Array
  try {
    const result = e.encoder.encode(data, w, h, { ...defaultOptions, ...WEBP_OPTIONS })
    if (!result) throw new Error('encodeWebpLossless: encoding error')
    out = new Uint8Array(result)
  } finally {
    // A failed encode may leave the heap in any state, and one with no readable heap cannot be bounded: drop both.
    if (live === e && (e.memory === undefined || e.memory.buffer.byteLength > WEBP_HEAP_KEEP)) live = undefined
  }
  // Fail closed: only the simple lossless container of the right size leaves here (no metadata chunk can ride along).
  const size = webpLosslessSize(out)
  if (size.w !== w || size.h !== h) throw new Error('encodeWebpLossless: size mismatch')
  return out
}
