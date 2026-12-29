/** The server's CanvasBackend (§9.2): @napi-rs/canvas with the pinned pack
 * registered and every handed-out 2-D context font-pinned (Task 4 note). */
import { GlobalFonts } from '@napi-rs/canvas'
import { napiBackend } from '../../scripts/stream-s1/napi-backend'
import type { CanvasBackend, CanvasLike } from '../../src/core/canvas-backend'
import { cjkScripts, type CjkScript } from './cjk-fonts'
import { loadPack, pinFonts, registerPack, resetPinned } from './fonts'
import type { Pack } from '../../scripts/stream-s1/fontpack-lock'

/** A canvas whose 2-D context view pins fonts: alias families always; with `packOnly`, every family (Task 14). */
export function pinCanvas<T extends CanvasLike>(canvas: T, pack: Pack, pin: { packOnly?: boolean } = {}): T {
  const native = (canvas as unknown as { getContext(kind: string, o?: unknown): object }).getContext.bind(canvas)
  const cache = new Map<string, object>()
  // The canvas itself stays native (drawImage/createPattern need the real
  // object); only its 2-D context view pins fonts.
  ;(canvas as unknown as { getContext(kind: string, o?: unknown): unknown }).getContext = (kind: string, o?: unknown) => {
    const ctx = native(kind, o)
    if (kind !== '2d' || !ctx) return ctx
    let view = cache.get(kind)
    if (!view) { view = pinFonts(ctx, pack, pin); cache.set(kind, view) }
    return view
  }
  // Resizing clears the context's state, so the view starts over with it.
  for (const side of ['width', 'height'] as const) {
    let owner: object | null = canvas
    while (owner && !Object.getOwnPropertyDescriptor(owner, side)) owner = Object.getPrototypeOf(owner) as object | null
    const own = owner && Object.getOwnPropertyDescriptor(owner, side)
    if (!own?.get || !own.set) continue
    Object.defineProperty(canvas, side, {
      configurable: true, enumerable: true,
      get: () => own.get!.call(canvas) as number,
      set: (value: number) => { own.set!.call(canvas, value); for (const view of cache.values()) resetPinned(view) },
    })
  }
  return canvas
}

export function serverBackend(pack: Pack = loadPack()): CanvasBackend {
  registerPack(GlobalFonts, pack)
  return { ...napiBackend, name: '@napi-rs/canvas+pack', createCanvas: (w, h) => pinCanvas(napiBackend.createCanvas(w, h), pack) }
}

/**
 * The show path's backend (piece 4 Task 14 ruling): `backend`'s canvases with fonts resolved through the pack
 * only — an alias to its pack face, a generic to its pack family, an unknown family to the pack's fallback, never
 * a host face — so layers, keyframes and Morph assets never depend on the host's installed fonts. Units, print
 * and notes keep alias-only pinning (a follow-up: `docs/validation/streaming-s3-p4.md`).
 */
export function showBackend(backend: CanvasBackend, pack: Pack = loadPack()): CanvasBackend {
  return { ...backend, name: `${backend.name}+pack-only`, createCanvas: (w, h) => pinCanvas(backend.createCanvas(w, h), pack, { packOnly: true }) }
}

/** Two characters of each script: on a host without the script both are the same empty box. */
const SCRIPT_PAIRS: Readonly<Record<CjkScript, readonly [string, string]>> = { han: ['直', '骨'], kana: ['あ', 'の'], hangul: ['한', '국'] }
const scriptsDrawn = new WeakMap<CanvasBackend, Map<CjkScript, boolean>>()
/** Whether this host has glyphs for the Chinese, Japanese and Korean characters of `text`, script by script. */
export function drawsCjk(backend: CanvasBackend, text: string): boolean {
  let known = scriptsDrawn.get(backend)
  if (!known) scriptsDrawn.set(backend, known = new Map())
  for (const script of cjkScripts(text)) {
    let draws = known.get(script)
    if (draws === undefined) {
      const [a, b] = SCRIPT_PAIRS[script].map((ch) => {
        const ctx = backend.createCanvas(40, 40).getContext('2d')!
        ctx.font = '24px "Carlito"'
        ctx.fillText(ch, 6, 30)
        return Bun.hash(ctx.getImageData(0, 0, 40, 40).data)
      })
      known.set(script, draws = a !== b)
    }
    if (!draws) return false
  }
  return true
}
