/**
 * Loads the HarfBuzz shaper on demand. This module is safe to import eagerly: the engine (and its WebAssembly)
 * is fetched by the first call that asks for shaping, and shared by every document after.
 */
import type { ShapingDiagnostic, ShapingOptions, TextShaper } from './types'

export type { ShaperCacheLimits } from './engine'
export type { ShapeDirection, ShapedText, ShapeStyle, ShaperFontBox, ShapingDiagnostic, ShapingFontSource, ShapingOptions, TextShaper } from './types'

export interface ShapingEmbeddedFont { family: string; variant: 'regular' | 'bold' | 'italic' | 'boldItalic'; bytes: Uint8Array }

export interface ShaperLease {
  shaper?: TextShaper
  diagnostics: ShapingDiagnostic[]
  /** Bytes of the font files the shaper holds a copy of; 0 without a shaper. */
  fontBytes: number
  /** Font files the shaper holds; 0 without a shaper. */
  faces: number
  dispose: () => void
}

let engine: Promise<typeof import('./engine')> | undefined

/**
 * A shaper for one document: the host's fonts, then the document's embedded ones. When the engine cannot load
 * (no WebAssembly, a blocked fetch) the lease has no shaper and says why; text is then drawn by the canvas.
 * `cache` bounds what the shaper keeps, for a viewer that accounts for its memory.
 */
export async function loadShaper(options: ShapingOptions, embedded?: ShapingEmbeddedFont[], cache?: import('./engine').ShaperCacheLimits): Promise<ShaperLease> {
  try {
    engine ??= import('./engine')
    const { createShaper } = await engine
    const { shaper, diagnostics, fontBytes, faces } = createShaper({ options, ...(embedded ? { embedded } : {}), ...(cache ? { cache } : {}) })
    return { shaper, diagnostics, fontBytes, faces, dispose: () => shaper.dispose() }
  } catch (error) {
    // A failed load is not remembered: the next document tries again.
    engine = undefined
    return { diagnostics: [{ kind: 'shaping-unavailable', message: error instanceof Error ? error.message : String(error) }], fontBytes: 0, faces: 0, dispose: () => {} }
  }
}
