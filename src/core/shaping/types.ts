/**
 * Text shaping with HarfBuzz: the types the rest of the library sees. Nothing here imports the engine, so the
 * shaper (and its WebAssembly) loads only for a host that asks for it (`PaintOptions.shaping`).
 */

/** One font file the shaper may use. */
export interface ShapingFontSource {
  /** The family name documents ask for, matched without regard to case. */
  family: string
  bold?: boolean
  italic?: boolean
  /** The font file: TrueType or OpenType (not WOFF/WOFF2). */
  data: ArrayBuffer | Uint8Array
}

export interface ShapingOptions {
  /**
   * Fonts to shape and draw with. Text in a family that has no font here (and none embedded in the document) is
   * measured and drawn by the browser, as without shaping.
   */
  fonts?: ShapingFontSource[]
  /**
   * Family names that use another family's fonts, for example `{ Calibri: 'Carlito' }`. An alias comes before a font
   * the document embeds under the aliased name; a font given in `fonts` under that name comes before both.
   */
  aliases?: Record<string, string>
  /** Families tried in order for characters the text's own font lacks. */
  fallback?: string[]
  /**
   * Use the fonts embedded in the document (default true). They are used whether or not a `registerFont` adapter
   * registered them for the browser; false keeps the document's fonts from the shaper altogether.
   */
  embedded?: boolean
}

/** What a run of text is set in. `features` and `simpleFeatures` are comma-separated OpenType settings (`kern=0`). */
export interface ShapeStyle {
  fontFamily: string
  fontSizePt: number
  bold: boolean
  italic: boolean
  /** Applied to every script. */
  features?: string
  /** Applied to Latin, Greek and Cyrillic text only: Word's kerning and ligature settings do not govern other scripts. */
  simpleFeatures?: string
  /** BCP 47 language of the text, for language-specific forms. */
  lang?: string
  /**
   * Space added after each cluster that advances, pt (negative tightens). Glyphs keep the forms they have unspaced,
   * so joined scripts stay joined in shape and only move apart.
   */
  letterSpacingPt?: number
}

export type ShapeDirection = 'ltr' | 'rtl'

/** Shaped text, positioned from its left edge on the baseline. Opaque to callers: pass it back to `paint`. */
export interface ShapedText {
  /** Advance width, px. */
  width: number
}

export interface ShaperFontBox {
  /** The font's hhea ascender, descender (positive) and line gap, px. */
  ascent: number
  descent: number
  gap: number
}

export interface TextShaper {
  /** Whether this family and variant has a font the shaper can use. */
  covers(style: Pick<ShapeStyle, 'fontFamily' | 'bold' | 'italic'>): boolean
  /**
   * Shape `text`. Undefined when the shaper cannot draw all of it (no font for the family, a character no font
   * here has, a colour glyph): the caller then measures and draws that text with the canvas.
   *
   * `direction` is the base direction of text shaped on its own, or the embedding level of each UTF-16 unit when the
   * text is a piece of a paragraph whose levels the caller resolved with `levels`.
   */
  shape(text: string, style: ShapeStyle, direction?: ShapeDirection | Uint8Array): ShapedText | undefined
  /**
   * The embedding level of each UTF-16 unit of a paragraph (UAX #9, before the line rules L1 and L2). Undefined when
   * the text is left to right throughout, so needs no ordering. Optional: without it, Word lines are not ordered by
   * the bidi algorithm.
   */
  levels?(text: string, direction: ShapeDirection): Uint8Array | undefined
  /**
   * Draw the shaped glyphs, left edge at `x` on the baseline `y`: filled with the context's fill style, or with
   * `mode` `'stroke'` outlined with its stroke style and line settings.
   */
  paint(ctx: CanvasRenderingContext2D, shaped: ShapedText, x: number, y: number, mode?: 'fill' | 'stroke'): void
  /**
   * Where each UTF-16 unit of shaped text stands: two numbers a unit, the x of its leading edge and of its trailing
   * edge, px from the text's left edge. A left-to-right unit leads on its left, a right-to-left one on its right.
   * Edges are those of the unit's cluster, split evenly between the graphemes of a cluster that holds several (a
   * ligature); the units of one grapheme share its edges. Letter spacing after a cluster belongs to it. Undefined
   * for text this shaper did not shape. Optional: without it, carets are placed in proportion to the text's width.
   */
  carets?(shaped: ShapedText): Float32Array | undefined
  /** The family's own line metrics; undefined when the shaper has no font for it. */
  fontBox(style: Pick<ShapeStyle, 'fontFamily' | 'bold' | 'italic' | 'fontSizePt'>): ShaperFontBox | undefined
  /** Ink extent of shaped text above and below the baseline, px. */
  inkBox(shaped: ShapedText): { ascent: number; descent: number }
  /** Release the shaper's fonts. */
  dispose(): void
}

/** A family or font the shaper was given but could not use. */
export interface ShapingDiagnostic {
  kind: 'shaping-unavailable' | 'shaping-font-refused'
  family?: string
  message: string
}
