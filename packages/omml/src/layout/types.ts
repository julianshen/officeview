/** Public layout types, limits, and the internal box every construct builds. */
import type { MathFont } from '../font/font.js'
import type { MathSettings } from '../settings.js'
import type { MathTree } from '../tree.js'

/** One thing to paint, in caller units relative to the box origin (left end of the baseline, y down). */
export type DrawItem =
  /** `x`, `y`: the glyph origin on its baseline. `scale` maps font units to caller units. */
  | { kind: 'glyph'; glyphId: number; x: number; y: number; scale: number }
  /** `x`, `y`: the top-left corner. */
  | { kind: 'rule'; x: number; y: number; w: number; h: number }
  /**
   * A straight stroke `thickness` thick, centred on the segment from (x, y) to (x + w, y + h). `w` and `h` are signed;
   * the fields match `rule`'s so code that offsets or checks rules handles lines unchanged.
   */
  | { kind: 'line'; x: number; y: number; w: number; h: number; thickness: number }

/** A named rectangle for tests and tooling. `y` is its baseline; paths look like `0:frac.num/1:run`. */
export type LayoutPart = { path: string; x: number; y: number; width: number; ascent: number; descent: number }

export type MathBox = {
  width: number
  ascent: number
  descent: number
  items: DrawItem[]
  font: MathFont
  parts?: LayoutPart[]
  /** The index of the equation this line belongs to. */
  equation: number
  /** The line's left edge within `options.width`; set only for display lines when a width was given. */
  x?: number
  /** Where a display line may break: the x of each break opportunity. */
  breaks?: number[]
}

/** One or more lines per equation (`oMath` has one equation; `oMathPara` one per `m:oMath`). */
export type MathLayout = { display: boolean; jc?: MathTree['jc']; lines: MathBox[] }

export type LayoutOptions = {
  font: MathFont
  /** The em size in the caller's units; every length in the result is in those units. */
  fontSize: number
  /** Display style; defaults to `tree.kind === 'oMathPara'`. */
  display?: boolean
  /** Document math settings (every field is checked). */
  settings?: MathSettings
  /** Caller units per typographic point, for settings measured in twips or points. Default 1. */
  unitsPerPoint?: number
  /** The available line width for display equations, in caller units: lines are placed (and broken) within it. */
  width?: number
  /** Include `parts` on every box. */
  parts?: boolean
}

export type LayoutRefusal = {
  refused: true
  reason: 'invalid-option' | 'layout-unsupported' | 'missing-glyph' | 'font-glyph' | 'bad-assembly' | 'layout-too-large'
  detail: string
}

export const LAYOUT_LIMITS = Object.freeze({
  /** Draw items across one layout call. */
  drawItems: 100_000,
  /** Parts in one stretched glyph assembly. */
  assemblyParts: 1_000,
  /** Layout work units across one call: atoms placed, part paths built and part records copied. */
  work: 1_000_000,
} as const)

export type AtomClass = 'ord' | 'op' | 'bin' | 'rel' | 'open' | 'close' | 'punct' | 'inner'

export type Style = {
  level: 0 | 1 | 2
  display: boolean
  cramped: boolean
  /** Inside a function name: runs without `m:sty` are upright. */
  upright?: boolean
  /**
   * Inside a display equation, outside scripts and limits. Word keeps fractions full size here: a fraction nested in
   * a fraction, or set in a matrix cell, does not shrink its parts as one in running text does.
   */
  block?: boolean
}

/** An internal box: own draws plus placed children (flattened once at the end), and parts already relative to it. */
export type Box = {
  width: number
  ascent: number
  descent: number
  cls: AtomClass
  /** Spacing class at the left and right edges when they differ from `cls` (a delimiter spaces like its fences). */
  edges?: { left: AtomClass; right: AtomClass }
  /** Italic correction of the last glyph, caller units. */
  italic: number
  /** Set when the box is exactly one glyph: for kerning and accent attachment. */
  glyph?: { id: number; scale: number }
  draws: DrawItem[]
  kids: { box: Box; x: number; y: number }[]
  parts: LayoutPart[]
}

export class LayoutError extends Error {
  constructor(readonly reason: LayoutRefusal['reason'], readonly detail: string) {
    super(detail)
  }
}

export const emptyBox = (cls: AtomClass = 'ord'): Box => ({ width: 0, ascent: 0, descent: 0, cls, italic: 0, draws: [], kids: [], parts: [] })
