/**
 * What layout needs from the equation package, in officeview's own types, shared by every format that draws equations.
 * Layout is public API and the equation package is bundled, not published, so nothing reachable from the published
 * declarations may name it: `docx/math-font.ts` supplies the package's functions, and tsc checks they satisfy these shapes.
 */
import type { XmlNode } from './xml'

/** One laid-out equation line: the members layout places it by. */
export interface MathBoxLike {
  readonly width: number
  readonly ascent: number
  readonly descent: number
  /** The index of the equation (within its element) this line belongs to. */
  readonly equation: number
  /** The line's left edge within the display width; set only for display lines placed by the package. */
  readonly x?: number
}

/** An equation element laid out: its lines and, for an `m:oMathPara`, its justification. */
export interface MathLayoutLike {
  readonly jc?: 'left' | 'right' | 'center' | 'centerGroup'
  readonly lines: readonly MathBoxLike[]
}

/** Laying out an element at `fontSize` px: inline, or display within `width` px. */
export interface MathLayoutOptionsLike {
  fontSize: number
  unitsPerPoint: number
  display: boolean
  width?: number
}

/**
 * The math context layout is given once the math font is loaded (`mathContextFor` in `docx/math-font.ts`).
 * `layoutEquation` is undefined when the package refuses the element (its runs then keep their linear text).
 * `draw` takes only boxes this same context's `layoutEquation` returned (a method, so the package's own box type
 * stands in for `MathBoxLike` there).
 */
export interface MathContextLike {
  layoutEquation(node: XmlNode, name: 'oMath' | 'oMathPara', options: MathLayoutOptionsLike): MathLayoutLike | undefined
  draw(ctx: CanvasRenderingContext2D, box: MathBoxLike, x: number, baselineY: number, options?: { color?: string }): void
  /**
   * The math font's line metrics at `fontSize` px, for the line an equation sits on: `above` is its line gap plus
   * ascender, `below` its descender, `leading` what an equation's ink keeps clear above it (the font's MathLeading).
   */
  lineMetrics?(fontSize: number): { above: number; below: number; leading: number }
}
