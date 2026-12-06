/**
 * What Word layout needs from the equation package, in officeview's own types. Layout is public API and
 * the equation package is bundled, not published, so nothing reachable from the published declarations may name it:
 * `math-font.ts` supplies the package's functions, and tsc checks they satisfy these shapes.
 */
import type { XmlNode } from '../core/xml'

/** One laid-out equation line: the members layout places it by. */
export interface DocxMathBox {
  readonly width: number
  readonly ascent: number
  readonly descent: number
  /** The index of the equation (within its element) this line belongs to. */
  readonly equation: number
  /** The line's left edge within the display width; set only for display lines placed by the package. */
  readonly x?: number
}

/** An equation element laid out: its lines and, for an `m:oMathPara`, its justification. */
export interface DocxMathLayout {
  readonly jc?: 'left' | 'right' | 'center' | 'centerGroup'
  readonly lines: readonly DocxMathBox[]
}

/** Laying out an element at `fontSize` px: inline, or display within `width` px. */
export interface DocxMathLayoutOptions {
  fontSize: number
  unitsPerPoint: number
  display: boolean
  width?: number
}

/**
 * The math context layout is given once the math font is loaded (`mathContextOf` in `math-font.ts`).
 * `layoutEquation` is undefined when the package refuses the element (its runs then keep their linear text).
 * `draw` takes only boxes this same context's `layoutEquation` returned (a method, so the package's own box type
 * stands in for `DocxMathBox` there).
 */
export interface DocxMathContext {
  layoutEquation(node: XmlNode, name: 'oMath' | 'oMathPara', options: DocxMathLayoutOptions): DocxMathLayout | undefined
  draw(ctx: CanvasRenderingContext2D, box: DocxMathBox, x: number, baselineY: number, options?: { color?: string }): void
}
