/**
 * What Word layout needs from the equation package, in officeview's own types. The shapes are defined in
 * `core/math-types.ts` (PowerPoint and Excel share them); these are Word's names for them. Layout is public API and
 * the equation package is bundled, not published, so nothing reachable from the published declarations may name it:
 * `math-font.ts` supplies the package's functions, and tsc checks they satisfy these shapes.
 */
import type { MathBoxLike, MathContextLike, MathLayoutLike, MathLayoutOptionsLike } from '../core/math-types'

export type DocxMathBox = MathBoxLike
export type DocxMathLayout = MathLayoutLike
export type DocxMathLayoutOptions = MathLayoutOptionsLike
export type DocxMathContext = MathContextLike
