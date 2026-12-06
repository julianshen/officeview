/** The equation alternates of drawing shapes (`mathAlternate`, kept beside the saved picture by the parsers). */

/** The members of a PowerPoint or Excel shape this walk reads; group shapes carry their children. */
export interface MathAlternateHolder {
  mathAlternate?: unknown
  children?: Iterable<MathAlternateHolder>
}

/** Whether any shape, or any shape inside a group, keeps an equation Choice beside its saved picture. */
export function hasMathAlternates(shapes: Iterable<MathAlternateHolder>): boolean {
  for (const shape of shapes) {
    if (shape.mathAlternate !== undefined) return true
    if (shape.children && hasMathAlternates(shape.children)) return true
  }
  return false
}
