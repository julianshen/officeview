/**
 * Finding the equations of a DrawingML equation Choice (`mc:Choice Requires="a14"`). The text parser reads only an
 * `a14:m` wrapper in the a14 namespace holding Office Math elements; a Choice counts as an equation Choice only when it
 * holds one such equation, and it may replace its saved fallback only when every equation it holds was read.
 */
import { orderedChildren, orderedElementNamespaceUri, type XmlNode } from '../core/xml'
import { OFFICE_MATH_NS } from '../docx/math-text'
import type { DrawingMathRun } from './text'

const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const SEARCH_DEPTH_LIMIT = 128

/** The equations of an `a14:m` element: its top-level `m:oMath` / `m:oMathPara` children, in order (none outside the a14 namespace). */
export function a14MathEquations(a14m: XmlNode): DrawingMathRun[] {
  const uri = orderedElementNamespaceUri(a14m)
  if (uri !== undefined && uri !== A14_NS) return []
  const out: DrawingMathRun[] = []
  for (const [name, node] of orderedChildren(a14m)) {
    if (name !== 'oMath' && name !== 'oMathPara') continue
    const equationUri = orderedElementNamespaceUri(node)
    if (equationUri === undefined || OFFICE_MATH_NS.has(equationUri)) out.push({ node, name })
  }
  return out
}

/** Whether `choice` holds an equation the text parser reads: an `a14:m` (in the a14 namespace) with an Office Math equation. */
export function holdsDrawingEquation(choice: XmlNode): boolean {
  const holds = (parent: XmlNode, depth: number): boolean => depth <= SEARCH_DEPTH_LIMIT && orderedChildren(parent)
    .some(([name, node]) => name !== '#text' && ((name === 'm' && a14MathEquations(node).length > 0) || holds(node, depth + 1)))
  return holds(choice, 0)
}

/**
 * How many equations `choice` holds, read loosely: every `oMath` / `oMathPara` element by local name, whatever its
 * namespace or wrapper (an `oMath` inside an `oMathPara` is part of it). Infinity past the search depth: a Choice too
 * deep to count is never complete.
 */
export function choiceEquationCount(choice: XmlNode): number {
  const count = (parent: XmlNode, depth: number): number => {
    if (depth > SEARCH_DEPTH_LIMIT) return Infinity
    let n = 0
    for (const [name, node] of orderedChildren(parent)) {
      if (name === '#text') continue
      n += name === 'oMath' || name === 'oMathPara' ? 1 : count(node, depth + 1)
    }
    return n
  }
  return count(choice, 0)
}
