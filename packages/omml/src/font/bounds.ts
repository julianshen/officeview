/**
 * Exact outline bounds, including cubic extrema, computed as fontTools' BoundsPen does (same formulas, same order),
 * so they agree with its oracle to the last bit in practice.
 */
import type { GlyphOutline } from './charstring.js'

export type GlyphBounds = { xMin: number; yMin: number; xMax: number; yMax: number }

const EPSILON = 1e-10

function solveQuadratic(a: number, b: number, c: number): number[] {
  if (Math.abs(a) < EPSILON) return Math.abs(b) < EPSILON ? [] : [-c / b]
  const dd = b * b - 4.0 * a * c
  if (dd < 0) return []
  const r = Math.sqrt(dd)
  return [(-b + r) / 2.0 / a, (-b - r) / 2.0 / a]
}

export function outlineBounds(outline: GlyphOutline): GlyphBounds | undefined {
  let box: GlyphBounds | undefined
  let cx = 0, cy = 0
  const add = (x: number, y: number) => {
    if (!box) box = { xMin: x, yMin: y, xMax: x, yMax: y }
    else {
      if (x < box.xMin) box.xMin = x
      if (y < box.yMin) box.yMin = y
      if (x > box.xMax) box.xMax = x
      if (y > box.yMax) box.yMax = y
    }
  }
  const inside = (x: number, y: number) => !!box && box.xMin <= x && x <= box.xMax && box.yMin <= y && y <= box.yMax
  for (const command of outline) {
    switch (command[0]) {
      case 'M': case 'L': add(command[1], command[2]); cx = command[1]; cy = command[2]; break
      case 'C': {
        const [, x2, y2, x3, y3, x4, y4] = command
        add(x4, y4)
        if (!inside(x2, y2) || !inside(x3, y3)) {
          // calcCubicParameters, then the roots of the first derivative in [0, 1).
          const ccx = (x2 - cx) * 3.0, ccy = (y2 - cy) * 3.0
          const bx = (x3 - x2) * 3.0 - ccx, by = (y3 - y2) * 3.0 - ccy
          const ax = x4 - cx - ccx - bx, ay = y4 - cy - ccy - by
          const roots = [...solveQuadratic(ax * 3.0, bx * 2.0, ccx).filter(t => t >= 0 && t < 1), ...solveQuadratic(ay * 3.0, by * 2.0, ccy).filter(t => t >= 0 && t < 1)]
          for (const t of roots) add(ax * t * t * t + bx * t * t + ccx * t + cx, ay * t * t * t + by * t * t + ccy * t + cy)
          add(cx, cy)
        }
        cx = x4
        cy = y4
        break
      }
      case 'Z': break
    }
  }
  return box
}
