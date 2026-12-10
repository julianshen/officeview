/** Matrix (m:m): plan rulings 3–6. */
import { describe, expect, it } from 'vitest'
import { LAYOUT_LIMITS } from '../src/index'
import { box, k, lay, oMath, part, r, reason } from './helpers/layout'

/** A matrix from rows of cell bodies, with optional `m:mPr` children. */
const matrix = (rows: string[][], pr = '') =>
  `<m:m>${pr ? `<m:mPr>${pr}</m:mPr>` : ''}${rows.map(row => `<m:mr>${row.map(c => `<m:e>${c}</m:e>`).join('')}</m:mr>`).join('')}</m:m>`
const val = (name: string, v: string | number) => `<m:${name} m:val="${v}"/>`
const mcs = (...cols: [number, string][]) => `<m:mcs>${cols.map(([n, jc]) => `<m:mc><m:mcPr>${val('count', n)}${val('mcJc', jc)}</m:mcPr></m:mc>`).join('')}</m:mcs>`
const em = 1000
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent

describe('matrix', () => {
  it('m lays out; a 2×2 matrix puts r0c0 left of r0c1 and above r1c0', () => {
    expect(reason(oMath(matrix([[r('a')]])))).toBe('ok')
    const b = box(matrix([[r('a'), r('b')], [r('c'), r('d')]]))
    const [a, bb, c] = ['0:m.r0c0', '0:m.r0c1', '0:m.r1c0'].map(p => part(b, p))
    expect(a.x + a.width).toBeLessThan(bb.x)
    expect(bottom(a)).toBeLessThan(top(c))
    expect(a.x + a.width / 2).toBeCloseTo(c.x + c.width / 2, 9)
    expect(a.y).toBeCloseTo(bb.y, 9)
  })

  it('mcJc left/center/right align a narrow cell in a wide column', () => {
    const rows = [[r('a')], [r('wwww')]]
    const at = (jc: string) => {
      const b = box(matrix(rows, mcs([1, jc])))
      return { cell: part(b, '0:m.r0c0'), wide: part(b, '0:m.r1c0') }
    }
    const left = at('left'), center = at('center'), right = at('right')
    expect(left.cell.x).toBeCloseTo(left.wide.x, 9)
    expect(center.cell.x + center.cell.width / 2).toBeCloseTo(center.wide.x + center.wide.width / 2, 9)
    expect(right.cell.x + right.cell.width).toBeCloseTo(right.wide.x + right.wide.width, 9)
  })

  it('column gap: rules 0, 1, 2 give 1, 1.5, 2 em; rule 3 gives cGp twips; rule 4 gives cGp half-ems', () => {
    const gap = (pr: string) => {
      const b = box(matrix([[r('a'), r('b')]], pr))
      const a = part(b, '0:m.r0c0'), bb = part(b, '0:m.r0c1')
      return bb.x - (a.x + a.width)
    }
    expect(gap('')).toBeCloseTo(em, 9)
    expect(gap(val('cGpRule', 1))).toBeCloseTo(1.5 * em, 9)
    expect(gap(val('cGpRule', 2))).toBeCloseTo(2 * em, 9)
    expect(gap(val('cGpRule', 3) + val('cGp', 1440))).toBeCloseTo(72, 9)
    expect(gap(val('cGpRule', 4) + val('cGp', 3))).toBeCloseTo(1.5 * em, 9)
  })

  it('cSp is a minimum column width', () => {
    const b = box(matrix([[r('a'), r('b')]], val('cSp', 20000)))
    const a = part(b, '0:m.r0c0'), bb = part(b, '0:m.r0c1')
    expect(a.x + a.width / 2).toBeCloseTo(500, 9)
    expect(bb.x + bb.width / 2).toBeCloseTo(1000 + em + 500, 9)
  })

  it('row pitch: rule 0 is one font line; rule 2 two; rule 4 rSp half-lines; rule 3 puts baselines rSp twips apart', () => {
    // As Word sets it (layout-row-pitch.test.ts has the measurements): a line is hhea ascender + descender + lineGap.
    const rows = [[r('a')], [r('b')]]
    const pitch = (pr: string) => {
      const b = box(matrix(rows, pr))
      return part(b, '0:m.r1c0').y - part(b, '0:m.r0c0').y
    }
    const line = 762 + 238 + 250
    expect(pitch('')).toBeCloseTo(line, 9)
    expect(pitch(val('rSpRule', 2))).toBeCloseTo(2 * line, 9)
    expect(pitch(val('rSpRule', 4) + val('rSp', 3))).toBeCloseTo(1.5 * line, 9)
    expect(pitch(val('rSpRule', 3) + val('rSp', 400))).toBeCloseTo(20, 9)
  })

  it('baseJc center centres on the axis; top and bottom put that row on the baseline', () => {
    const rows = [[r('a')], [r('b')], [r('c')]]
    const center = box(matrix(rows))
    expect((top(part(center, '0:m.r0c0')) + bottom(part(center, '0:m.r2c0'))) / 2).toBeCloseTo(-k('AxisHeight'), 9)
    expect(part(box(matrix(rows, val('baseJc', 'top'))), '0:m.r0c0').y).toBeCloseTo(0, 9)
    expect(part(box(matrix(rows, val('baseJc', 'bottom'))), '0:m.r2c0').y).toBeCloseTo(0, 9)
  })

  it('empty cells are zero size and keep the grid', () => {
    const b = box(matrix([[r('a'), ''], ['', r('d')]]))
    expect(part(b, '0:m.r0c1').width).toBe(0)
    expect(part(b, '0:m.r1c1').x).toBeGreaterThan(part(b, '0:m.r1c0').x)
    expect([b.width, b.ascent, b.descent, ...b.items.flatMap(i => [i.x, i.y])].every(Number.isFinite)).toBe(true)
  })

  it('a 100 × 25 matrix and a 25 × 100 matrix lay out within LAYOUT_LIMITS', () => {
    for (const [rows, cols] of [[100, 25], [25, 100]]) {
      const grid = Array.from({ length: rows }, () => Array.from({ length: cols }, () => r('a')))
      const out = lay(oMath(matrix(grid)), { parts: false })
      const line = out.lines[0]
      expect(line.items.length).toBe(rows * cols)
      expect(line.items.length).toBeLessThanOrEqual(LAYOUT_LIMITS.drawItems)
      expect([line.width, line.ascent, line.descent].every(Number.isFinite)).toBe(true)
    }
  })
})
