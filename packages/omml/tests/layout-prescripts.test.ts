/** Pre-scripts (m:sPre): plan ruling 12. */
import { describe, expect, it } from 'vitest'
import { box, k, oMath, part, r, reason, stix, glyphOf } from './helpers/layout'

const pre = (lo: string, hi: string, b: string) => `<m:sPre><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup><m:e>${b}</m:e></m:sPre>`
const subSup = (b: string, lo: string, hi: string) => `<m:sSubSup><m:e>${b}</m:e><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup></m:sSubSup>`

describe('pre-scripts', () => {
  it('sPre lays out', () => {
    expect(reason(oMath(pre(r('a'), r('b'), r('X'))))).toBe('ok')
  })

  it('pre-scripts sit left of the base: sup above, sub below', () => {
    const b = box(pre(r('a'), r('b'), r('X')))
    const base = part(b, '0:sPre.base'), lo = part(b, '0:sPre.sub'), hi = part(b, '0:sPre.sup')
    expect(lo.x + lo.width).toBeLessThanOrEqual(base.x + 1e-9)
    expect(hi.x + hi.width).toBeLessThanOrEqual(base.x + 1e-9)
    expect(hi.y).toBeLessThan(0)
    expect(lo.y).toBeGreaterThan(0)
  })

  it('swapping sub and sup in the tree swaps their vertical order', () => {
    const a = box(pre(r('a'), r('b'), r('X')))
    const b = box(pre(r('b'), r('a'), r('X')))
    expect(part(a, '0:sPre.sub').y).toBeGreaterThan(part(a, '0:sPre.sup').y)
    const glyphY = (bx: ReturnType<typeof box>, cp: number) => bx.items.find(i => i.kind === 'glyph' && i.glyphId === stix().scriptVariant(glyphOf(cp), 1))!.y
    expect(glyphY(a, 0x1d44e)).toBeGreaterThan(glyphY(a, 0x1d44f))
    expect(glyphY(b, 0x1d44e)).toBeLessThan(glyphY(b, 0x1d44f))
  })

  it('shifts equal sSubSup on the same base', () => {
    const p = box(pre(r('a'), r('b'), r('X', 'p')))
    const s = box(subSup(r('X', 'p'), r('a'), r('b')))
    expect(part(p, '0:sPre.sub').y).toBeCloseTo(part(s, '0:sSubSup.sub').y, 9)
    expect(part(p, '0:sPre.sup').y).toBeCloseTo(part(s, '0:sSubSup.sup').y, 9)
  })

  it('the scripts are right-aligned against the base and SpaceAfterScript precedes them', () => {
    // Upright X has no left-corner kerns in STIX, so the scripts end exactly at the base.
    expect(stix().mathKern(glyphOf(0x58), 'topLeft', 0)).toBe(0)
    expect(stix().mathKern(glyphOf(0x58), 'bottomLeft', 0)).toBe(0)
    const b = box(pre(r('a'), r('bbb'), r('X', 'p')))
    const base = part(b, '0:sPre.base'), lo = part(b, '0:sPre.sub'), hi = part(b, '0:sPre.sup')
    expect(lo.x + lo.width).toBeCloseTo(base.x, 9)
    expect(hi.x + hi.width).toBeCloseTo(base.x, 9)
    expect(Math.min(lo.x, hi.x)).toBeCloseTo(k('SpaceAfterScript'), 9)
    expect(b.width).toBeCloseTo(base.x + base.width, 9)
  })
})
