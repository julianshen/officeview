/** Fractions: bar, noBar, skw, lin (MathML Core mfrac with the OpenType MATH constants). */
import { describe, expect, it } from 'vitest'
import { box, k, part, r } from './helpers/layout'

const frac = (num: string, den: string, type?: string) =>
  `<m:f>${type ? `<m:fPr><m:type m:val="${type}"/></m:fPr>` : ''}<m:num>${num}</m:num><m:den>${den}</m:den></m:f>`
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent
const glyphScales = (b: ReturnType<typeof box>) => b.items.flatMap(i => (i.kind === 'glyph' ? [i.scale] : []))
const finite = (b: ReturnType<typeof box>) =>
  [b.width, b.ascent, b.descent, ...b.items.flatMap(i => (i.kind === 'glyph' ? [i.x, i.y, i.scale] : [i.x, i.y, i.w, i.h]))].every(Number.isFinite)

describe('fraction', () => {
  it('bar: numerator above the rule, denominator below, rule on the axis', () => {
    for (const display of [false, true]) {
      const b = box(frac(r('a'), r('b')), { display })
      const num = part(b, '0:frac.num'), den = part(b, '0:frac.den'), rule = part(b, '0:frac.rule')
      const gapNum = k(display ? 'FractionNumDisplayStyleGapMin' : 'FractionNumeratorGapMin')
      const gapDen = k(display ? 'FractionDenomDisplayStyleGapMin' : 'FractionDenominatorGapMin')
      expect(bottom(num)).toBeLessThanOrEqual(top(rule) - gapNum + 1e-9)
      expect(top(den)).toBeGreaterThanOrEqual(bottom(rule) + gapDen - 1e-9)
      expect(rule.ascent + rule.descent).toBeCloseTo(k('FractionRuleThickness'), 9)
      expect((top(rule) + bottom(rule)) / 2).toBeCloseTo(-k('AxisHeight'), 9)
      const whole = part(b, '0:frac')
      expect(num.x + num.width / 2).toBeCloseTo(whole.x + whole.width / 2, 9)
      expect(den.x + den.width / 2).toBeCloseTo(whole.x + whole.width / 2, 9)
      expect(rule.width).toBeCloseTo(Math.max(num.width, den.width), 9)
      const items = b.items.filter(i => i.kind === 'rule')
      expect(items).toHaveLength(1)
    }
  })

  it('display style uses the DisplayStyle constants and full-size children; inline shrinks them a level', () => {
    const shift = (display: boolean) => -part(box(frac(r('a'), r('b')), { display }), '0:frac.num').y
    expect(shift(true)).toBeGreaterThanOrEqual(k('FractionNumeratorDisplayStyleShiftUp') - 1e-9)
    expect(shift(false)).toBeGreaterThanOrEqual(k('FractionNumeratorShiftUp') - 1e-9)
    expect(glyphScales(box(frac(r('a'), r('b')), { display: true }))).toEqual([1, 1])
    expect(glyphScales(box(frac(r('a'), r('b')), { display: false }))).toEqual([k('ScriptPercentScaleDown') / 100, k('ScriptPercentScaleDown') / 100])
  })

  it('noBar has no rule and keeps StackGapMin between num and den', () => {
    const b = box(frac(r('a'), r('b'), 'noBar'))
    expect(b.items.some(i => i.kind === 'rule')).toBe(false)
    expect(top(part(b, '0:frac.den')) - bottom(part(b, '0:frac.num'))).toBeGreaterThanOrEqual(k('StackGapMin') - 1e-9)
  })

  it('skw puts num up-left and den down-right of the slash', () => {
    const b = box(frac(r('a'), r('b'), 'skw'))
    const num = part(b, '0:frac.num'), den = part(b, '0:frac.den'), slash = part(b, '0:frac.slash')
    const centre = slash.x + slash.width / 2
    expect(num.x + num.width).toBeLessThanOrEqual(centre)
    expect(den.x).toBeGreaterThanOrEqual(centre)
    expect(den.x - (num.x + num.width)).toBeCloseTo(k('SkewedFractionHorizontalGap'), 9)
    // SkewedFractionVerticalGap is between the ink of the numerator's bottom and the denominator's top.
    expect(top(den) - bottom(num)).toBeCloseTo(k('SkewedFractionVerticalGap'), 9)
  })

  it('lin is one baseline: num, slash, den left to right at full size', () => {
    const b = box(frac(r('a'), r('b'), 'lin'))
    const num = part(b, '0:frac.num'), den = part(b, '0:frac.den')
    expect(num.y).toBe(0)
    expect(den.y).toBe(0)
    expect(den.x).toBeGreaterThan(num.x + num.width)
    expect(glyphScales(b)).toEqual([1, 1, 1])
  })

  it('empty numerator and denominator give finite zero-size slots', () => {
    for (const type of ['bar', 'noBar', 'skw', 'lin']) {
      const b = box(frac('', '', type))
      expect(finite(b)).toBe(true)
      expect(part(b, '0:frac.num').width).toBe(0)
    }
  })

  it('64 nested fractions lay out with finite numbers and level clamped at 2', () => {
    let body = r('x')
    for (let i = 0; i < 63; i++) body = frac(body, r('y'))
    const b = box(body)
    expect(finite(b)).toBe(true)
    expect(Math.min(...glyphScales(b))).toBeCloseTo(k('ScriptScriptPercentScaleDown') / 100, 9)
  })
})
