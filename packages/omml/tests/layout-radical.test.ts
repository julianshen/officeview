/** Radicals (MathML Core msqrt / mroot with the MATH radical constants). */
import { describe, expect, it } from 'vitest'
import { box, k, part, r } from './helpers/layout'

const rad = (base: string, deg = '', degHide = false) =>
  `<m:rad>${degHide ? '<m:radPr><m:degHide/></m:radPr>' : ''}<m:deg>${deg}</m:deg><m:e>${base}</m:e></m:rad>`
const tower = (n: number) => {
  let body = r('x')
  for (let i = 0; i < n; i++) body = `<m:f><m:num>${body}</m:num><m:den>${r('y')}</m:den></m:f>`
  return body
}
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent

describe('radical', () => {
  it('the radical covers the base and the bar spans it', () => {
    for (const display of [false, true]) {
      const b = box(rad(r('x')), { display })
      const base = part(b, '0:rad.base'), sign = part(b, '0:rad.radical'), rule = part(b, '0:rad.rule')
      const gap = k(display ? 'RadicalDisplayStyleVerticalGap' : 'RadicalVerticalGap')
      expect(top(sign)).toBeLessThanOrEqual(top(base) - gap - k('RadicalRuleThickness') + 1e-9)
      expect(bottom(sign)).toBeGreaterThanOrEqual(bottom(base) - 1e-9)
      expect(rule.ascent + rule.descent).toBeCloseTo(k('RadicalRuleThickness'), 9)
      expect(top(rule)).toBeCloseTo(top(sign), 9)
      expect(rule.x).toBeLessThanOrEqual(base.x + 1e-9)
      expect(rule.x + rule.width).toBeGreaterThanOrEqual(base.x + base.width - 1e-9)
      expect(sign.x + sign.width).toBeLessThanOrEqual(base.x + 1e-9)
      expect(b.ascent).toBeCloseTo(-top(rule) + k('RadicalExtraAscender'), 9)
    }
  })

  it('a taller base selects a taller variant or an assembly', () => {
    const height = (n: number) => { const s = part(box(rad(tower(n)), { display: true }), '0:rad.radical'); return s.ascent + s.descent }
    expect(height(2)).toBeGreaterThan(height(0))
    expect(height(8)).toBeGreaterThan(height(2))
    const big = box(rad(tower(8)), { display: true })
    expect(bottom(part(big, '0:rad.radical'))).toBeGreaterThanOrEqual(bottom(part(big, '0:rad.base')) - 1e-9)
  })

  it('degree sits left of and above the radical, raised by RadicalDegreeBottomRaisePercent', () => {
    const b = box(rad(r('x'), r('3')))
    const deg = part(b, '0:rad.deg'), sign = part(b, '0:rad.radical')
    // RadicalKernAfterDegree is negative in STIX (and larger than a digit), so the degree tucks over the sign's hook.
    expect(deg.x).toBeCloseTo(k('RadicalKernBeforeDegree'), 9)
    expect(sign.x).toBeCloseTo(Math.max(0, k('RadicalKernBeforeDegree') + deg.width + k('RadicalKernAfterDegree')), 9)
    expect(bottom(deg)).toBeLessThan(bottom(sign))
    const h = sign.ascent + sign.descent
    expect(bottom(deg)).toBeCloseTo(bottom(sign) - (k('RadicalDegreeBottomRaisePercent') / 100) * h, 9)
    const scales = b.items.flatMap(i => (i.kind === 'glyph' ? [i.scale] : []))
    expect(Math.min(...scales)).toBeCloseTo(k('ScriptScriptPercentScaleDown') / 100, 9)
  })

  it('degHide and an empty degree give the square root', () => {
    const plain = box(rad(r('x')))
    for (const b of [box(rad(r('x'), r('3'), true)), box(rad(r('x'), ''))]) {
      expect(b.parts?.some(p => p.path === '0:rad.deg' && p.width > 0)).toBe(false)
      expect(b.width).toBeCloseTo(plain.width, 9)
    }
  })
})
