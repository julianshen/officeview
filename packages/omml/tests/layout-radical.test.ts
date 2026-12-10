/** Radicals (MathML Core msqrt / mroot with the MATH radical constants). */
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { draw, type DrawItem, type MathBox, type MathCanvas } from '../src/index'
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
      // The bar sits at least gap + thickness above the radicand. A sign taller than needed shares its spare height:
      // the gap grows by as much as the sign extends below (layout-radical-word.test.ts has Word's measurements).
      const spareAbove = top(base) - gap - k('RadicalRuleThickness') - top(sign)
      expect(spareAbove).toBeGreaterThanOrEqual(-1e-9)
      expect(bottom(sign) - bottom(base)).toBeCloseTo(spareAbove, 9)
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

  it('degree: MathML Core mroot kerns (before-kern ≥ 0, after-kern ≥ minus the degree width) and bottom raised over the whole root', () => {
    const b = box(rad(r('x'), r('3')))
    const plain = box(rad(r('x')))
    const deg = part(b, '0:rad.deg'), sign = part(b, '0:rad.radical')
    expect(k('RadicalKernAfterDegree')).toBeLessThan(-deg.width)
    expect(deg.x).toBeCloseTo(Math.max(0, k('RadicalKernBeforeDegree')), 9)
    expect(sign.x).toBeCloseTo(Math.max(0, k('RadicalKernBeforeDegree')) + deg.width + Math.max(k('RadicalKernAfterDegree'), -deg.width), 9)
    // The degree's bottom (baseline plus its descent) sits the raise percentage of the whole root above its bottom.
    const raise = (k('RadicalDegreeBottomRaisePercent') / 100) * (plain.ascent + plain.descent)
    expect(deg.y + deg.descent).toBeCloseTo(plain.descent - raise, 9)
    const scales = b.items.flatMap(i => (i.kind === 'glyph' ? [i.scale] : []))
    expect(Math.min(...scales)).toBeCloseTo(k('ScriptScriptPercentScaleDown') / 100, 9)
  })

  it('the degree ink does not touch the radical sign ink (48 px raster)', () => {
    const b = box(rad(r('x'), r('3')), { fontSize: 48 })
    const deg = part(b, '0:rad.deg'), sign = part(b, '0:rad.radical')
    const inside = (i: DrawItem, p: { x: number; width: number }) => i.kind === 'glyph' && i.x >= p.x - 1e-6 && i.x < p.x + Math.max(p.width, 1e-6)
    const mask = (items: DrawItem[]) => {
      const canvas = createCanvas(Math.ceil(b.width) + 4, Math.ceil(b.ascent + b.descent) + 4)
      draw(canvas.getContext('2d') as unknown as MathCanvas, { ...b, items } as MathBox, 2, 2 + b.ascent)
      return canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data
    }
    const degInk = mask(b.items.filter(i => inside(i, deg) && i.kind === 'glyph' && i.scale < 48 / 1000 - 1e-9))
    const signInk = mask(b.items.filter(i => i.kind === 'glyph' && i.x === sign.x))
    let touching = 0
    for (let a = 3; a < degInk.length; a += 4) if (degInk[a] > 32 && signInk[a] > 32) touching++
    expect(touching).toBe(0)
  })

  it('degHide and an empty degree give the square root', () => {
    const plain = box(rad(r('x')))
    for (const b of [box(rad(r('x'), r('3'), true)), box(rad(r('x'), ''))]) {
      expect(b.parts?.some(p => p.path === '0:rad.deg' && p.width > 0)).toBe(false)
      expect(b.width).toBeCloseTo(plain.width, 9)
    }
  })
})
