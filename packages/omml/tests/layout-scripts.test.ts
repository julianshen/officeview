/** Scripts: sSub, sSup, sSubSup (MathML Core msub / msup / msubsup with the MATH script constants). */
import { describe, expect, it } from 'vitest'
import { box, glyphOf, k, part, r, stix } from './helpers/layout'

const sup = (b: string, s: string) => `<m:sSup><m:e>${b}</m:e><m:sup>${s}</m:sup></m:sSup>`
const sub = (b: string, s: string) => `<m:sSub><m:e>${b}</m:e><m:sub>${s}</m:sub></m:sSub>`
const subSup = (b: string, lo: string, hi: string, aln = false) =>
  `<m:sSubSup>${aln ? '<m:sSubSupPr><m:alnScr/></m:sSubSupPr>' : ''}<m:e>${b}</m:e><m:sub>${lo}</m:sub><m:sup>${hi}</m:sup></m:sSubSup>`
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent
const finite = (b: ReturnType<typeof box>) => [b.width, b.ascent, b.descent, ...b.items.flatMap(i => [i.x, i.y])].every(Number.isFinite)

describe('scripts', () => {
  it('sup sits above and right of the base; sub below and right', () => {
    const a = box(sup(r('x'), r('2')))
    const base = part(a, '0:sSup.base'), hi = part(a, '0:sSup.sup')
    expect(hi.x).toBeGreaterThanOrEqual(base.x + base.width)
    expect(hi.y).toBeLessThanOrEqual(-k('SuperscriptShiftUp') + 1e-9)
    expect(bottom(hi)).toBeLessThanOrEqual(-k('SuperscriptBottomMin') + 1e-9)
    const b = box(sub(r('x'), r('i')))
    const base2 = part(b, '0:sSub.base'), lo = part(b, '0:sSub.sub')
    expect(lo.x).toBeCloseTo(base2.x + base2.width, 9)
    expect(lo.y).toBeGreaterThanOrEqual(k('SubscriptShiftDown') - 1e-9)
    expect(top(lo)).toBeGreaterThanOrEqual(-k('SubscriptTopMax') - 1e-9)
  })

  it('without alnScr the superscript starts further right than the subscript on an italic base', () => {
    const b = box(subSup(r('f'), r('i'), r('2')))
    expect(stix().italicCorrection(glyphOf(0x1d453))).toBeGreaterThan(0)
    expect(part(b, '0:sSubSup.sup').x).toBeGreaterThan(part(b, '0:sSubSup.sub').x)
  })

  it('sub and sup never collide: the gap between them is at least SubSuperscriptGapMin', () => {
    const tall = `<m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`
    for (const [lo, hi] of [[r('i'), r('2')], [tall, tall]]) {
      const b = box(subSup(r('x'), lo, hi))
      expect(top(part(b, '0:sSubSup.sub')) - bottom(part(b, '0:sSubSup.sup'))).toBeGreaterThanOrEqual(k('SubSuperscriptGapMin') - 1e-9)
    }
  })

  it('scripts use the ssty variant and the script scale', () => {
    const b = box(sup(r('x'), r('2')))
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
    expect(glyphs[1].scale).toBeCloseTo(k('ScriptPercentScaleDown') / 100, 9)
    expect(glyphs[1].glyphId).toBe(stix().scriptVariant(glyphOf(0x32), 1))
  })

  it('alnScr aligns sub and sup on the same x', () => {
    const b = box(subSup(r('f'), r('i'), r('2'), true))
    expect(part(b, '0:sSubSup.sup').x).toBeCloseTo(part(b, '0:sSubSup.sub').x, 9)
  })

  it('SpaceAfterScript follows the scripts', () => {
    const b = box(sup(r('x'), r('2')))
    const hi = part(b, '0:sSup.sup')
    expect(part(b, '0:sSup').width).toBeCloseTo(hi.x + hi.width + k('SpaceAfterScript'), 9)
  })

  it('64 nested superscripts stay at level 2 and stay finite', () => {
    let body = r('x')
    for (let i = 0; i < 63; i++) body = sup(r('x'), body)
    const b = box(body)
    expect(finite(b)).toBe(true)
    const scales = b.items.flatMap(i => (i.kind === 'glyph' ? [i.scale] : []))
    expect(Math.min(...scales)).toBeCloseTo(k('ScriptScriptPercentScaleDown') / 100, 9)
  })

  it('swapping sub and sup in the tree swaps their vertical order', () => {
    const a = box(subSup(r('x'), r('i'), r('j')))
    const b = box(subSup(r('x'), r('j'), r('i')))
    const glyphY = (bx: typeof a, cp: number) => bx.items.find(i => i.kind === 'glyph' && i.glyphId === stix().scriptVariant(glyphOf(cp), 1))!.y
    expect(glyphY(a, 0x1d456)).toBeGreaterThan(glyphY(a, 0x1d457))
    expect(glyphY(b, 0x1d456)).toBeLessThan(glyphY(b, 0x1d457))
  })

  it('spacing is dropped in script style', () => {
    const b = box(sup(r('x'), r('a+b')))
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
    const [a, plus] = glyphs.slice(1)
    expect(plus.x).toBeCloseTo(a.x + stix().advance(a.glyphId) * a.scale, 9)
  })
})
