/** N-ary operators (undOvr / subSup limits, display size, grow) and lower/upper limits (limLow / limUpp). */
import { describe, expect, it } from 'vitest'
import { DEFAULT_MATH_SETTINGS } from '../src/index'
import { box, glyphOf, k, part, r, stix } from './helpers/layout'

const nary = (chr: string, opts: { limLoc?: string; grow?: boolean; subHide?: boolean; supHide?: boolean } = {}, base = r('x')) => {
  const pr = [`<m:chr m:val="${chr}"/>`, opts.limLoc ? `<m:limLoc m:val="${opts.limLoc}"/>` : '', opts.grow ? '<m:grow/>' : '',
    opts.subHide ? '<m:subHide/>' : '', opts.supHide ? '<m:supHide/>' : ''].join('')
  return `<m:nary><m:naryPr>${pr}</m:naryPr><m:sub>${r('i=1')}</m:sub><m:sup>${r('n')}</m:sup><m:e>${base}</m:e></m:nary>`
}
const frac = (n: string, m: string) => `<m:f><m:num>${n}</m:num><m:den>${m}</m:den></m:f>`
const tall = frac(frac(r('a'), r('b')), frac(r('c'), r('d')))
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent
const centre = (p: { x: number; width: number }) => p.x + p.width / 2

describe('n-ary', () => {
  it('∫ in display uses a variant at least DisplayOperatorMinHeight tall, centred on the axis', () => {
    const op = part(box(nary('∫'), { display: true }), '0:nary.op')
    expect(op.ascent + op.descent).toBeGreaterThanOrEqual(k('DisplayOperatorMinHeight') - 1e-6)
    expect((top(op) + bottom(op)) / 2).toBeCloseTo(-k('AxisHeight'), 6)
    const inline = part(box(nary('∫')), '0:nary.op')
    expect(inline.ascent + inline.descent).toBeLessThan(op.ascent + op.descent)
  })

  it('∑ in display, whose variants all fall short of DisplayOperatorMinHeight, uses its largest variant', () => {
    const variants = stix().verticalConstruction(glyphOf(0x2211))!.variants
    const largest = variants[variants.length - 1]
    expect(largest.advance).toBeLessThan(k('DisplayOperatorMinHeight'))
    const b = box(nary('∑'), { display: true })
    expect(b.items.some(i => i.kind === 'glyph' && i.glyphId === largest.glyphId)).toBe(true)
  })

  it('undOvr: sub below, sup above, centred; subSup: to the right', () => {
    const b = box(nary('∑'), { display: true })
    const op = part(b, '0:nary.op'), lo = part(b, '0:nary.sub'), hi = part(b, '0:nary.sup')
    expect(top(lo) - bottom(op)).toBeGreaterThanOrEqual(k('LowerLimitGapMin') - 1e-6)
    expect(top(op) - bottom(hi)).toBeGreaterThanOrEqual(k('UpperLimitGapMin') - 1e-6)
    expect(centre(lo)).toBeCloseTo(centre(op), 6)
    expect(centre(hi)).toBeCloseTo(centre(op), 6)
    const s = box(nary('∑', { limLoc: 'subSup' }), { display: true })
    const op2 = part(s, '0:nary.op')
    expect(part(s, '0:nary.sup').x).toBeGreaterThanOrEqual(op2.x + op2.width - 1e-6)
    expect(part(s, '0:nary.sub').x).toBeGreaterThan(op2.x)
    expect(part(s, '0:nary.base').x).toBeGreaterThan(part(s, '0:nary.sup').x)
  })

  it('an integral without limLoc takes intLim; a sum takes naryLim; settings override both', () => {
    const isOver = (b: ReturnType<typeof box>) => bottom(part(b, '0:nary.sup')) < top(part(b, '0:nary.op'))
    expect(isOver(box(nary('∫'), { display: true }))).toBe(false)
    expect(isOver(box(nary('∑'), { display: true }))).toBe(true)
    const settings = { ...DEFAULT_MATH_SETTINGS, intLim: 'undOvr' as const, naryLim: 'subSup' as const }
    expect(isOver(box(nary('∫'), { display: true, settings }))).toBe(true)
    expect(isOver(box(nary('∑'), { display: true, settings }))).toBe(false)
    expect(isOver(box(nary('∑', { limLoc: 'undOvr' }), { display: true, settings }))).toBe(true)
  })

  it('integral italic correction shifts the lower limit left of the upper', () => {
    const b = box(nary('∫', { limLoc: 'undOvr' }), { display: true })
    const op = part(b, '0:nary.op')
    const glyph = b.items.find(i => i.kind === 'glyph' && i.x === op.x)
    expect(glyph).toBeDefined()
    const italic = stix().italicCorrection(glyph!.kind === 'glyph' ? glyph!.glyphId : 0)
    expect(italic).toBeGreaterThan(0)
    expect(centre(part(b, '0:nary.sup')) - centre(part(b, '0:nary.sub'))).toBeCloseTo(italic, 6)
  })

  it('large-operator scripts: sup at the operator advance, sub left of it by the italic correction', () => {
    const b = box(nary('∫'), { display: true })
    const op = part(b, '0:nary.op')
    const glyph = b.items.find(i => i.kind === 'glyph' && i.x === op.x)!
    const italic = stix().italicCorrection(glyph.kind === 'glyph' ? glyph.glyphId : 0)
    expect(italic).toBeGreaterThan(0)
    expect(part(b, '0:nary.sup').x).toBeCloseTo(op.x + op.width, 6)
    expect(part(b, '0:nary.sub').x).toBeCloseTo(op.x + op.width - italic, 6)
  })

  it('subHide and supHide remove the limit and its part', () => {
    const b = box(nary('∑', { subHide: true }), { display: true })
    expect(b.parts?.some(p => p.path === '0:nary.sub')).toBe(false)
    expect(b.parts?.some(p => p.path === '0:nary.sup')).toBe(true)
    const c = box(nary('∑', { supHide: true, limLoc: 'subSup' }))
    expect(c.parts?.some(p => p.path === '0:nary.sup')).toBe(false)
  })

  it('grow makes the operator cover a tall base', () => {
    const plain = part(box(nary('∫', {}, tall)), '0:nary.op')
    const grown = part(box(nary('∫', { grow: true }, tall)), '0:nary.op')
    const base = part(box(nary('∫', { grow: true }, tall)), '0:nary.base')
    expect(grown.ascent + grown.descent).toBeGreaterThan(plain.ascent + plain.descent)
    const axis = k('AxisHeight')
    expect(grown.ascent + grown.descent).toBeGreaterThanOrEqual(2 * Math.max(base.ascent - axis, base.descent + axis) - 1e-6)
  })

  it('the n-ary is an op atom: a thin space before an ordinary base', () => {
    const b = box(nary('∑', { subHide: true, supHide: true }))
    const op = part(b, '0:nary.op')
    expect(part(b, '0:nary.base').x - (op.x + op.width)).toBeCloseTo(3 * 1000 / 18, 6)
  })
})

describe('limLow and limUpp', () => {
  it('limLow puts lim under its base, limUpp over', () => {
    const low = box(`<m:limLow><m:e>${r('lim', 'p')}</m:e><m:lim>${r('n→∞')}</m:lim></m:limLow>`)
    const base = part(low, '0:limLow.base'), lim = part(low, '0:limLow.lim')
    expect(top(lim) - bottom(base)).toBeGreaterThanOrEqual(k('LowerLimitGapMin') - 1e-6)
    expect(centre(lim)).toBeCloseTo(centre(part(low, '0:limLow')), 6)
    expect(low.items.find(i => i.kind === 'glyph' && i.glyphId === stix().scriptVariant(glyphOf(0x2192), 1))).toBeDefined()
    const upp = box(`<m:limUpp><m:e>${r('x')}</m:e><m:lim>${r('2')}</m:lim></m:limUpp>`)
    expect(top(part(upp, '0:limUpp.base')) - bottom(part(upp, '0:limUpp.lim'))).toBeGreaterThanOrEqual(k('UpperLimitGapMin') - 1e-6)
  })
})

// Word (16.115, captured 2026-12-09 with STIX Two Math as the math font) draws n-ary limits above and below only in
// display style: inline, and in a non-display part of a display equation such as a fraction's numerator, they sit
// beside the operator as scripts, whatever m:limLoc says. This is TeX's movable-limits rule.
describe('n-ary limits outside display style (Word 16.115 capture)', () => {
  const isOver = (b: ReturnType<typeof box>, at = '0:nary') => bottom(part(b, `${at}.sup`)) < top(part(b, `${at}.op`))
  it('an inline ∑ without limLoc puts its limits beside the operator', () => {
    const b = box(nary('∑'))
    expect(isOver(b)).toBe(false)
    const op = part(b, '0:nary.op')
    expect(part(b, '0:nary.sup').x).toBeGreaterThanOrEqual(op.x + op.width - 1e-6)
  })
  it('an inline ∑ with limLoc undOvr still puts its limits beside the operator', () => {
    expect(isOver(box(nary('∑', { limLoc: 'undOvr' })))).toBe(false)
  })
  it('an inline ∫ with limLoc undOvr puts its limits beside the operator', () => {
    expect(isOver(box(nary('∫', { limLoc: 'undOvr' })))).toBe(false)
  })
  it('a ∑ in the numerator of a display fraction puts its limits beside the operator', () => {
    const b = box(frac(nary('∑'), r('2')), { display: true })
    expect(isOver(b, '0:frac.num/0:nary')).toBe(false)
  })
  it('a display ∑ keeps its limits above and below, and limLoc subSup still moves them beside', () => {
    expect(isOver(box(nary('∑'), { display: true }))).toBe(true)
    expect(isOver(box(nary('∑', { limLoc: 'subSup' }), { display: true }))).toBe(false)
  })
})
