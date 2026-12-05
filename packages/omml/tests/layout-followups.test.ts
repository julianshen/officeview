/** Stage 2 follow-ups from PR #139: literal runs, 64-level nesting, and OpenType MATH cut-in kerning on both sides. */
import { describe, expect, it } from 'vitest'
import type { MathBox } from '../src/index'
import { box, glyphOf, part, r, stix } from './helpers/layout'

type Glyph = Extract<MathBox['items'][number], { kind: 'glyph' }>
const glyphs = (b: MathBox): Glyph[] => b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
const lit = (text: string) => `<m:r><m:rPr><m:lit/></m:rPr><m:t>${text}</m:t></m:r>`
const frac = (n: string, d: string) => `<m:f><m:num>${n}</m:num><m:den>${d}</m:den></m:f>`
const sup = (b: string, s: string) => `<m:sSup><m:e>${b}</m:e><m:sup>${s}</m:sup></m:sSup>`
const sub = (b: string, s: string) => `<m:sSub><m:e>${b}</m:e><m:sub>${s}</m:sub></m:sSub>`
const finite = (b: MathBox) => [b.width, b.ascent, b.descent, ...b.items.flatMap(i => [i.x, i.y])].every(Number.isFinite)

describe('literal runs (m:lit) are not operators', () => {
  const gaps = (body: string) => {
    const g = glyphs(box(body))
    return g.slice(1).map((item, i) => item.x - (g[i].x + stix().advance(g[i].glyphId) * g[i].scale))
  }

  it('a literal a+b and a=b get no operator spacing', () => {
    expect(gaps(lit('a+b'))).toEqual([0, 0])
    expect(gaps(lit('a=b'))).toEqual([0, 0])
  })

  it('a literal operator between ordinary runs is spaced as an ordinary character', () => {
    expect(gaps(r('a') + lit('+') + r('b'))).toEqual([0, 0])
  })

  it('literal letters keep their math styling', () => {
    expect(glyphs(box(lit('a+b'))).map(g => g.glyphId)).toEqual([glyphOf(0x1d44e), glyphOf(0x2b), glyphOf(0x1d44f)])
  })
})

describe('64 levels of nesting (the parser limit) lay out', () => {
  it('64 nested fractions', () => {
    let body = r('x')
    for (let i = 0; i < 64; i++) body = frac(body, r('y'))
    expect(finite(box(body))).toBe(true)
  })

  it('64 nested superscripts', () => {
    let body = r('x')
    for (let i = 0; i < 64; i++) body = sup(r('x'), body)
    expect(finite(box(body))).toBe(true)
  })
})

describe('MATH cut-in kerning uses both glyphs at two correction heights (OpenType MATH, MathKernInfo)', () => {
  const font = stix()
  const ink = (g: Glyph) => {
    const bounds = font.glyphBounds(g.glyphId)!
    return { ascent: bounds.yMax * g.scale, descent: -bounds.yMin * g.scale }
  }
  /** A corner's kern at a height in caller units, measured from that glyph's own baseline (y up). */
  const kern = (g: Glyph, corner: 'topRight' | 'bottomRight' | 'topLeft' | 'bottomLeft', height: number) =>
    font.mathKern(g.glyphId, corner, height / g.scale) * g.scale

  it('a superscript takes the smaller sum of base top-right and script bottom-left kerns at its bottom and at the base top', () => {
    // Upright A's top-right kern deepens near its top (STIX: -18 below 352, -66 above). A descending superscript's
    // bottom sits near 279, so the base-top height decides.
    const b = box(sup(r('A', 'p'), r('y')))
    const [base, hi] = glyphs(b)
    const shift = base.y - hi.y
    const heights = [shift - ink(hi).descent, ink(base).ascent]
    const cut = Math.min(...heights.map(h => kern(base, 'topRight', h) + kern(hi, 'bottomLeft', h - shift)))
    const start = font.advance(base.glyphId) * base.scale + font.italicCorrection(base.glyphId) * base.scale
    expect(hi.x - base.x).toBeCloseTo(start + cut, 9)
  })

  it('a subscript takes the smaller sum of base bottom-right and script top-left kerns at its top and at the base bottom', () => {
    const b = box(sub(r('P'), r('j')))
    const [base, lo] = glyphs(b)
    const shift = lo.y - base.y
    const heights = [ink(lo).ascent - shift, -ink(base).descent]
    const cut = Math.min(...heights.map(h => kern(base, 'bottomRight', h) + kern(lo, 'topLeft', h + shift)))
    expect(lo.x - base.x).toBeCloseTo(font.advance(base.glyphId) * base.scale + cut, 9)
  })

  it('the kerned script still sits inside its slot part', () => {
    const b = box(sub(r('P'), r('j')))
    const lo = glyphs(b)[1]
    expect(part(b, '0:sSub.sub').x).toBeCloseTo(lo.x, 9)
  })
})

describe('the review sheet compares literal runs like for like', () => {
  it('toMathML writes a literal operator with no operator spacing', async () => {
    const { toMathML } = await import('./helpers/mathml')
    const { parse } = await import('../src/index')
    const tree = parse(`<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${lit('a+b')}</m:oMath>`)
    if ('refused' in tree) throw new Error('refused')
    expect(toMathML(tree, false)).toContain('<mo lspace="0" rspace="0">+</mo>')
  })
})
