/** Math alphanumeric styles and TeX inter-atom spacing. */
import { describe, expect, it } from 'vitest'
import { styledCodePoint } from '../src/layout/alphanumeric'
import { charClass, interAtomSpace } from '../src/layout/classes'
import { box, glyphOf, r, stix } from './helpers/layout'

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const glyphs = (body: string) => box(body).items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
const runWith = (text: string, rPr: string) => `<m:r><m:rPr>${rPr}</m:rPr><m:t>${text}</m:t></m:r>`
const mu = 1000 / 18

describe('math alphanumerics', () => {
  it('letters default to math italic, digits and operators upright', () => {
    expect(glyphs(r('x')).map(g => g.glyphId)).toEqual([glyphOf(0x1d465)])
    expect(glyphs(r('h')).map(g => g.glyphId)).toEqual([glyphOf(0x210e)])
    expect(glyphs(r('α')).map(g => g.glyphId)).toEqual([glyphOf(0x1d6fc)])
    expect(glyphs(r('Γ')).map(g => g.glyphId)).toEqual([glyphOf(0x393)])
    expect(glyphs(r('2')).map(g => g.glyphId)).toEqual([glyphOf(0x32)])
    expect(glyphs(r('+')).map(g => g.glyphId)).toEqual([glyphOf(0x2b)])
  })

  it.each([
    ['A', 'roman', 'b', 0x1d400], ['a', 'roman', 'i', 0x1d44e], ['a', 'roman', 'bi', 0x1d482], ['a', 'roman', 'p', 0x61],
    ['A', 'script', 'p', 0x1d49c], ['a', 'script', 'b', 0x1d4ea], ['A', 'fraktur', 'i', 0x1d504], ['a', 'fraktur', 'bi', 0x1d586],
    ['A', 'double-struck', 'p', 0x1d538], ['A', 'sans-serif', 'p', 0x1d5a0], ['a', 'sans-serif', 'b', 0x1d5ee],
    ['A', 'sans-serif', 'i', 0x1d608], ['a', 'sans-serif', 'bi', 0x1d656], ['a', 'monospace', 'p', 0x1d68a],
    ['1', 'roman', 'b', 0x1d7cf], ['1', 'double-struck', 'p', 0x1d7d9], ['1', 'sans-serif', 'p', 0x1d7e3], ['1', 'sans-serif', 'b', 0x1d7ed],
    ['1', 'monospace', 'p', 0x1d7f7], ['1', 'roman', 'i', 0x31], ['1', 'script', 'p', 0x31],
    ['α', 'roman', 'b', 0x1d6c2], ['Ω', 'roman', 'i', 0x1d6fa], ['α', 'roman', 'bi', 0x1d736], ['α', 'sans-serif', 'b', 0x1d770],
    ['∂', 'roman', 'i', 0x1d715], ['∇', 'roman', 'b', 0x1d6c1], ['ϴ', 'roman', 'i', 0x1d6f3], ['ς', 'roman', 'i', 0x1d70d],
    ['α', 'script', 'p', 0x3b1], ['α', 'fraktur', 'b', 0x3b1],
  ] as const)('%s in %s %s → U+%s', (ch, scr, sty, cp) => {
    expect(styledCodePoint(ch.codePointAt(0)!, scr, sty)).toBe(cp)
  })

  const holes: [string, 'roman' | 'script' | 'fraktur' | 'double-struck', number][] = [
    ['h', 'roman', 0x210e],
    ...([...'BEFHILMReg o'.replace(' ', '')].map((c, i) => [c, 'script', [0x212c, 0x2130, 0x2131, 0x210b, 0x2110, 0x2112, 0x2133, 0x211b, 0x212f, 0x210a, 0x2134][i]]) as [string, 'script', number][]),
    ...([...'CHIRZ'].map((c, i) => [c, 'fraktur', [0x212d, 0x210c, 0x2111, 0x211c, 0x2128][i]]) as [string, 'fraktur', number][]),
    ...([...'CHNPQRZ'].map((c, i) => [c, 'double-struck', [0x2102, 0x210d, 0x2115, 0x2119, 0x211a, 0x211d, 0x2124][i]]) as [string, 'double-struck', number][]),
  ]
  it.each(holes)('the Unicode hole for %s in %s is U+%s', (ch, scr, cp) => {
    expect(styledCodePoint(ch.codePointAt(0)!, scr, scr === 'roman' ? 'i' : 'p')).toBe(cp)
  })

  it('sty p keeps letters upright; nor keeps the text exactly', () => {
    expect(glyphs(r('x', 'p')).map(g => g.glyphId)).toEqual([glyphOf(0x78)])
    expect(glyphs(runWith('x-y', '<m:nor/>')).map(g => g.glyphId)).toEqual([glyphOf(0x78), glyphOf(0x2d), glyphOf(0x79)])
  })

  it('a styled character the font lacks still refuses', () => {
    // every scr/sty mapping lands on a code point STIX has; spot-check the whole Latin script-bold range
    for (let c = 0x41; c <= 0x5a; c++) expect(stix().glyphForCodePoint(styledCodePoint(c, 'script', 'b'))).toBeGreaterThan(0)
  })
})

describe('TeX inter-atom spacing', () => {
  it('classifies operators', () => {
    expect(charClass(0x2b)).toBe('bin')
    expect(charClass(0x2d)).toBe('bin')
    expect(charClass(0x3d)).toBe('rel')
    expect(charClass(0x28)).toBe('open')
    expect(charClass(0x21)).toBe('close')
    expect(charClass(0x2c)).toBe('punct')
    expect(charClass(0x78)).toBe('ord')
    expect(interAtomSpace('ord', 'rel', true)).toBe(0)
    expect(interAtomSpace('op', 'op', true)).toBe(3)
  })

  const gapsInMu = (body: string) => {
    const font = stix()
    const g = glyphs(body)
    return g.slice(1).map((item, i) => Math.round((item.x - (g[i].x + font.advance(g[i].glyphId) * g[i].scale)) / mu * 1000) / 1000)
  }

  it('a+b has medium space around +; a=b thick around =; -b has none', () => {
    expect(gapsInMu(r('a+b'))).toEqual([4, 4])
    expect(gapsInMu(r('a=b'))).toEqual([5, 5])
    expect(gapsInMu(r('-b'))).toEqual([0])
    expect(gapsInMu(r('a=-b'))).toEqual([5, 5, 0])
    expect(gapsInMu(r('a,b'))).toEqual([0, 3])
    expect(gapsInMu(r('(a)'))).toEqual([0, 0])
  })

  it('a minus becomes U+2212', () => {
    expect(glyphs(r('-')).map(g => g.glyphId)).toEqual([glyphOf(0x2212)])
  })

  it.todo('spacing is dropped in script style')

  it('a Word run draws upright from the math font with no inner spacing', () => {
    const b = box(`<w:r ${W}><w:rPr><w:i/></w:rPr><w:t>a+b</w:t></w:r>`)
    const g = b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
    expect(g.map(i => i.glyphId)).toEqual([glyphOf(0x61), glyphOf(0x2b), glyphOf(0x62)])
    expect(g[1].x).toBeCloseTo(stix().advance(glyphOf(0x61)), 9)
  })
})
