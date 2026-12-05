/** Functions (m:func), accents (m:acc) and bars (m:bar). */
import { describe, expect, it } from 'vitest'
import { box, glyphOf, k, part, r, stix } from './helpers/layout'

const func = (name: string, arg: string) => `<m:func><m:fName>${name}</m:fName><m:e>${arg}</m:e></m:func>`
const acc = (base: string, chr?: string) => `<m:acc>${chr ? `<m:accPr><m:chr m:val="${chr}"/></m:accPr>` : ''}<m:e>${base}</m:e></m:acc>`
const bar = (base: string, pos: 'top' | 'bot') => `<m:bar><m:barPr><m:pos m:val="${pos}"/></m:barPr><m:e>${base}</m:e></m:bar>`
const paren = (inner: string) => `<m:d><m:e>${inner}</m:e></m:d>`
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent
const mu = 1000 / 18

describe('function', () => {
  it('func: thin space between sin and θ, none between sin and (x)', () => {
    const a = box(func(r('sin'), r('θ')))
    const name = part(a, '0:func.name'), base = part(a, '0:func.base')
    expect(base.x - (name.x + name.width)).toBeCloseTo(3 * mu, 6)
    const b = box(func(r('sin'), paren(r('x'))))
    expect(part(b, '0:func.base').x - (part(b, '0:func.name').x + part(b, '0:func.name').width)).toBeCloseTo(0, 6)
  })

  it('func names are upright; an empty argument leaves the name alone', () => {
    const b = box(func(r('sin'), ''))
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i.glyphId] : []))
    expect(glyphs).toEqual([glyphOf(0x73), glyphOf(0x69), glyphOf(0x6e)])
    expect(b.width).toBeCloseTo(part(b, '0:func.name').width, 9)
  })

  it('a styled name keeps its style; the argument keeps math italic', () => {
    const b = box(func(r('f', 'i'), r('x')))
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i.glyphId] : []))
    expect(glyphs).toEqual([glyphOf(0x1d453), glyphOf(0x1d465)])
  })

  it('names nested in a structure inside fName are upright too (lim under limLow)', () => {
    const b = box(func(`<m:limLow><m:e>${r('lim')}</m:e><m:lim>${r('n')}</m:lim></m:limLow>`, r('a')))
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i.glyphId] : []))
    expect(glyphs.slice(0, 3)).toEqual([glyphOf(0x6c), glyphOf(0x69), glyphOf(0x6d)])
  })
})

describe('accent', () => {
  it('acc: the hat is centred on the attachment point and raised above a tall base', () => {
    const font = stix()
    const low = box(acc(r('x')))
    const accent = part(low, '0:acc.accent'), base = part(low, '0:acc.base')
    const xg = glyphOf(0x1d465)
    const baseAttach = font.topAccentAttachment(xg) ?? font.advance(xg) / 2
    const accItem = low.items.find(i => i.kind === 'glyph' && i.x === accent.x)!
    const accGlyph = accItem.kind === 'glyph' ? accItem.glyphId : 0
    const accAttach = font.topAccentAttachment(accGlyph) ?? font.advance(accGlyph) / 2
    expect(accent.x + accAttach).toBeCloseTo(base.x + baseAttach, 6)
    expect(accent.y).toBeCloseTo(-Math.max(0, base.ascent - k('AccentBaseHeight')), 6)
    const tall = box(acc(r('A')))
    const tallBase = part(tall, '0:acc.base')
    expect(part(tall, '0:acc.accent').y).toBeCloseTo(-(tallBase.ascent - k('AccentBaseHeight')), 6)
    expect(top(part(tall, '0:acc.accent'))).toBeLessThan(top(tallBase))
  })

  it('acc over a wide base uses the horizontal construction', () => {
    const narrow = box(acc(r('x')))
    const wide = box(acc(r('xxxxxx')))
    const accentGlyphs = (b: typeof wide) => b.items.flatMap(i => (i.kind === 'glyph' && i.y <= 0 && i.x === part(b, '0:acc.accent').x ? [i.glyphId] : []))
    expect(accentGlyphs(wide)[0]).not.toBe(accentGlyphs(narrow)[0])
    expect(part(wide, '0:acc.accent').width).toBeGreaterThan(part(narrow, '0:acc.accent').width)
  })
})

describe('accent width', () => {
  it('a narrow base keeps the small accent; a wider one takes the widest variant that fits', () => {
    const hat = glyphOf(0x302)
    const variants = stix().horizontalConstruction(hat)!.variants
    const accentGlyph = (b: ReturnType<typeof box>) => {
      const a = part(b, '0:acc.accent')
      const item = b.items.find(i => i.kind === 'glyph' && i.y === a.y && i.x >= a.x - 1e-6 && i.x <= a.x + a.width)
      return item?.kind === 'glyph' ? item.glyphId : -1
    }
    expect(accentGlyph(box(acc(r('x'))))).toBe(hat)
    const wide = box(acc(r('abc')))
    const width = part(wide, '0:acc.base').width
    const fits = variants.filter(v => v.advance <= width)
    expect(accentGlyph(wide)).toBe(fits[fits.length - 1].glyphId)
  })
})

describe('bar', () => {
  it('bar top is above the base, bot below; each rule spans the base', () => {
    const over = box(bar(r('x'), 'top'))
    const base = part(over, '0:bar.base'), rule = part(over, '0:bar.rule')
    expect(top(base) - bottom(rule)).toBeCloseTo(k('OverbarVerticalGap'), 6)
    expect(rule.ascent + rule.descent).toBeCloseTo(k('OverbarRuleThickness'), 6)
    expect(over.ascent).toBeCloseTo(-top(rule) + k('OverbarExtraAscender'), 6)
    expect(rule.width).toBeCloseTo(base.width, 9)
    const under = box(bar(r('x'), 'bot'))
    const base2 = part(under, '0:bar.base'), rule2 = part(under, '0:bar.rule')
    expect(top(rule2) - bottom(base2)).toBeCloseTo(k('UnderbarVerticalGap'), 6)
    expect(under.descent).toBeCloseTo(bottom(rule2) + k('UnderbarExtraDescender'), 6)
    expect(rule2.width).toBeCloseTo(base2.width, 9)
  })
})
