/** Delimiters (m:d): fences and separators, stretched about the axis (shp centered) or to the content (shp match). */
import { describe, expect, it } from 'vitest'
import { LAYOUT_LIMITS } from '../src/index'
import { box, glyphOf, k, oMath, part, r, stix, tryLayout } from './helpers/layout'

const d = (items: string[], pr = '') => `<m:d>${pr ? `<m:dPr>${pr}</m:dPr>` : ''}${items.map(i => `<m:e>${i}</m:e>`).join('')}</m:d>`
const frac = (n: string, m: string) => `<m:f><m:num>${n}</m:num><m:den>${m}</m:den></m:f>`
const tall = frac(frac(r('a'), r('b')), frac(r('c'), r('d')))
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent

describe('delimiter', () => {
  it('parentheses enclose the content: open left of item 0, close right of the last item', () => {
    const b = box(d([r('a'), r('b')]))
    const open = part(b, '0:d.open'), close = part(b, '0:d.close')
    const first = part(b, '0:d.items.0'), last = part(b, '0:d.items.1')
    expect(open.x + open.width).toBeLessThanOrEqual(first.x + 1e-9)
    expect(close.x).toBeGreaterThanOrEqual(last.x + last.width - 1e-9)
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i.glyphId] : []))
    expect(glyphs[0]).toBe(glyphOf(0x28))
    expect(glyphs[glyphs.length - 1]).toBe(glyphOf(0x29))
  })

  it('a fraction inside makes the delimiters grow with it, symmetric about the axis', () => {
    const b = box(d([tall]), { display: true })
    const open = part(b, '0:d.open'), content = part(b, '0:d.items.0')
    const axis = k('AxisHeight')
    const half = Math.max(content.ascent - axis, content.descent + axis)
    // Less the shortfall Word allows (layout-delimiter-shortfall.test.ts): 5/6 of the extent, or 5/12 em less.
    expect(open.ascent + open.descent).toBeGreaterThanOrEqual(Math.max(2 * half * 5 / 6, 2 * half - 5000 / 12) - 1e-6)
    expect((top(open) + bottom(open)) / 2).toBeCloseTo(-axis, 6)
    expect(open.ascent + open.descent).toBeGreaterThan(part(box(d([r('a')])), '0:d.open').ascent)
  })

  it('shp match covers the content extent, centred on it', () => {
    const b = box(d([`<m:sSup><m:e>${r('x')}</m:e><m:sup>${tall}</m:sup></m:sSup>`], '<m:shp m:val="match"/>'), { display: true })
    const open = part(b, '0:d.open'), content = part(b, '0:d.items.0')
    expect(top(open)).toBeLessThanOrEqual(top(content) + 1e-6)
    expect(bottom(open)).toBeGreaterThanOrEqual(bottom(content) - 1e-6)
    expect((top(open) + bottom(open)) / 2).toBeCloseTo((top(content) + bottom(content)) / 2, 6)
  })

  it('grow off keeps the base glyph on the baseline', () => {
    const b = box(d([tall], '<m:grow m:val="0"/>'), { display: true })
    const fences = b.items.filter(i => i.kind === 'glyph' && (i.glyphId === glyphOf(0x28) || i.glyphId === glyphOf(0x29)))
    expect(fences).toHaveLength(2)
    expect(fences.every(f => f.y === 0)).toBe(true)
  })

  it('sepChr appears between items, stretched like the fences', () => {
    const b = box(d([tall, r('b')]), { display: true })
    const sep = part(b, '0:d.sep.0')
    const content = part(b, '0:d.items.0'), axis = k('AxisHeight')
    expect(sep.x).toBeGreaterThanOrEqual(part(b, '0:d.items.0').x + part(b, '0:d.items.0').width - 1e-9)
    expect(sep.x + sep.width).toBeLessThanOrEqual(part(b, '0:d.items.1').x + 1e-9)
    // Each fence picks its own first variant that covers the shared target, so sizes differ by glyph. The target is
    // the symmetric extent less the shortfall Word allows (layout-delimiter-shortfall.test.ts): 5/6 of it, or 5/12 em less.
    const full = 2 * Math.max(content.ascent - axis, content.descent + axis)
    expect(sep.ascent + sep.descent).toBeGreaterThanOrEqual(Math.max(full * 5 / 6, full - 5000 / 12) - 1e-6)
    expect((top(sep) + bottom(sep)) / 2).toBeCloseTo(-axis, 6)
  })

  it("begChr '' and endChr '|' (Word's evaluated-at bar) draw only the right bar", () => {
    const b = box(d([r('f')], '<m:begChr m:val=""/><m:endChr m:val="|"/>'))
    expect(b.parts?.some(p => p.path === '0:d.open')).toBe(false)
    const glyphs = b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
    expect(glyphs[0]).toMatchObject({ glyphId: glyphOf(0x1d453), x: 0 })
    const bar = new Set([glyphOf(0x7c), ...(stix().verticalConstruction(glyphOf(0x7c))?.variants.map(v => v.glyphId) ?? []),
      ...(stix().verticalConstruction(glyphOf(0x7c))?.assembly?.parts.map(p => p.glyphId) ?? [])])
    expect(glyphs.slice(1).length).toBeGreaterThan(0)
    expect(glyphs.slice(1).every(g => bar.has(g.glyphId) && g.x > 0)).toBe(true)
  })

  it('a separator with no vertical construction (a comma) stays on the baseline', () => {
    const b = box(d([r('a'), r('b')], '<m:begChr m:val="["/><m:sepChr m:val=","/><m:endChr m:val="]"/>'))
    expect(stix().verticalConstruction(glyphOf(0x2c))).toBeUndefined()
    expect(part(b, '0:d.sep.0').y).toBe(0)
  })

  it('a delimiter with an empty item is finite', () => {
    const b = box(d(['']))
    expect([b.width, b.ascent, b.descent, ...b.items.flatMap(i => [i.x, i.y])].every(Number.isFinite)).toBe(true)
  })

  it('LAYOUT_LIMITS.drawItems: 99,998 digits plus one delimiter lays out; 99,999 digits plus one refuses with layout-too-large', () => {
    const limit = LAYOUT_LIMITS.drawItems
    const fenced = (n: number) => oMath(d([r('1'.repeat(n), 'p')], '<m:grow m:val="0"/>'))
    const at = tryLayout(fenced(limit - 2), { parts: false })
    expect('refused' in at).toBe(false)
    if (!('refused' in at)) expect(at.lines[0].items).toHaveLength(limit)
    expect(tryLayout(fenced(limit - 1), { parts: false })).toMatchObject({ refused: true, reason: 'layout-too-large' })
  })
})
