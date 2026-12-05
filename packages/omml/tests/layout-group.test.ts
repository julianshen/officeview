/** Phantom (m:phant) and box (m:box): plan rulings 8 and 9. */
import { describe, expect, it } from 'vitest'
import type { MathBox } from '../src/index'
import { box, part, r, reason, oMath, stix } from './helpers/layout'

const mu = 1000 / 18
const phant = (body: string, pr = '') => `<m:phant>${pr ? `<m:phantPr>${pr}</m:phantPr>` : ''}<m:e>${body}</m:e></m:phant>`
const bx = (body: string, pr = '') => `<m:box>${pr ? `<m:boxPr>${pr}</m:boxPr>` : ''}<m:e>${body}</m:e></m:box>`
const on = (name: string) => `<m:${name} m:val="1"/>`
const glyphs = (b: MathBox) => b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))
/** Gaps between consecutive glyphs (after each glyph's advance), in mu. */
const gaps = (b: MathBox) => {
  const g = glyphs(b)
  return g.slice(1).map((item, i) => Math.round(((item.x - (g[i].x + stix().advance(g[i].glyphId) * g[i].scale)) / mu) * 1000) / 1000)
}
const finite = (b: MathBox) => [b.width, b.ascent, b.descent, ...b.items.flatMap(i => [i.x, i.y])].every(Number.isFinite)

describe('phantom', () => {
  it('phant and box lay out', () => {
    expect(reason(oMath(phant(r('a'))))).toBe('ok')
    expect(reason(oMath(bx(r('a'))))).toBe('ok')
  })

  it('a hidden phantom keeps its extents and draws nothing', () => {
    const shown = box(r('x+y'))
    const hidden = box(phant(r('x+y'), '<m:show m:val="0"/>'))
    expect(hidden.items).toHaveLength(0)
    expect(hidden.width).toBeCloseTo(shown.width, 9)
    expect(hidden.ascent).toBeCloseTo(shown.ascent, 9)
    expect(hidden.descent).toBeCloseTo(shown.descent, 9)
    expect(part(hidden, '0:phant.base').width).toBeCloseTo(shown.width, 9)
  })

  it('zeroWid, zeroAsc, zeroDesc zero only that extent and still draw', () => {
    const plain = box(r('g'))
    const wid = box(phant(r('g'), on('zeroWid')))
    expect(wid.width).toBe(0)
    expect(wid.ascent).toBeCloseTo(plain.ascent, 9)
    expect(glyphs(wid)).toHaveLength(1)
    expect(glyphs(wid)[0].x).toBe(0)
    const asc = box(phant(r('g'), on('zeroAsc')))
    expect([asc.width, asc.ascent, asc.descent]).toEqual([plain.width, 0, plain.descent])
    const desc = box(phant(r('g'), on('zeroDesc')))
    expect([desc.width, desc.ascent, desc.descent]).toEqual([plain.width, plain.ascent, 0])
  })

  it('transp: a phantom holding + spaces like +; without transp it spaces as ord', () => {
    expect(gaps(box(`${r('a')}${phant(r('+'), on('transp'))}${r('b')}`))).toEqual([4, 4])
    expect(gaps(box(`${r('a')}${phant(r('+'))}${r('b')}`))).toEqual([0, 0])
  })

  it('an empty phantom base is zero size', () => {
    const b = box(phant(''))
    expect([b.width, b.ascent, b.descent]).toEqual([0, 0, 0])
    expect(finite(b)).toBe(true)
  })
})

describe('box', () => {
  it('a box is one ordinary atom: a+ inside a box gets no space before the next atom', () => {
    expect(gaps(box(`${bx(r('a+'))}${r('b')}`))).toEqual([0, 0])
    expect(gaps(box(r('a+b')))).toEqual([4, 4])
  })

  it('opEmu makes the box a binary operator: medium space on both sides', () => {
    expect(gaps(box(`${r('a')}${bx(r('=='), on('opEmu'))}${r('b')}`))).toEqual([4, 0, 4])
  })

  it('diff puts a thin space before the box', () => {
    expect(gaps(box(`${r('f')}${bx(r('dx'), on('diff'))}`))).toEqual([3, 0])
    expect(gaps(box(`${r('f')}${bx(r('dx'))}`))).toEqual([0, 0])
  })

  it('an empty box base is zero size', () => {
    const b = box(bx(''))
    expect([b.width, b.ascent, b.descent]).toEqual([0, 0, 0])
    expect(finite(b)).toBe(true)
    expect(part(b, '0:box.base').width).toBe(0)
  })
})
