/** Group character (m:groupChr): plan ruling 11. */
import { describe, expect, it } from 'vitest'
import type { MathBox } from '../src/index'
import { box, k, oMath, part, r, reason, stix } from './helpers/layout'

const group = (body: string, pr = '') => `<m:groupChr>${pr ? `<m:groupChrPr>${pr}</m:groupChrPr>` : ''}<m:e>${body}</m:e></m:groupChr>`
const val = (name: string, v: string) => `<m:${name} m:val="${v}"/>`
/** The ink of the `chr` decoration's glyphs, from their outlines' bounds. */
function chrInk(b: MathBox) {
  const chr = part(b, '0:groupChr.chr')
  const font = stix()
  const glyphs = b.items.flatMap(i => (i.kind === 'glyph' && i.x >= chr.x - 1e-6 && i.x <= chr.x + chr.width + 1e-6 && i.y > chr.y - chr.ascent - 1e-6 && i.y < chr.y + chr.descent + 1e-6 && Math.abs(i.y - chr.y) < 1e-6 ? [i] : []))
  const xs = glyphs.flatMap(g => { const bd = font.glyphBounds(g.glyphId)!; return [g.x + bd.xMin * g.scale, g.x + bd.xMax * g.scale] })
  return { left: Math.min(...xs), right: Math.max(...xs) }
}

describe('group character', () => {
  it('groupChr lays out', () => {
    expect(reason(oMath(group(r('a'))))).toBe('ok')
  })

  it('the default group character is ⏟ under the base, which sits on the baseline', () => {
    const b = box(group(r('x+y')))
    const base = part(b, '0:groupChr.base'), chr = part(b, '0:groupChr.chr')
    expect(base.y).toBe(0)
    expect(chr.y - chr.ascent).toBeGreaterThanOrEqual(base.y + base.descent + k('StretchStackGapBelowMin') - 1e-9)
  })

  it('pos=top puts the character above, separated by at least StretchStackGapAboveMin', () => {
    const b = box(group(r('x+y'), val('chr', '⏞') + val('pos', 'top') + val('vertJc', 'bot')))
    const base = part(b, '0:groupChr.base'), chr = part(b, '0:groupChr.chr')
    expect(base.y).toBe(0)
    expect(base.y - base.ascent).toBeGreaterThanOrEqual(chr.y + chr.descent + k('StretchStackGapAboveMin') - 1e-9)
  })

  it('vertJc names the element on the baseline', () => {
    const b = box(group(r('x+y'), val('pos', 'bot') + val('vertJc', 'bot')))
    const base = part(b, '0:groupChr.base'), chr = part(b, '0:groupChr.chr')
    expect(chr.y).toBeCloseTo(0, 9)
    expect(base.y).toBeLessThan(0)
    const top = box(group(r('x+y'), val('pos', 'top') + val('vertJc', 'top')))
    expect(part(top, '0:groupChr.chr').y).toBeCloseTo(0, 9)
    expect(part(top, '0:groupChr.base').y).toBeGreaterThan(0)
  })

  it('the character stretches to cover a wide base', () => {
    const b = box(group(r('abcdefgh')))
    const base = part(b, '0:groupChr.base')
    const ink = chrInk(b)
    expect(ink.right - ink.left).toBeGreaterThanOrEqual(0.9 * base.width)
  })

  it('an empty base or empty chr lays out without NaN', () => {
    for (const b of [box(group('')), box(group(r('a'), val('chr', '')))]) {
      expect([b.width, b.ascent, b.descent, ...b.items.flatMap(i => [i.x, i.y])].every(Number.isFinite)).toBe(true)
    }
    expect(box(group(r('a'), val('chr', ''))).width).toBeCloseTo(box(r('a')).width, 9)
  })
})

describe('group character gaps are measured between inks', () => {
  /** Ink top and bottom of the glyphs on a part's baseline within its horizontal span, from their outline bounds. */
  const inkY = (b: MathBox, path: string) => {
    const p = part(b, path), font = stix()
    const ys = b.items.flatMap(i => {
      if (i.kind !== 'glyph' || Math.abs(i.y - p.y) > 1e-6 || i.x < p.x - 1e-6 || i.x > p.x + p.width + 1e-6) return []
      const bd = font.glyphBounds(i.glyphId)
      return bd ? [i.y - bd.yMax * i.scale, i.y - bd.yMin * i.scale] : []
    })
    return { top: Math.min(...ys), bottom: Math.max(...ys) }
  }

  it('an over-brace assembled for a wide base sits StretchStackGapAboveMin above the base ink', () => {
    const b = box(group(r('a+b+c+d+e'), val('chr', '⏞') + val('pos', 'top') + val('vertJc', 'bot')))
    const chr = part(b, '0:groupChr.chr'), base = part(b, '0:groupChr.base')
    const chrInk = b.items.filter(i => i.kind === 'glyph' && Math.abs(i.y - chr.y) < 1e-6 && i.y !== base.y)
    const font = stix()
    const chrBottom = Math.max(...chrInk.map(i => i.y - font.glyphBounds((i as { glyphId: number }).glyphId)!.yMin * (i as { scale: number }).scale))
    expect(inkY(b, '0:groupChr.base').top - chrBottom).toBeCloseTo(k('StretchStackGapAboveMin'), 6)
  })
})
