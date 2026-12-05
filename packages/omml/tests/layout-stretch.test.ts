/** Stretchy glyphs: size variants and glyph assemblies (OpenType MATH MathGlyphConstruction / GlyphAssembly). */
import { describe, expect, it } from 'vitest'
import { loadFont, LAYOUT_LIMITS, type MathFont } from '../src/index'
import { stretchGlyph, type StretchedGlyph } from '../src/layout/stretch'
import { glyphOf, stix } from './helpers/layout'
import { fontWithVerticalAssembly, type Part } from './helpers/math-table'

const ok = (out: ReturnType<typeof stretchGlyph>): StretchedGlyph => {
  if ('refused' in out) throw new Error(`refused: ${out.reason} ${out.detail}`)
  return out
}

function load(bytes: Uint8Array): MathFont {
  const font = loadFont(bytes)
  if ('refused' in font) throw new Error(font.reason)
  return font
}

describe('stretchGlyph', () => {
  const font = stix()
  const paren = glyphOf(0x28)
  const construction = font.verticalConstruction(paren)!

  it('a small target picks the base glyph; a larger one the first variant that covers it', () => {
    expect(ok(stretchGlyph(font, paren, 'vertical', 0)).parts).toEqual([{ glyphId: construction.variants[0].glyphId, offset: 0 }])
    for (const v of construction.variants) {
      const out = ok(stretchGlyph(font, paren, 'vertical', v.advance))
      const first = construction.variants.find(w => w.advance >= v.advance)!
      expect(out.parts).toEqual([{ glyphId: first.glyphId, offset: 0 }])
      expect(out.size).toBe(first.advance)
    }
  })

  it('a target past the largest variant builds an assembly of exactly that size', () => {
    const out = ok(stretchGlyph(font, paren, 'vertical', 5000))
    const parts = construction.assembly!.parts
    expect(out.size).toBeCloseTo(5000, 3)
    expect(out.parts.length).toBeGreaterThan(parts.length - 1)
    const byId = new Map(parts.map(p => [p.glyphId, p]))
    for (let i = 1; i < out.parts.length; i++) {
      const prev = byId.get(out.parts[i - 1].glyphId)!
      const overlap = out.parts[i - 1].offset + prev.fullAdvance - out.parts[i].offset
      expect(overlap).toBeGreaterThanOrEqual(font.minConnectorOverlap - 1e-9)
    }
    expect(out.parts[0].glyphId).toBe(parts[0].glyphId)
    expect(out.parts[out.parts.length - 1].glyphId).toBe(parts[parts.length - 1].glyphId)
    const last = out.parts[out.parts.length - 1]
    expect(last.offset + byId.get(last.glyphId)!.fullAdvance).toBeCloseTo(5000, 3)
  })

  it('horizontal: U+0302 over a wide base uses its horizontal construction', () => {
    const hat = glyphOf(0x302)
    const out = ok(stretchGlyph(font, hat, 'horizontal', 2000))
    expect(out.parts.every(p => p.glyphId !== hat)).toBe(true)
    expect(out.size).toBeGreaterThan(font.advance(hat))
  })

  it('a glyph without a construction is itself', () => {
    const x = glyphOf(0x78)
    expect(ok(stretchGlyph(font, x, 'vertical', 5000)).parts).toEqual([{ glyphId: x, offset: 0 }])
  })

  const part = (extender: boolean, fullAdvance = 500): Part => ({ glyphId: paren, startConnector: 100, endConnector: 100, fullAdvance, extender })

  it('an extender that adds no length refuses with bad-assembly', () => {
    const bad = load(fontWithVerticalAssembly(paren, [part(false), part(true, 50), part(false)], 50))
    expect(stretchGlyph(bad, paren, 'vertical', 5000)).toMatchObject({ refused: true, reason: 'bad-assembly' })
  })

  it('a target needing more than assemblyParts parts refuses with layout-too-large, and the limit itself lays out', () => {
    const f = load(fontWithVerticalAssembly(paren, [part(false), part(true), part(false)], 50))
    // n parts, all 500 long with overlap 50: max length 500n - 50(n - 1) = 450n + 50.
    const limit = LAYOUT_LIMITS.assemblyParts
    const atLimit = ok(stretchGlyph(f, paren, 'vertical', 450 * limit + 50))
    expect(atLimit.parts).toHaveLength(limit)
    expect(stretchGlyph(f, paren, 'vertical', 450 * limit + 51)).toMatchObject({ refused: true, reason: 'layout-too-large' })
  })
})
