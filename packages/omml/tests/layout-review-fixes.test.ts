/** Final-review fixes for stage 2 layout: absent characters, combining marks, the option boundary, assembly joints, work bounds, script shifts, root degrees. */
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { draw, layout, loadFont, parse, type DrawItem, type MathBox, type MathCanvas, type MathFont } from '../src/index'
import { stretchGlyph } from '../src/layout/stretch'
import { box, glyphOf, k, oMath, part, r, reason, stix, tryLayout } from './helpers/layout'
import { fontWithVerticalAssembly } from './helpers/math-table'

const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const glyphs = (b: MathBox) => b.items.flatMap(i => (i.kind === 'glyph' ? [i] : []))

describe('explicitly absent characters (m:chr with no value)', () => {
  it('an n-ary with no operator character keeps its limits and base', () => {
    const b = box(`<m:nary><m:naryPr><m:chr/></m:naryPr><m:sub>${r('i')}</m:sub><m:sup>${r('n')}</m:sup><m:e>${r('x')}</m:e></m:nary>`, { display: true })
    expect(part(b, '0:nary.op').width).toBe(0)
    expect(part(b, '0:nary.sub').width).toBeGreaterThan(0)
    expect(part(b, '0:nary.sup').width).toBeGreaterThan(0)
    expect(part(b, '0:nary.base').width).toBeGreaterThan(0)
  })

  it('an accent with no character is just its base', () => {
    const b = box(`<m:acc><m:accPr><m:chr/></m:accPr><m:e>${r('x')}</m:e></m:acc>`)
    expect(b.parts?.some(p => p.path === '0:acc.accent')).toBe(false)
    expect(glyphs(b).map(g => g.glyphId)).toEqual([glyphOf(0x1d465)])
  })
})

describe('combining marks inside a run attach to their base', () => {
  it('a decomposed î puts the hat attachment on the i attachment, and adds no width', () => {
    const font = stix()
    const b = box(r('î'), { fontSize: 48 })
    const [base, mark] = glyphs(b)
    const s = 48 / 1000
    const baseAttach = base.x + (font.topAccentAttachment(base.glyphId) ?? font.advance(base.glyphId) / 2) * s
    const markAttach = mark.x + (font.topAccentAttachment(mark.glyphId) ?? 0) * s
    expect(markAttach).toBeCloseTo(baseAttach, 6)
    expect(b.width).toBeCloseTo(font.advance(base.glyphId) * s, 6)
    expect(mark.y).toBeLessThanOrEqual(0)
  })
})

describe('the option boundary', () => {
  it('a font-shaped object that loadFont did not return refuses with invalid-option', () => {
    const font = stix()
    const fake = Object.create(null) as Record<string, unknown>
    for (const key of ['unitsPerEm', 'ascender', 'descender', 'numGlyphs', 'constants', 'minConnectorOverlap']) fake[key] = (font as unknown as Record<string, unknown>)[key]
    for (const key of ['glyphForCodePoint', 'advance', 'outline', 'glyphBounds', 'italicCorrection', 'topAccentAttachment', 'isExtendedShape', 'mathKern', 'verticalConstruction', 'horizontalConstruction', 'scriptVariant']) {
      fake[key] = (...args: unknown[]) => (font as unknown as Record<string, (...a: unknown[]) => unknown>)[key](...args)
    }
    expect(reason(oMath(r('a')), { font: fake as unknown as MathFont })).toBe('invalid-option')
  })

  it('sizes that give non-finite or zero-scale geometry refuse with invalid-option', () => {
    expect(reason(oMath(r('a')), { fontSize: Number.MAX_VALUE })).toBe('invalid-option')
    expect(reason(oMath(r('a')), { fontSize: Number.MIN_VALUE })).toBe('invalid-option')
  })

  it('a throwing option accessor or an option of the wrong type refuses instead of throwing', () => {
    const tree = parse(oMath(r('a')))
    if ('refused' in tree) throw new Error('parse')
    const throwing = { font: stix(), get fontSize(): number { throw new Error('accessor') } }
    expect(() => layout(tree, throwing)).not.toThrow()
    expect(layout(tree, throwing)).toMatchObject({ refused: true, reason: 'invalid-option' })
    expect(layout(tree, { font: stix(), fontSize: 10, display: 'yes' as unknown as boolean })).toMatchObject({ reason: 'invalid-option' })
    expect(layout(tree, { font: stix(), fontSize: 10, settings: { intLim: 'sideways' } as never })).toMatchObject({ reason: 'invalid-option' })
  })
})

describe('assembly joints', () => {
  it('a joint whose connectors are shorter than minConnectorOverlap refuses with bad-assembly', () => {
    const paren = glyphOf(0x28)
    const part = (extender: boolean) => ({ glyphId: paren, startConnector: 10, endConnector: 10, fullAdvance: 500, extender })
    const bytes = fontWithVerticalAssembly(paren, [part(false), part(true), part(false)], 50)
    const font = loadFont(bytes)
    if ('refused' in font) throw new Error(font.reason)
    expect(stretchGlyph(font, paren, 'vertical', 3000)).toMatchObject({ refused: true, reason: 'bad-assembly' })
  })

  it("STIX's parenthesis assembly keeps every overlap within both connectors", () => {
    const font = stix()
    const paren = glyphOf(0x28)
    const out = stretchGlyph(font, paren, 'vertical', 5000)
    if ('refused' in out) throw new Error(out.reason)
    const byId = new Map(font.verticalConstruction(paren)!.assembly!.parts.map(p => [p.glyphId, p]))
    for (let i = 1; i < out.parts.length; i++) {
      const prev = byId.get(out.parts[i - 1].glyphId)!, next = byId.get(out.parts[i].glyphId)!
      const overlap = out.parts[i - 1].offset + prev.fullAdvance - out.parts[i].offset
      expect(overlap).toBeGreaterThanOrEqual(font.minConnectorOverlap - 1e-9)
      expect(overlap).toBeLessThanOrEqual(Math.min(prev.endConnector, next.startConnector) + 1e-9)
    }
  })
})

describe('layout work is bounded in counted units, not just draw items', () => {
  const nest = (depth: number, inner: string) => {
    let body = inner
    for (let i = 0; i < depth; i++) body = `<m:func><m:fName>${r('f', 'p')}</m:fName><m:e>${body}</m:e></m:func>`
    return body
  }
  const wide = r(' '.repeat(60_000))

  it('glyphless content nested deep with parts on refuses with layout-too-large; with parts off it lays out', () => {
    expect(reason(oMath(nest(60, wide)), { parts: true })).toBe('layout-too-large')
    expect(reason(oMath(nest(60, wide)), { parts: false })).toBe('ok')
  })

  it('an ordinary equation is far inside the budget with parts on', () => {
    expect(reason(oMath(nest(20, r('x'))), { parts: true })).toBe('ok')
  })
})

describe('scripts on a single-glyph base follow MathML Core', () => {
  it('both scripts on italic f keep the single-script ink constraints', () => {
    const b = box(`<m:sSubSup><m:e>${r('f')}</m:e><m:sub>${r('2')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>`)
    const base = part(b, '0:sSubSup.base'), sub = part(b, '0:sSubSup.sub'), sup = part(b, '0:sSubSup.sup')
    expect(sub.y).toBeGreaterThanOrEqual(Math.max(k('SubscriptShiftDown'), base.descent + k('SubscriptBaselineDropMin')) - 1e-6)
    expect(-sup.y).toBeGreaterThanOrEqual(Math.max(k('SuperscriptShiftUp'), base.ascent - k('SuperscriptBaselineDropMax')) - 1e-6)
    expect(top(sub) - (sup.y + sup.descent)).toBeGreaterThanOrEqual(k('SubSuperscriptGapMin') - 1e-6)
  })
})

describe('root degrees with descenders', () => {
  it('an italic j degree does not touch the radical sign ink (48 px raster)', () => {
    const b = tryLayout(oMath(`<m:rad><m:deg>${r('j')}</m:deg><m:e>${r('x')}</m:e></m:rad>`), { fontSize: 48 })
    if ('refused' in b) throw new Error(b.reason)
    const line = b.lines[0]
    const sign = part(line, '0:rad.radical')
    const jGlyph = stix().scriptVariant(glyphOf(0x1d457), 2)
    const mask = (items: DrawItem[]) => {
      const canvas = createCanvas(Math.ceil(line.width) + 4, Math.ceil(line.ascent + line.descent) + 4)
      draw(canvas.getContext('2d') as unknown as MathCanvas, { ...line, items } as MathBox, 2, 2 + line.ascent)
      return canvas.getContext('2d').getImageData(0, 0, canvas.width, canvas.height).data
    }
    const degInk = mask(line.items.filter(i => i.kind === 'glyph' && i.glyphId === jGlyph))
    const signInk = mask(line.items.filter(i => i.kind === 'glyph' && i.x === sign.x))
    expect(line.items.some(i => i.kind === 'glyph' && i.glyphId === jGlyph)).toBe(true)
    let touching = 0
    for (let a = 3; a < degInk.length; a += 4) if (degInk[a] > 32 && signInk[a] > 32) touching++
    expect(touching).toBe(0)
  })

  it('the degree bottom (not its baseline) sits RadicalDegreeBottomRaisePercent up the root', () => {
    const b = box(`<m:rad><m:deg>${r('j')}</m:deg><m:e>${r('x')}</m:e></m:rad>`)
    const plain = box(`<m:rad><m:radPr><m:degHide/></m:radPr><m:deg/><m:e>${r('x')}</m:e></m:rad>`)
    const deg = part(b, '0:rad.deg')
    const raise = (k('RadicalDegreeBottomRaisePercent') / 100) * (plain.ascent + plain.descent)
    expect(deg.y + deg.descent).toBeCloseTo(plain.descent - raise, 6)
    expect(deg.x).toBeCloseTo(Math.max(0, k('RadicalKernBeforeDegree')), 9)
  })
})
