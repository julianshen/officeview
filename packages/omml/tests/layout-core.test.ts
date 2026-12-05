/** Stage 2 layout entry: options, lines, runs, refusals, parts and the painter. */
import { describe, expect, it } from 'vitest'
import { draw, layout, parse, type MathFont } from '../src/index'
import { box, glyphOf, lay, NS, oMath, r, reason, stix, tryLayout } from './helpers/layout'
import { recordingCtx } from './helpers/recording-ctx'

describe('layout: lines and options', () => {
  it('a single run lays out its glyphs left to right on the baseline', () => {
    const font = stix()
    const b = box(r('x', 'p'), { fontSize: 16 })
    const g = glyphOf(0x78)
    const s = 16 / font.unitsPerEm
    expect(b.items).toEqual([{ kind: 'glyph', glyphId: g, x: 0, y: 0, scale: s }])
    const bounds = font.glyphBounds(g)!
    expect(b.width).toBeCloseTo(font.advance(g) * s, 9)
    expect(b.ascent).toBeCloseTo(bounds.yMax * s, 9)
    expect(b.descent).toBeCloseTo(-bounds.yMin * s, 9)
    expect(b.font).toBe(font)
  })

  it('glyphs advance left to right', () => {
    const b = box(r('12', 'p'))
    expect(b.items.map(i => i.x)).toEqual([0, stix().advance(glyphOf(0x31))])
  })

  it('oMathPara gives one line per equation and is display by default', () => {
    const para = lay(`<m:oMathPara ${NS}><m:oMath>${r('a')}</m:oMath><m:oMath>${r('b')}</m:oMath></m:oMathPara>`)
    expect(para.display).toBe(true)
    expect(para.lines).toHaveLength(2)
    expect(lay(oMath(r('a'))).display).toBe(false)
    expect(lay(oMath(r('a')), { display: true }).display).toBe(true)
  })

  it('jc is passed through unchanged', () => {
    const para = lay(`<m:oMathPara ${NS}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${r('a')}</m:oMath></m:oMathPara>`)
    expect(para.jc).toBe('left')
    expect(lay(oMath(r('a'))).jc).toBeUndefined()
  })

  it('space characters advance without drawing', () => {
    const b = box(r(' ', 'p'))
    expect(b.width).toBeGreaterThan(0)
    expect(b.items).toEqual([])
  })

  it('a character the font lacks refuses with missing-glyph', () => {
    const out = tryLayout(oMath(r('\u{10FFFF}', 'p')))
    expect(out).toMatchObject({ refused: true, reason: 'missing-glyph' })
    expect('refused' in out && out.detail).toContain('10ffff')
  })

  it.each([0, -1, NaN, Infinity])('fontSize %s refuses with invalid-option', fontSize => {
    expect(reason(oMath(r('a')), { fontSize })).toBe('invalid-option')
  })

  it('a font that is not a loaded MathFont refuses with invalid-option', () => {
    expect(reason(oMath(r('a')), { font: {} as MathFont })).toBe('invalid-option')
    const tree = parse(oMath(r('a')))
    if ('refused' in tree) throw new Error('parse')
    expect(() => layout(tree, undefined as never)).not.toThrow()
    expect(layout(tree, undefined as never)).toMatchObject({ reason: 'invalid-option' })
  })

  const unsupported: Record<string, string> = {
    sPre: `<m:sPre><m:sub>${r('a')}</m:sub><m:sup>${r('b')}</m:sup><m:e>${r('c')}</m:e></m:sPre>`,
    box: `<m:box><m:e>${r('a')}</m:e></m:box>`,
    borderBox: `<m:borderBox><m:e>${r('a')}</m:e></m:borderBox>`,
    groupChr: `<m:groupChr><m:e>${r('a')}</m:e></m:groupChr>`,
    m: `<m:m><m:mr><m:e>${r('a')}</m:e></m:mr></m:m>`,
    eqArr: `<m:eqArr><m:e>${r('a')}</m:e></m:eqArr>`,
    phant: `<m:phant><m:e>${r('a')}</m:e></m:phant>`,
  }
  it.each(Object.keys(unsupported))('%s refuses with layout-unsupported', kind => {
    const out = tryLayout(oMath(unsupported[kind]))
    expect(out).toMatchObject({ refused: true, reason: 'layout-unsupported' })
    expect('refused' in out && out.detail).toContain(kind)
  })

  it('parts are present only when asked for', () => {
    expect(box(r('a'), { parts: false }).parts).toBeUndefined()
    expect(box(r('a')).parts?.map(p => p.path)).toEqual(['0:run'])
  })
})

describe('draw', () => {
  it('draw replays glyphs as paths and rules as fillRect, in caller units', () => {
    const font = stix()
    const b = box(r('1', 'p'), { fontSize: 20 })
    const ctx = recordingCtx()
    draw(ctx, b, 10, 20, { color: '#123' })
    const g = glyphOf(0x31)
    const s = 20 / font.unitsPerEm
    const outline = font.outline(g)
    if ('refused' in outline) throw new Error('outline')
    const tx = (px: number) => 10 + px * s, ty = (py: number) => 20 - py * s
    const expected: unknown[] = [['save'], ['fillStyle', '#123'], ['beginPath']]
    for (const cmd of outline) {
      if (cmd[0] === 'M') expected.push(['moveTo', tx(cmd[1]), ty(cmd[2])])
      else if (cmd[0] === 'L') expected.push(['lineTo', tx(cmd[1]), ty(cmd[2])])
      else if (cmd[0] === 'C') expected.push(['bezierCurveTo', tx(cmd[1]), ty(cmd[2]), tx(cmd[3]), ty(cmd[4]), tx(cmd[5]), ty(cmd[6])])
      else expected.push(['closePath'])
    }
    expected.push(['fill'], ['restore'])
    expect(ctx.calls).toEqual(expected)
  })

  it('the default colour is black and rules are fillRect', () => {
    const b = { ...box(r('1', 'p')), items: [{ kind: 'rule' as const, x: 1, y: -2, w: 3, h: 4 }] }
    const ctx = recordingCtx()
    draw(ctx, b, 10, 20)
    expect(ctx.calls).toEqual([['save'], ['fillStyle', '#000'], ['fillRect', 11, 18, 3, 4], ['restore']])
  })
})
