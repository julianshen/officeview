/** Stage 3 final-review fixes: break substitutions, forced breaks, counted fill work, fit = placement, dispDef, exact pitch, finite placement. */
import { describe, expect, it } from 'vitest'
import { DEFAULT_MATH_SETTINGS, layout, parse, type MathBox, type MathSettings, type MathTree } from '../src/index'
import { fillLines, type Opportunity } from '../src/layout/breaking'
import { box, glyphOf, k, lay, NS, part, r, reason, stix } from './helpers/layout'

const para = (...eqs: string[]) => `<m:oMathPara ${NS}>${eqs.map(e => `<m:oMath>${e}</m:oMath>`).join('')}</m:oMathPara>`
const settings = (over: Partial<MathSettings>) => ({ ...DEFAULT_MATH_SETTINGS, wrapIndent: 0, ...over })
const ids = (line: MathBox) => line.items.flatMap(i => (i.kind === 'glyph' ? [i.glyphId] : []))
const brk = (t: string, alnAt?: number) => `<m:r><m:rPr><m:brk${alnAt ? ` m:alnAt="${alnAt}"` : ''}/></m:rPr><m:t>${t}</m:t></m:r>`
const A = glyphOf(0x1d44e), B = glyphOf(0x1d44f), PLUS = glyphOf(0x2b), MINUS = glyphOf(0x2212), SLASH = glyphOf(0x338)

describe('final review: break substitutions keep the operator', () => {
  it('a minus carrying a combining mark is repeated whole, never rewritten by brkBinSub (C1)', () => {
    const body = r('a-̸b')
    const natural = lay(para(body)).lines[0].width
    const lines = lay(para(body), { width: natural - 1, settings: settings({ brkBin: 'repeat', brkBinSub: '+-' }) }).lines
    expect(lines.map(ids)).toEqual([[A, MINUS, SLASH], [MINUS, SLASH, B]])
  })

  it('a manual break at the same boundary as an automatic repeat wins, keeping the single minus and alnAt (C2)', () => {
    const lines = lay(para(r('a-') + brk('b', 1)), { width: 1, settings: settings({ brkBin: 'repeat', brkBinSub: '+-' }) }).lines
    expect(lines.map(ids)).toEqual([[A, MINUS], [B]])
    const minusX = lines[0].items.filter(i => i.kind === 'glyph')[1].x
    expect(lines[1].x).toBeCloseTo(lines[0].x! + minusX, 9)
  })
})

describe('final review: the greedy fill does counted, linear work (I1)', () => {
  it('fillLines charges its scans, and the charge stays linear in the opportunities', () => {
    const n = 2000
    const opportunities: Opportunity[] = Array.from({ length: n }, (_, i) => ({ index: i + 1, kind: 'before', minus: false, forced: false }))
    let spent = 0
    const lines = fillLines(n + 1, opportunities, i => i * 10, i => i * 10 + 9, () => 0, () => 1, units => { spent += units })
    expect(lines).toHaveLength(n + 1)
    expect(spent).toBeGreaterThan(0)
    expect(spent).toBeLessThanOrEqual(4 * (n + 1))
  })
})

describe('final review: the fill measures lines as they are placed (I2)', () => {
  it('a trailing operator keeps its binary space, so the line the fill chose has exactly the width it measured', () => {
    const [row] = lay(para(r('a+b+c'))).lines
    const g = row.items.filter(i => i.kind === 'glyph')
    const lineWidth = g[3].x + stix().advance(PLUS)
    const [first] = lay(para(r('a+b+c')), { width: lineWidth + 0.5, settings: settings({ brkBin: 'after' }) }).lines
    expect(ids(first)).toEqual([A, PLUS, B, PLUS])
    expect(first.width).toBeCloseTo(lineWidth, 6)
  })

  it('no emitted line with more than one atom overflows its available width, in every brkBin mode', () => {
    const body = r('a+b+c+d+e+f')
    const natural = lay(para(body)).lines[0].width
    for (const brkBin of ['before', 'after', 'repeat'] as const) {
      for (let width = natural / 6; width < natural; width += natural / 37) {
        for (const line of lay(para(body), { width, settings: settings({ brkBin }) }).lines) {
          // The shortest possible line (operator and one atom; with repeat, lead + atom + operator) may overflow.
          if (ids(line).length > (brkBin === 'repeat' ? 3 : 2)) expect([brkBin, width, line.width <= width + 1e-9]).toEqual([brkBin, width, true])
        }
      }
    }
  })
})

describe('final review: settings and placement', () => {
  it('dispDef off also turns off wrapRight: continuation lines start at 0 (I3)', () => {
    const body = r('a+b')
    const natural = lay(para(body)).lines[0].width
    const lines = lay(para(body), { width: natural - 1, settings: settings({ dispDef: false, wrapRight: true }) }).lines
    expect(lines).toHaveLength(2)
    expect(lines[1].x).toBe(0)
  })

  it('an exact-pitch matrix centres on the axis using every row, not just the first and last (I4)', () => {
    const frac = `<m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`
    const tall = `<m:f><m:num>${frac}</m:num><m:den>${frac}</m:den></m:f>`
    const mat = `<m:m><m:mPr><m:rSpRule m:val="3"/><m:rSp m:val="20"/></m:mPr><m:mr><m:e>${r('a')}</m:e></m:mr><m:mr><m:e>${tall}</m:e></m:mr><m:mr><m:e>${r('b')}</m:e></m:mr></m:m>`
    const b = box(mat)
    const rows = ['0:m.r0c0', '0:m.r1c0', '0:m.r2c0'].map(p => part(b, p))
    const top = Math.min(...rows.map(p => p.y - p.ascent)), bottom = Math.max(...rows.map(p => p.y + p.descent))
    expect((top + bottom) / 2).toBeCloseTo(-k('AxisHeight'), 6)
    expect(rows[1].y - rows[0].y).toBeCloseTo(1, 9)
  })

  it('a unit conversion that overflows refuses instead of returning infinite placement (I5)', () => {
    const big = { unitsPerPoint: Number.MAX_VALUE, width: 1e300 }
    expect(reason(para(r('a')), { ...big, settings: settings({ rMargin: 1440, defJc: 'right' }) })).toBe('invalid-option')
    expect(reason(para(r('a+b+c')), { ...big, width: 1, settings: settings({ wrapIndent: 1440 }) })).toBe('invalid-option')
  })

  it('a tree that is not a MathTree refuses instead of throwing (I5)', () => {
    for (const bad of [null, undefined, 7, {}, { kind: 'oMath', equations: 'x' }]) {
      const run = () => layout(bad as unknown as MathTree, { font: stix(), fontSize: 10 })
      expect(run).not.toThrow()
      expect(run()).toMatchObject({ refused: true, reason: 'invalid-option' })
    }
    const ok = parse(para(r('a')))
    if ('refused' in ok) throw new Error('parse')
    expect('refused' in layout(ok, { font: stix(), fontSize: 10 })).toBe(false)
  })

})
