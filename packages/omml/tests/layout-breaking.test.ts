/** Display line breaking: plan ruling 14. */
import { describe, expect, it } from 'vitest'
import { DEFAULT_MATH_SETTINGS, type MathBox, type MathSettings } from '../src/index'
import { box, glyphOf, lay, NS, oMath, r, stix } from './helpers/layout'

const para = (...eqs: string[]) => `<m:oMathPara ${NS}>${eqs.map(e => `<m:oMath>${e}</m:oMath>`).join('')}</m:oMathPara>`
const settings = (over: Partial<MathSettings>) => ({ ...DEFAULT_MATH_SETTINGS, wrapIndent: 0, ...over })
/** A run starting a manual break, optionally aligned at an operator of the first line. */
const brk = (t: string, alnAt?: number) => `<m:r><m:rPr><m:brk${alnAt ? ` m:alnAt="${alnAt}"` : ''}/></m:rPr><m:t>${t}</m:t></m:r>`
const frac = (n: string, d: string) => `<m:f><m:num>${n}</m:num><m:den>${d}</m:den></m:f>`
const nary = (base: string) => `<m:nary><m:sub/><m:sup/><m:e>${base}</m:e></m:nary>`
const boxed = (body: string) => `<m:box><m:e>${body}</m:e></m:box>`

const A = glyphOf(0x1d44e), B = glyphOf(0x1d44f), C = glyphOf(0x1d450), PLUS = glyphOf(0x2b), MINUS = glyphOf(0x2212), EQ = glyphOf(0x3d)
const ids = (line: MathBox) => line.items.flatMap(i => (i.kind === 'glyph' ? [i.glyphId] : []))
/** Lines for one display equation laid out at a width just too narrow for it. */
const broken = (body: string, s: Partial<MathSettings> = {}) => {
  const natural = lay(para(body), { display: true }).lines[0].width
  return lay(para(body), { width: natural - 1, settings: settings(s) }).lines
}

describe('display line breaking', () => {
  it('breaks lists the x of each opportunity on display lines and is absent inline', () => {
    const [line] = lay(para(r('a+b=c'))).lines
    const g = line.items.filter(i => i.kind === 'glyph')
    expect(line.breaks).toEqual([g[1].x, g[3].x])
    expect(lay(oMath(r('a+b=c'))).lines[0].breaks).toBeUndefined()
  })

  it('brkBin before: the operator starts the next line', () => {
    expect(broken(r('a+b')).map(ids)).toEqual([[A], [PLUS, B]])
  })

  it('brkBin after: it ends the line', () => {
    expect(broken(r('a+b'), { brkBin: 'after' }).map(ids)).toEqual([[A, PLUS], [B]])
  })

  it('brkBin repeat: it ends the line and starts the next', () => {
    expect(broken(r('a+b'), { brkBin: 'repeat' }).map(ids)).toEqual([[A, PLUS], [PLUS, B]])
  })

  it('brkBinSub -+ ends the line with − and starts the next with +', () => {
    expect(broken(r('a-b'), { brkBin: 'repeat', brkBinSub: '-+' }).map(ids)).toEqual([[A, MINUS], [PLUS, B]])
    expect(broken(r('a-b'), { brkBin: 'repeat', brkBinSub: '+-' }).map(ids)).toEqual([[A, PLUS], [MINUS, B]])
    expect(broken(r('a-b'), { brkBin: 'repeat' }).map(ids)).toEqual([[A, MINUS], [MINUS, B]])
  })

  it('relations always break before', () => {
    expect(broken(r('a=b'), { brkBin: 'after' }).map(ids)).toEqual([[A], [EQ, B]])
  })

  it('nothing breaks inside a fraction, an n-ary argument or a box', () => {
    for (const body of [frac(r('a+b'), r('c')), nary(r('a+b')), boxed(r('a+b'))]) {
      const lines = lay(para(body), { width: 1 }).lines
      expect(lines).toHaveLength(1)
      expect(lines[0].breaks).toEqual([])
    }
  })

  it('all lines of a broken equation carry its index', () => {
    const lines = lay(para(r('x'), r('a+b+c')), { width: box(r('a+b')).width + 1, settings: settings({}) }).lines
    expect(lines.map(l => l.equation)).toEqual([0, 1, 1])
  })

  it('continuation lines start at lMargin + wrapIndent; wrapRight right-aligns them', () => {
    const body = r('a+b')
    const natural = lay(para(body)).lines[0].width
    const width = natural + 72 + 72 - 1
    const [first, second] = lay(para(body), { width, settings: settings({ lMargin: 1440, rMargin: 1440, wrapIndent: 2880 }) }).lines
    expect(first.x).toBeCloseTo(72, 9)
    expect(second.x).toBeCloseTo(72 + 144, 9)
    const right = lay(para(body), { width, settings: settings({ lMargin: 1440, rMargin: 1440, wrapIndent: 2880, wrapRight: true }) }).lines[1]
    expect(right.x! + right.width).toBeCloseTo(width - 72, 9)
  })

  it('a manual m:brk breaks there; alnAt aligns the continuation under that operator of the first line', () => {
    const plain = lay(para(r('a=b') + brk('+c')), { width: 100_000, settings: settings({}) }).lines
    expect(plain.map(ids)).toEqual([[A, EQ, B], [PLUS, C]])
    const [first, second] = lay(para(r('a=b') + brk('+c', 1)), { width: 100_000, settings: settings({}) }).lines
    const eq = first.items.filter(i => i.kind === 'glyph')[1]
    expect(second.x).toBeCloseTo(first.x! + eq.x, 9)
  })

  it('a width narrower than any atom places each atom once and terminates', () => {
    const lines = lay(para(r('a+b+c')), { width: 1, settings: settings({}) }).lines
    expect(lines.map(ids)).toEqual([[A], [PLUS, B], [PLUS, C]])
    const margins = lay(para(r('a+b+c')), { width: 100, settings: settings({ lMargin: 1440, rMargin: 1440 }) }).lines
    expect(margins.flatMap(ids)).toEqual([A, PLUS, B, PLUS, C])
  })

  it('without width, or inline, nothing changes', () => {
    expect(lay(para(r('a+b+c+d+e+f'))).lines).toHaveLength(1)
    expect(lay(oMath(r('a+b+c+d+e+f')), { width: 1 }).lines).toHaveLength(1)
  })
})

describe('an operator that starts a continuation line keeps its binary spacing after it', () => {
  it('+ at the start of a line is followed by a medium space (Word), not set as ordinary', () => {
    const [, second] = broken(r('a+b'))
    const [plus, b] = second.items.filter(i => i.kind === 'glyph')
    const gap = b.x - (plus.x + stix().advance(PLUS) * (plus as { scale: number }).scale)
    expect(gap).toBeCloseTo((4 * 1000) / 18, 6)
  })
})
