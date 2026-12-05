/** PR #142 review: alnAt continuation fill, eqArr alignment at the marked atom, and the draw-item limit on emitted output. */
import { describe, expect, it } from 'vitest'
import { DEFAULT_MATH_SETTINGS, LAYOUT_LIMITS, type MathBox, type MathSettings } from '../src/index'
import { box, glyphOf, lay, NS, r, reason } from './helpers/layout'

const para = (...eqs: string[]) => `<m:oMathPara ${NS}>${eqs.map(e => `<m:oMath>${e}</m:oMath>`).join('')}</m:oMathPara>`
const settings = (over: Partial<MathSettings>) => ({ ...DEFAULT_MATH_SETTINGS, wrapIndent: 0, ...over })
const brk = (t: string, alnAt?: number) => `<m:r><m:rPr><m:brk${alnAt ? ` m:alnAt="${alnAt}"` : ''}/></m:rPr><m:t>${t}</m:t></m:r>`
const glyphs = (line: MathBox) => line.items.filter(i => i.kind === 'glyph').length

describe('PR review: alnAt continuations break before overflowing', () => {
  it('a continuation aligned under the first line’s = breaks so it ends within the width', () => {
    const width = 5000
    const lines = lay(para(r('aaaa=b') + brk('+c+d+e', 1)), { width, settings: settings({}) }).lines
    expect(lines.length).toBeGreaterThan(2)
    for (const line of lines) {
      // The shortest line (an operator and one atom) may still overflow; every longer one fits.
      if (glyphs(line) > 2) expect(line.x! + line.width).toBeLessThanOrEqual(width + 1e-9)
    }
  })

  it('every line after the aligned one keeps the ordinary continuation indent', () => {
    const lines = lay(para(r('aaaa=b') + brk('+c+d+e', 1)), { width: 5000, settings: settings({ wrapIndent: 1440 }) }).lines
    for (const line of lines.slice(2)) expect(line.x).toBeCloseTo(72, 9)
  })
})

describe('PR review: equation-array rows align at the marked atom itself', () => {
  const eqArr = (rows: string[]) => `<m:eqArr>${rows.map(row => `<m:e>${row}</m:e>`).join('')}</m:eqArr>`
  const aln = (t: string) => `<m:r><m:rPr><m:aln/></m:rPr><m:t>${t}</m:t></m:r>`
  const EQ = glyphOf(0x3d)

  it('a continuation row with an empty left side puts its = under the first row’s =', () => {
    const b = box(eqArr([r('x') + aln('=1'), aln('=2')]))
    const [first, second] = b.items.filter(i => i.kind === 'glyph' && i.glyphId === EQ).sort((p, q) => p.y - q.y).map(i => i.x)
    expect(second).toBeCloseTo(first, 9)
  })
})

describe('PR review: the draw-item limit counts what is emitted', () => {
  const body = r('a+'.repeat(49_999) + 'a')
  const opts = (brkBin: 'before' | 'repeat') => ({ width: 1, parts: false, settings: settings({ brkBin }) })

  it('repeated operators count against LAYOUT_LIMITS.drawItems: over the limit refuses layout-too-large', () => {
    expect(reason(para(body), opts('repeat'))).toBe('layout-too-large')
  })

  it('the same equation broken without repeats stays within the limit and lays out', () => {
    const out = lay(para(body), opts('before'))
    const total = out.lines.reduce((n, l) => n + l.items.length, 0)
    expect(total).toBe(99_999)
    expect(total).toBeLessThanOrEqual(LAYOUT_LIMITS.drawItems)
  })
})
