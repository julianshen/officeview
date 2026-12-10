/**
 * Row pitch of matrices and equation arrays, as Word 16.115 sets them (STIX Two Math, 12 pt, measured from a PDF
 * export at 288 dpi): one "line" is the math font's line height (hhea ascender + descender + lineGap, 1.25 em for
 * STIX), rows of ordinary letters sit exactly n lines apart, and tall rows keep lineGap + MathLeading between their
 * boxes.
 */
import { describe, expect, it } from 'vitest'
import { box, k, part, r, stix } from './helpers/layout'

const val = (name: string, v: string | number) => `<m:${name} m:val="${v}"/>`
const matrix = (rows: string[], pr = '') => `<m:m>${pr ? `<m:mPr>${pr}</m:mPr>` : ''}${rows.map(c => `<m:mr><m:e>${c}</m:e></m:mr>`).join('')}</m:m>`
const eqArr = (rows: string[], pr = '') => `<m:eqArr>${pr ? `<m:eqArrPr>${pr}</m:eqArrPr>` : ''}${rows.map(c => `<m:e>${c}</m:e>`).join('')}</m:eqArr>`
const frac = `<m:f><m:num>${r('H')}</m:num><m:den>${r('H')}</m:den></m:f>`
const PT = { display: true, fontSize: 12 }
/** Baseline distances between consecutive rows, in pt at 12 pt. */
const pitches = (body: string, path: (i: number) => string, n: number) => {
  const b = box(body, PT)
  const ys = Array.from({ length: n }, (_, i) => part(b, path(i)).y)
  return ys.slice(1).map((y, i) => y - ys[i])
}
const cell = (i: number) => `0:m.r${i}c0`, row = (i: number) => `0:eqArr.r${i}`

describe('row pitch as Word sets it', () => {
  it('the font exposes its line gap: STIX Two Math is 762 + 238 + 250', () => {
    const font = stix()
    expect([font.ascender, font.descender, font.lineGap]).toEqual([762, -238, 250])
  })

  it('rows of letters are one font line apart: 15 pt at 12 pt, whatever the letters (Word: 14.75–15.0)', () => {
    expect(pitches(matrix([r('H'), r('H'), r('H')]), cell, 3)).toEqual([15, 15])
    expect(pitches(matrix([r('x'), r('x')]), cell, 2)).toEqual([15])
    expect(pitches(eqArr([r('H'), r('H'), r('H')]), row, 3)).toEqual([15, 15])
  })

  it('1.5 lines, double and n half-lines multiply the line (Word: 22.5, 30, 22.5)', () => {
    expect(pitches(matrix([r('H'), r('H')], val('rSpRule', 1)), cell, 2)[0]).toBeCloseTo(22.5, 9)
    expect(pitches(matrix([r('H'), r('H')], val('rSpRule', 2)), cell, 2)[0]).toBeCloseTo(30, 9)
    expect(pitches(matrix([r('H'), r('H')], val('rSpRule', 4) + val('rSp', 3)), cell, 2)[0]).toBeCloseTo(22.5, 9)
  })

  it('exactly 24 pt is 24 pt (Word: 24.0)', () => {
    expect(pitches(matrix([r('H'), r('H')], val('rSpRule', 3) + val('rSp', 480)), cell, 2)[0]).toBeCloseTo(24, 9)
  })

  it('tall rows keep lineGap + MathLeading between their boxes (Word: 4.5–4.75 pt ink to ink)', () => {
    const b = box(matrix([frac, frac]), PT)
    const upper = part(b, cell(0)), lower = part(b, cell(1))
    const gap = (lower.y - lower.ascent) - (upper.y + upper.descent)
    expect(gap).toBeCloseTo((250 + k('MathLeading')) * 12 / 1000, 9)
    const mixed = box(matrix([r('H'), frac, r('H')]), PT)
    const [h1, f, h2] = [0, 1, 2].map(i => part(mixed, cell(i)))
    expect((f.y - f.ascent) - (h1.y + h1.descent)).toBeCloseTo(4.8, 9)
    expect((h2.y - h2.ascent) - (f.y + f.descent)).toBeCloseTo(4.8, 9)
  })
})
