/**
 * Growing delimiters fall short of their content as Word 16.115 sets them (STIX Two Math, 12 pt, PDF at 288 dpi,
 * a sweep of two-row matrices with exact row pitch): the delimiter must cover the larger of 5/6 of the symmetric
 * target and the target less 5 pt. The first glyph variant that tall is used, else an assembly of exactly that size.
 * The 5 pt belong to 12 pt text: a second capture (2026-12-25, inline a/b in parentheses at 10, 12, 24 and 48 pt) has
 * the same variant at every size, so the shortfall grows with the text.
 */
import { describe, expect, it } from 'vitest'
import { box, part, r } from './helpers/layout'

const val = (name: string, v: string | number) => `<m:${name} m:val="${v}"/>`
const d = (e: string) => `<m:d><m:e>${e}</m:e></m:d>`
const frac = (n: string, m: string) => `<m:f><m:num>${n}</m:num><m:den>${m}</m:den></m:f>`
const rows = (n: number, pr = '') => `<m:m>${pr ? `<m:mPr>${pr}</m:mPr>` : ''}${Array.from({ length: n }, () => `<m:mr><m:e>${r('H')}</m:e></m:mr>`).join('')}</m:m>`
const exact = (twips: number) => rows(2, val('rSpRule', 3) + val('rSp', twips))
/** The open parenthesis's height in pt at 12 pt. */
const paren = (body: string) => { const p = part(box(d(body), { display: true, fontSize: 12 }), '0:d.open'); return p.ascent + p.descent }
/** STIX Two Math's parenthesis variants at 12 pt. */
const V = { v0: 11.2, v3: 20.0, v4: 22.88, v5: 25.74, v6: 28.62, v7: 31.5, v8: 34.38 }

describe('delimiter shortfall as Word sets it', () => {
  it('(H) keeps the base glyph (Word: 11.25 pt)', () => { expect(paren(r('H'))).toBeCloseTo(V.v0, 1) })

  it('two rows a line apart take the 20 pt variant, three rows the 34.4 pt one (Word: 20.0, 34.5)', () => {
    expect(paren(rows(2))).toBeCloseTo(V.v3, 1)
    expect(paren(rows(3))).toBeCloseTo(V.v8, 1)
  })

  it('a variant gives way to the next where Word\'s does, as the rows move apart', () => {
    // exact pitch in twips → Word's parenthesis
    expect(paren(exact(320))).toBeCloseTo(V.v3, 1)   // 16.0 pt: 20.0
    expect(paren(exact(330))).toBeCloseTo(V.v4, 1)   // 16.5 pt: 23.0
    expect(paren(exact(390))).toBeCloseTo(V.v4, 1)   // 19.5 pt: 23.0
    expect(paren(exact(400))).toBeCloseTo(V.v5, 1)   // 20.0 pt: 25.75
    expect(paren(exact(440))).toBeCloseTo(V.v5, 1)   // 22 pt: 25.75
    expect(paren(exact(460))).toBeCloseTo(V.v6, 1)   // 23 pt: 28.75
    expect(paren(exact(500))).toBeCloseTo(V.v6, 1)   // 25 pt: 28.75
    expect(paren(exact(520))).toBeCloseTo(V.v7, 1)   // 26 pt: 31.5
  })

  it('past the largest variant the assembly is the target less 5 pt (Word: 48.0 for four rows, 78.0 for six)', () => {
    expect(paren(rows(4))).toBeCloseTo(48, 0)
    expect(paren(rows(6))).toBeCloseTo(78, 0)
  })

  it.each([10, 12, 24, 48])('an inline fraction takes the same variant at %i pt (Word: 1.41 to 1.43 em)', size => {
    const p = part(box(d(frac(r('a'), r('b'))), { fontSize: size }), '0:d.open')
    expect((p.ascent + p.descent) / size).toBeCloseTo(1.427, 2)
  })

  it('past the largest variant the shortfall still grows with the text', () => {
    const at = (size: number) => { const p = part(box(d(rows(6)), { display: true, fontSize: size }), '0:d.open'); return (p.ascent + p.descent) / size }
    expect(at(48)).toBeCloseTo(at(12), 6)
  })

  it('a display fraction takes the 22.9 pt variant (Word: 23.0)', () => {
    expect(paren(frac(r('H'), r('H')))).toBeCloseTo(V.v4, 1)
  })
})
