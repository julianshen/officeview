/**
 * Fractions inside a display equation keep their size, as Word 16.115 sets them (STIX Two Math, 12 pt, PDF at
 * 288 dpi): a fraction in a matrix cell is set like a display fraction (23.5 pt of ink for H over H), and a fraction
 * nested in a display fraction keeps full-size letters on the tighter non-display shifts (22.25 pt; the pair with the
 * outer bar 48.75 pt). A fraction in running text still shrinks its parts.
 */
import { describe, expect, it } from 'vitest'
import { box, part, r } from './helpers/layout'

const frac = (n: string, m: string) => `<m:f><m:num>${n}</m:num><m:den>${m}</m:den></m:f>`
const F = frac(r('H'), r('H'))
const matrix = (rows: string[]) => `<m:m>${rows.map(c => `<m:mr><m:e>${c}</m:e></m:mr>`).join('')}</m:m>`
const DISPLAY = { display: true, fontSize: 12 }
const ink = (p: { ascent: number; descent: number }) => p.ascent + p.descent
/** Cap height of H at 12 pt. */
const CAP = ink(box(r('H'), { fontSize: 12 }))

describe('fractions in a display equation keep their size', () => {
  it('a lone display fraction of H over H is about 23.5 pt of ink (Word: 23.5)', () => {
    expect(Math.abs(ink(box(F, DISPLAY)) - 23.5)).toBeLessThan(0.5)
  })

  it('a fraction in a matrix cell is set like the display fraction (Word: 23.5)', () => {
    const cell = part(box(matrix([F, F]), DISPLAY), '0:m.r0c0')
    expect(ink(cell)).toBeCloseTo(ink(box(F, DISPLAY)), 6)
  })

  it('a fraction nested in a display fraction keeps full-size letters (Word: 22.25, and 48.75 for the pair)', () => {
    const b = box(frac(F, F), DISPLAY)
    const inner = part(b, '0:frac.num')
    expect(Math.abs(ink(inner) - 22.25)).toBeLessThan(0.5)
    expect(Math.abs(ink(b) - 48.75)).toBeLessThan(0.75)
    // its H is the same H: no script size
    expect(ink(part(b, '0:frac.num/0:frac.num'))).toBeCloseTo(CAP, 6)
  })

  it('a fraction in running text still shrinks its parts', () => {
    const b = box(F, { fontSize: 12 })
    expect(ink(part(b, '0:frac.num'))).toBeLessThan(CAP * 0.8)
  })
})
