/**
 * A root sign taller than its radicand needs, as Word 16.115 sets it (STIX Two Math, 12 pt, PDF at 288 dpi): the
 * spare height is shared above and below the radicand (TeX's rule), so the sign does not hang below the line. Word's
 * ink for the square root of 2 runs from 12.25 pt above the baseline to 2.25 pt below; for the root of a/b, from
 * 14.0 above to 8.5 below.
 */
import { describe, expect, it } from 'vitest'
import { box, part, r } from './helpers/layout'

const rad = (e: string) => `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg></m:deg><m:e>${e}</m:e></m:rad>`
const frac = (n: string, d: string) => `<m:f><m:num>${n}</m:num><m:den>${d}</m:den></m:f>`
/** The sign's ink above and below the baseline, in pt at 12 pt, inline. */
const sign = (radicand: string) => { const p = part(box(rad(radicand), { fontSize: 12 }), '0:rad.radical'); return { above: p.ascent - p.y, below: p.descent + p.y } }

describe('a root sign taller than needed, as Word sets it', () => {
  it('the square root of 2: 12.25 pt above the baseline, 2.25 pt below', () => {
    const s = sign(r('2'))
    expect(Math.abs(s.above - 12.25)).toBeLessThan(0.4)
    expect(Math.abs(s.below - 2.25)).toBeLessThan(0.3)
  })

  it('the root of a fraction: 14.0 pt above, 8.5 pt below', () => {
    const s = sign(frac(r('a'), r('b')))
    expect(Math.abs(s.above - 14.0)).toBeLessThan(0.45)
    expect(Math.abs(s.below - 8.5)).toBeLessThan(0.45)
  })
})
