/** Equation array (m:eqArr): plan rulings 3, 5 and 7; and every construct now lays out. */
import { describe, expect, it } from 'vitest'
import { LAYOUT_LIMITS, type MathBox } from '../src/index'
import { box, glyphOf, lay, oMath, part, r, reason } from './helpers/layout'

const eqArr = (rows: string[], pr = '') => `<m:eqArr>${pr ? `<m:eqArrPr>${pr}</m:eqArrPr>` : ''}${rows.map(row => `<m:e>${row}</m:e>`).join('')}</m:eqArr>`
/** A run that starts an alignment point. */
const aln = (t: string) => `<m:r><m:rPr><m:aln/></m:rPr><m:t>${t}</m:t></m:r>`
const val = (name: string, v: string | number) => `<m:${name} m:val="${v}"/>`
const top = (p: { y: number; ascent: number }) => p.y - p.ascent
const bottom = (p: { y: number; descent: number }) => p.y + p.descent
/** x of the glyphs for a code point, top to bottom. */
const xsOf = (b: MathBox, cp: number) => b.items.filter(i => i.kind === 'glyph' && i.glyphId === glyphOf(cp)).sort((p, q) => p.y - q.y).map(i => i.x)

describe('equation array', () => {
  it('eqArr lays out; rows stack top to bottom', () => {
    expect(reason(oMath(eqArr([r('a')])))).toBe('ok')
    const b = box(eqArr([r('a'), r('b'), r('c')]))
    expect(bottom(part(b, '0:eqArr.r0'))).toBeLessThan(top(part(b, '0:eqArr.r1')))
    expect(bottom(part(b, '0:eqArr.r1'))).toBeLessThan(top(part(b, '0:eqArr.r2')))
  })

  it('rows align at their first alignment point: the = signs share an x', () => {
    const b = box(eqArr([r('x') + aln('=1'), r('xyz') + aln('=2')]))
    const [first, second] = xsOf(b, 0x3d)
    expect(first).toBeCloseTo(second, 9)
  })

  it('two alignment points: segments alternate right- and left-aligned, so the third is right-aligned', () => {
    const b = box(eqArr([r('a') + aln('=bb') + aln('+c'), r('aaa') + aln('=b') + aln('+ccc')]))
    const [eq1, eq2] = xsOf(b, 0x3d)
    expect(eq1).toBeCloseTo(eq2, 9)
    // The third segments ("+c", "+ccc") end at one x: their last glyphs' right edges match.
    const cs = b.items.filter(i => i.kind === 'glyph' && i.glyphId === glyphOf(0x1d450)).sort((p, q) => p.y - q.y || p.x - q.x)
    const lastOf = (y: number) => cs.filter(i => i.y === y).at(-1)!
    expect(lastOf(cs[0].y).x).toBeCloseTo(lastOf(cs[cs.length - 1].y).x, 9)
  })

  it('a row without alignment points is centred', () => {
    const b = box(eqArr([r('x') + aln('=1'), r('abc')]))
    const row = part(b, '0:eqArr.r1')
    expect(row.x + row.width / 2).toBeCloseTo(b.width / 2, 9)
  })

  it('row spacing follows rSpRule as for matrices', () => {
    const pitch = (pr: string) => {
      const b = box(eqArr([r('a'), r('b')], pr))
      return part(b, '0:eqArr.r1').y - part(b, '0:eqArr.r0').y
    }
    // One font line (hhea ascender + descender + lineGap), and 1.5 of them, as Word sets it.
    expect(pitch('')).toBeCloseTo(1250, 9)
    expect(pitch(val('rSpRule', 1))).toBeCloseTo(1875, 9)
  })

  it('1,000 rows lay out within LAYOUT_LIMITS', () => {
    const out = lay(oMath(eqArr(Array.from({ length: 1000 }, () => r('x') + aln('=1')))), { parts: false })
    expect(out.lines[0].items.length).toBe(3000)
    expect(out.lines[0].items.length).toBeLessThanOrEqual(LAYOUT_LIMITS.drawItems)
    expect(Number.isFinite(out.lines[0].ascent + out.lines[0].descent)).toBe(true)
  })

  it('no construct refuses layout-unsupported any more', () => {
    const e = (x: string) => `<m:e>${x}</m:e>`
    const kinds: Record<string, string> = {
      run: r('a'),
      frac: `<m:f><m:num>${r('a')}</m:num><m:den>${r('b')}</m:den></m:f>`,
      sSup: `<m:sSup>${e(r('a'))}<m:sup>${r('2')}</m:sup></m:sSup>`,
      sSub: `<m:sSub>${e(r('a'))}<m:sub>${r('2')}</m:sub></m:sSub>`,
      sSubSup: `<m:sSubSup>${e(r('a'))}<m:sub>${r('1')}</m:sub><m:sup>${r('2')}</m:sup></m:sSubSup>`,
      sPre: `<m:sPre><m:sub>${r('1')}</m:sub><m:sup>${r('2')}</m:sup>${e(r('a'))}</m:sPre>`,
      rad: `<m:rad><m:radPr><m:degHide/></m:radPr><m:deg/>${e(r('a'))}</m:rad>`,
      d: `<m:d>${e(r('a'))}</m:d>`,
      nary: `<m:nary><m:sub/><m:sup/>${e(r('a'))}</m:nary>`,
      func: `<m:func><m:fName>${r('sin')}</m:fName>${e(r('x'))}</m:func>`,
      acc: `<m:acc>${e(r('a'))}</m:acc>`,
      bar: `<m:bar>${e(r('a'))}</m:bar>`,
      box: `<m:box>${e(r('a'))}</m:box>`,
      borderBox: `<m:borderBox>${e(r('a'))}</m:borderBox>`,
      groupChr: `<m:groupChr>${e(r('a'))}</m:groupChr>`,
      limLow: `<m:limLow>${e(r('a'))}<m:lim>${r('b')}</m:lim></m:limLow>`,
      limUpp: `<m:limUpp>${e(r('a'))}<m:lim>${r('b')}</m:lim></m:limUpp>`,
      m: `<m:m><m:mr>${e(r('a'))}</m:mr></m:m>`,
      eqArr: `<m:eqArr>${e(r('a'))}</m:eqArr>`,
      phant: `<m:phant>${e(r('a'))}</m:phant>`,
    }
    for (const [kind, body] of Object.entries(kinds)) expect([kind, reason(oMath(body))]).toEqual([kind, 'ok'])
  })
})
