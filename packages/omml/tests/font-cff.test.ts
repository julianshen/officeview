import { createHash } from 'node:crypto'
import { describe, expect, it } from 'vitest'
import { loadFont, type GlyphOutline, type MathFont } from '../src/index'
import { buildCff, cs, OP, replaceTable } from './helpers/cff'
import { fixture, fontBytes } from './helpers/font'

const q = (v: number) => Math.floor(v * 64 + 0.5)

/** The canonical outline string; the same formula as scripts/stix-oracle.py. */
function canonical(outline: GlyphOutline): string {
  return outline.map(([op, ...args]) => (args.length ? `${op} ${args.map(q).join(' ')}` : op)).join(' ')
}

const hash = (text: string) => createHash('sha256').update(text).digest('hex').slice(0, 16)

function load(bytes: Uint8Array): MathFont {
  const result = loadFont(bytes)
  if ('refused' in result) throw new Error(`refused: ${result.reason} ${result.detail}`)
  return result
}

function withCff(table: Uint8Array): MathFont {
  return load(replaceTable(fontBytes(), 'CFF ', table))
}

function glyphReason(font: MathFont, gid: number): string {
  const outline = font.outline(gid)
  return 'refused' in outline ? outline.reason : 'ok'
}

describe('CFF outlines', () => {
  const stix = load(fontBytes())

  it('every glyph matches the fontTools oracle', () => {
    const oracle: Array<[string, ...number[]]> = fixture('outlines').glyphs
    expect(oracle.length).toBe(6760)
    const start = performance.now()
    oracle.forEach(([digest, ...bounds], gid) => {
      const outline = stix.outline(gid)
      if ('refused' in outline) throw new Error(`glyph ${gid} refused: ${outline.detail}`)
      expect(hash(canonical(outline)), `glyph ${gid}`).toBe(digest)
      const box = stix.glyphBounds(gid)
      expect(box ? [box.xMin, box.yMin, box.xMax, box.yMax].map(q) : [], `glyph ${gid} bounds`).toEqual(bounds)
    })
    expect(performance.now() - start).toBeLessThan(10_000)
  })

  it('glyph 3354 starts with M and closes every contour with Z', () => {
    const outline = stix.outline(3354) as GlyphOutline
    expect(outline[0][0]).toBe('M')
    expect(outline[outline.length - 1][0]).toBe('Z')
    outline.forEach(([op], i) => { if (op === 'M' && i > 0) expect(outline[i - 1][0]).toBe('Z') })
  })

  it('caches outlines per glyph', () => {
    expect(stix.outline(3354)).toBe(stix.outline(3354))
  })

  it('an empty glyph has no bounds, and an out-of-range glyph refuses', () => {
    const space = stix.glyphForCodePoint(0x20)
    expect(stix.outline(space)).toEqual([])
    expect(stix.glyphBounds(space)).toBeUndefined()
    expect(glyphReason(stix, 6760)).toBe('font-malformed')
    expect(stix.glyphBounds(6760)).toBeUndefined()
  })

  it('a synthetic glyph draws as fontTools would', () => {
    const font = withCff(buildCff({ glyphs: [cs(10, 20, OP.rmoveto, 30, 0, OP.rlineto, 0, 0, 10, 10, 20, 0, OP.rrcurveto, OP.endchar)] }))
    expect(font.outline(0)).toEqual([['M', 10, 20], ['L', 40, 20], ['C', 40, 20, 50, 30, 70, 30], ['Z']])
  })
})

describe('CFF refusals', () => {
  it('a CID-keyed CFF (ROS in the Top DICT) refuses with cff-cid', () => {
    const ros = [139, 139, 139, 12, 30]
    const result = loadFont(replaceTable(fontBytes(), 'CFF ', buildCff({ glyphs: [cs(OP.endchar)], topExtra: ros })))
    expect('refused' in result && result.reason).toBe('cff-cid')
  })

  it('subroutine nesting deeper than 10 refuses the glyph', () => {
    const font = withCff(buildCff({ glyphs: [cs(-107, OP.callsubr, OP.endchar)], localSubrs: [cs(-107, OP.callsubr, OP.return)] }))
    expect(glyphReason(font, 0)).toBe('font-malformed')
  })

  it('10 nested subroutine calls are fine', () => {
    const subrs = Array.from({ length: 10 }, (_, i) => (i === 9 ? cs(5, 5, OP.rlineto, OP.return) : cs(-107 + i + 1, OP.callsubr, OP.return)))
    const font = withCff(buildCff({ glyphs: [cs(0, 0, OP.rmoveto, -107, OP.callsubr, OP.endchar)], localSubrs: subrs }))
    expect(font.outline(0)).toEqual([['M', 0, 0], ['L', 5, 5], ['Z']])
  })

  it('an argument stack deeper than 48 refuses the glyph', () => {
    const font = withCff(buildCff({ glyphs: [cs(...Array<number>(49).fill(1), OP.rlineto, OP.endchar), cs(0, 0, OP.rmoveto, ...Array<number>(48).fill(1), OP.rlineto, OP.endchar)] }))
    expect(glyphReason(font, 0)).toBe('font-malformed')
    expect(glyphReason(font, 1)).toBe('ok')
  })

  it('more than 65,536 operators in one glyph refuses it', () => {
    const subr0 = cs(...Array.from({ length: 100 }, () => [28, 0, 0, 28, 0, 0, ...OP.rlineto]).flat(), OP.return)
    const subr1 = cs(...Array.from({ length: 100 }, () => [28, 0xff, 0x95, ...OP.callsubr]).flat(), OP.return) // -107: subr 0
    const subr2 = cs(...Array.from({ length: 10 }, () => [28, 0xff, 0x96, ...OP.callsubr]).flat(), OP.return) // -106: subr 1
    const font = withCff(buildCff({ glyphs: [cs(0, 0, OP.rmoveto, -105, OP.callsubr, OP.endchar)], localSubrs: [subr0, subr1, subr2] }))
    expect(glyphReason(font, 0)).toBe('font-malformed')
  })

  it('a deprecated arithmetic operator refuses the glyph', () => {
    const font = withCff(buildCff({ glyphs: [cs(1, 2, OP.add, OP.endchar), cs(-1, OP.abs, OP.endchar)] }))
    expect(glyphReason(font, 0)).toBe('font-malformed')
    expect(glyphReason(font, 1)).toBe('font-malformed')
  })

  it('endchar with 4 arguments (seac) refuses the glyph', () => {
    const font = withCff(buildCff({ glyphs: [cs(0, 0, 65, 66, OP.endchar), cs(500, 0, 0, 65, 66, OP.endchar)] }))
    expect(glyphReason(font, 0)).toBe('font-malformed')
    expect(glyphReason(font, 1)).toBe('font-malformed')
  })

  it('a charstring offset past the INDEX end refuses that glyph only (Review Focus 2)', () => {
    const cff = buildCff({ glyphs: [cs(0, 0, OP.rmoveto, 5, 5, OP.rlineto, OP.endchar), cs(OP.endchar), cs(OP.endchar)] })
    // The CharStrings INDEX is the one with three items; its offsets follow count (2 bytes) and offSize (1 byte).
    const view = new DataView(cff.buffer)
    let at = -1
    for (let i = 0; i < cff.length - 3; i++) if (view.getUint16(i) === 3 && cff[i + 2] === 4 && view.getUint32(i + 3) === 1) at = i
    expect(at).toBeGreaterThan(0)
    view.setUint32(at + 3 + 2 * 4, 0x7fff_0000)
    const font = withCff(cff)
    expect(glyphReason(font, 1)).toBe('font-malformed')
    expect(glyphReason(font, 0)).toBe('ok')
    expect(font.glyphBounds(0)).toEqual({ xMin: 0, yMin: 0, xMax: 5, yMax: 5 })
  })

  it('a glyph beyond the CharStrings count refuses', () => {
    expect(glyphReason(withCff(buildCff({ glyphs: [cs(OP.endchar)] })), 5)).toBe('font-malformed')
  })
})
