import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { loadFont, type FontRefusal, type MathFont } from '../src/index'
import { fixture, fontBytes, recordOffset, renameTable } from './helpers/font'

const metrics = fixture('metrics')

function font(bytes: Uint8Array | ArrayBuffer = fontBytes()): MathFont {
  const result = loadFont(bytes)
  if ('refused' in result) throw new Error(`refused: ${result.reason} ${result.detail}`)
  return result
}

function refusal(bytes: Uint8Array): FontRefusal['reason'] {
  const result = loadFont(bytes)
  if (!('refused' in result)) throw new Error('expected a refusal')
  return result.reason
}

describe('loadFont: the bundled font', () => {
  const stix = font()

  it('reads the head, hhea and maxp values', () => {
    expect(stix.unitsPerEm).toBe(1000)
    expect(stix.numGlyphs).toBe(6760)
    expect(stix.ascender).toBe(metrics.ascender)
    expect(stix.descender).toBe(metrics.descender)
  })

  it('maps every oracle cmap entry identically and nothing else', () => {
    for (const [cp, gid] of Object.entries(metrics.cmap)) expect(stix.glyphForCodePoint(Number(cp)), cp).toBe(gid)
    let mapped = 0
    for (let cp = 0; cp <= 0x10ffff; cp++) if (stix.glyphForCodePoint(cp) !== 0) mapped++
    expect(mapped).toBe(Object.values(metrics.cmap).filter(gid => gid !== 0).length)
  })

  it('gives every glyph its oracle advance', () => {
    metrics.advances.forEach((advance: number, gid: number) => expect(stix.advance(gid), String(gid)).toBe(advance))
  })

  it('spot values: italic x is glyph 3354 with advance 559', () => {
    expect(stix.glyphForCodePoint(0x1d465)).toBe(3354)
    expect(stix.advance(3354)).toBe(559)
  })

  it('a code point not in the cmap, or not a code point, maps to glyph 0', () => {
    expect(stix.glyphForCodePoint(0xe000_0)).toBe(0)
    expect(stix.glyphForCodePoint(-1)).toBe(0)
    expect(stix.glyphForCodePoint(0x110000)).toBe(0)
    expect(stix.glyphForCodePoint(1.5)).toBe(0)
  })

  it('an out-of-range glyph id has advance 0', () => {
    expect(stix.advance(-1)).toBe(0)
    expect(stix.advance(6760)).toBe(0)
    expect(stix.advance(Number.NaN)).toBe(0)
  })

  it('accepts an ArrayBuffer', () => {
    const bytes = fontBytes()
    expect(font(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer).numGlyphs).toBe(6760)
  })
})

describe('loadFont: refusals', () => {
  it('an ordinary font without a MATH table refuses with no-math-table (Review Focus 1)', () => {
    const liberation = new Uint8Array(readFileSync(new URL('../../../fontpack/LiberationSans-Regular.ttf', import.meta.url)))
    expect(refusal(liberation)).toBe('no-math-table')
  })

  it('a TrueType collection refuses with font-collection', () => {
    const bytes = fontBytes().slice()
    bytes.set([0x74, 0x74, 0x63, 0x66], 0)
    expect(refusal(bytes)).toBe('font-collection')
  })

  it('more than 33,554,432 bytes refuses with font-too-large', () => {
    expect(refusal(new Uint8Array(33_554_433))).toBe('font-too-large')
  })

  it('glyf outlines or CFF2 refuse with outline-format', () => {
    expect(refusal(renameTable(fontBytes(), 'CFF ', 'glyf'))).toBe('outline-format')
    expect(refusal(renameTable(fontBytes(), 'CFF ', 'CFF2'))).toBe('outline-format')
  })

  it('a missing required table refuses with missing-table', () => {
    for (const tag of ['head', 'hhea', 'hmtx', 'maxp', 'cmap']) expect(refusal(renameTable(fontBytes(), tag, 'zzzz')), tag).toBe('missing-table')
    expect(refusal(renameTable(fontBytes(), 'CFF ', 'zzzz'))).toBe('missing-table')
  })

  it('an unknown sfnt version or too few bytes refuses with font-malformed', () => {
    expect(refusal(new Uint8Array([1, 2, 3]))).toBe('font-malformed')
    expect(refusal(new Uint8Array(64))).toBe('font-malformed')
  })

  it('a table offset rewritten past the end refuses with font-malformed (Review Focus 2)', () => {
    const bytes = fontBytes().slice()
    const at = recordOffset(bytes, 'hmtx')
    new DataView(bytes.buffer).setUint32(at + 8, bytes.length - 4)
    expect(refusal(bytes)).toBe('font-malformed')
  })

  it('truncation sweep: 64 cut lengths each refuse or load, none throws, under 5 s (Review Focus 2)', () => {
    const bytes = fontBytes()
    const start = performance.now()
    for (let i = 0; i < 64; i++) {
      const cut = bytes.slice(0, Math.floor((bytes.length * i) / 64))
      const result = loadFont(cut)
      if (!('refused' in result)) {
        result.glyphForCodePoint(0x41)
        result.advance(10)
      }
    }
    expect(performance.now() - start).toBeLessThan(5000)
  })
})
