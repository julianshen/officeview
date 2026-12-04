/** Final-review fixes for the font reader: charstring operand shapes, subtable bounds, MATH header, decode work. */
import { describe, expect, it } from 'vitest'
import { loadFont, type MathFont } from '../src/index'
import { buildCff, cs, OP, replaceTable } from './helpers/cff'
import { fontBytes, tableRange } from './helpers/font'

function load(bytes: Uint8Array): MathFont {
  const result = loadFont(bytes)
  if ('refused' in result) throw new Error(`refused: ${result.reason} ${result.detail}`)
  return result
}

const reason = (bytes: Uint8Array | ArrayBuffer) => {
  const result = loadFont(bytes)
  return 'refused' in result ? result.reason : 'ok'
}

const T2 = {
  hmoveto: [22], hlineto: [6], vlineto: [7], rcurveline: [24], rlinecurve: [25], vvcurveto: [26], hhcurveto: [27], flex: [12, 35], hflex: [12, 34],
}

describe('charstrings: exact operand shapes and completion', () => {
  const glyphs: Record<string, number[]> = {
    ok: cs(0, 0, OP.rmoveto, 5, 5, OP.rlineto, 1, 2, 3, 4, 5, 6, OP.rrcurveto, OP.endchar),
    rcurveline9: cs(0, 0, OP.rmoveto, 1, 2, 3, 4, 5, 6, 7, 8, 9, T2.rcurveline, OP.endchar),
    rlinecurve9: cs(0, 0, OP.rmoveto, 1, 2, 3, 4, 5, 6, 7, 8, 9, T2.rlinecurve, OP.endchar),
    rlineto3: cs(0, 0, OP.rmoveto, 1, 2, 3, OP.rlineto, OP.endchar),
    rlineto0: cs(0, 0, OP.rmoveto, OP.rlineto, OP.endchar),
    rrcurveto7: cs(0, 0, OP.rmoveto, 1, 2, 3, 4, 5, 6, 7, OP.rrcurveto, OP.endchar),
    rrcurveto0: cs(0, 0, OP.rmoveto, OP.rrcurveto, OP.endchar),
    vvcurveto6: cs(0, 0, OP.rmoveto, 1, 2, 3, 4, 5, 6, T2.vvcurveto, OP.endchar),
    hhcurveto3: cs(0, 0, OP.rmoveto, 1, 2, 3, T2.hhcurveto, OP.endchar),
    hlineto0: cs(0, 0, OP.rmoveto, T2.hlineto, OP.endchar),
    rmoveto3: cs(0, 0, OP.rmoveto, 1, 2, 3, OP.rmoveto, OP.endchar),
    hmoveto2: cs(0, 0, OP.rmoveto, 1, 2, T2.hmoveto, OP.endchar),
    flex14: cs(0, 0, OP.rmoveto, ...Array<number>(14).fill(1), T2.flex, OP.endchar),
    hflex8: cs(0, 0, OP.rmoveto, ...Array<number>(8).fill(1), T2.hflex, OP.endchar),
    noEndchar: cs(0, 0, OP.rmoveto, 5, 5, OP.rlineto),
    subrFallsOff: cs(0, 0, OP.rmoveto, -107, OP.callsubr, OP.endchar),
    endcharInSubr: cs(0, 0, OP.rmoveto, -106, OP.callsubr),
  }
  const names = Object.keys(glyphs)
  const font = load(replaceTable(fontBytes(), 'CFF ', buildCff({
    glyphs: names.map(name => glyphs[name]),
    localSubrs: [cs(5, 5, OP.rlineto), cs(5, 5, OP.rlineto, OP.endchar)],
  })))
  const result = (name: string) => {
    const outline = font.outline(names.indexOf(name))
    if ('refused' in outline) return outline.reason
    return outline.every(([, ...args]) => args.every(Number.isFinite)) ? 'ok' : 'non-finite'
  }

  it('well-formed glyphs still draw, including endchar inside a subroutine', () => {
    expect(result('ok')).toBe('ok')
    expect(result('endcharInSubr')).toBe('ok')
  })

  it.each(['rcurveline9', 'rlinecurve9', 'rlineto3', 'rlineto0', 'rrcurveto7', 'rrcurveto0', 'vvcurveto6', 'hhcurveto3', 'hlineto0', 'rmoveto3', 'hmoveto2', 'flex14', 'hflex8'])(
    '%s refuses with font-malformed',
    name => expect(result(name)).toBe('font-malformed'),
  )

  it('a glyph without endchar, or a subroutine without return or endchar, refuses', () => {
    expect(result('noEndchar')).toBe('font-malformed')
    expect(result('subrFallsOff')).toBe('font-malformed')
  })

  it('a refused glyph has no bounds either', () => {
    expect(font.glyphBounds(names.indexOf('rcurveline9'))).toBeUndefined()
  })
})

describe('cmap subtables are bounded by their declared length and ordered', () => {
  const view = (bytes: Uint8Array) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const [cmap] = tableRange(fontBytes(), 'cmap')
  const FORMAT12 = cmap + 5226, FORMAT4 = cmap + 44

  it('a format 12 subtable whose length is shorter than its groups refuses', () => {
    const bytes = fontBytes()
    view(bytes).setUint32(FORMAT12 + 4, 16)
    expect(reason(bytes)).toBe('font-malformed')
  })

  it('format 4 is used when format 12 is absent, and overlapping segments refuse', () => {
    const bytes = fontBytes()
    view(bytes).setUint16(FORMAT12, 13)
    expect(load(bytes.slice()).glyphForCodePoint(0x41)).toBeGreaterThan(0)
    const segments = view(bytes).getUint16(FORMAT4 + 6) >> 1
    const end0 = view(bytes).getUint16(FORMAT4 + 14)
    view(bytes).setUint16(FORMAT4 + 16 + segments * 2 + 2, end0)
    expect(reason(bytes)).toBe('font-malformed')
  })

  it('a format 4 subtable whose length is shorter than its arrays refuses', () => {
    const bytes = fontBytes()
    view(bytes).setUint16(FORMAT12, 13)
    view(bytes).setUint16(FORMAT4 + 2, 16)
    expect(reason(bytes)).toBe('font-malformed')
  })
})

describe('MATH header and coverage', () => {
  const view = (bytes: Uint8Array) => new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const [math] = tableRange(fontBytes(), 'MATH')

  it('a MATH major version other than 1 refuses', () => {
    const bytes = fontBytes()
    view(bytes).setUint16(math, 2)
    expect(reason(bytes)).toBe('font-malformed')
  })

  it('a null MathConstants, MathGlyphInfo or MathVariants offset refuses', () => {
    for (const field of [4, 6, 8]) {
      const bytes = fontBytes()
      view(bytes).setUint16(math + field, 0)
      expect(reason(bytes)).toBe('font-malformed')
    }
  })

  it('coverage ranges out of order refuse', () => {
    const bytes = fontBytes()
    const info = math + view(bytes).getUint16(math + 6)
    const extended = info + view(bytes).getUint16(info + 4)
    const end0 = view(bytes).getUint16(extended + 6)
    view(bytes).setUint16(extended + 4 + 6, end0)
    expect(reason(bytes)).toBe('font-malformed')
  })
})

describe('MATH decode work is bounded by distinct offsets', () => {
  it('4,000 kern records sharing one 8,000-entry kern table load quickly', () => {
    const glyphCount = 4_000, kernCount = 8_000
    const u16 = (v: number) => [(v >> 8) & 0xff, v & 0xff]
    const constants = Array<number>(214).fill(0)
    const variants = [...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u16(0)]
    const coverage = [...u16(2), ...u16(1), ...u16(0), ...u16(glyphCount - 1), ...u16(0)]
    const kernTableAt = 4 + glyphCount * 8 + coverage.length
    const kernInfo = [...u16(4 + glyphCount * 8), ...u16(glyphCount)]
    for (let g = 0; g < glyphCount; g++) for (let c = 0; c < 4; c++) kernInfo.push(...u16(kernTableAt))
    kernInfo.push(...coverage)
    kernInfo.push(...u16(kernCount))
    for (let i = 0; i < 2 * kernCount + 1; i++) kernInfo.push(...u16(i % 100), ...u16(0))
    const info = [...u16(0), ...u16(0), ...u16(0), ...u16(8)]
    // Offset16 fields: MathVariants goes before MathGlyphInfo so every offset from the MATH header stays below 65,536.
    const variantsAt = 10 + constants.length, infoAt = variantsAt + variants.length
    const table = new Uint8Array([...u16(1), ...u16(0), ...u16(10), ...u16(infoAt), ...u16(variantsAt), ...constants, ...variants, ...info, ...kernInfo])
    const start = performance.now()
    const font = load(replaceTable(fontBytes(), 'MATH', table))
    expect(performance.now() - start).toBeLessThan(1_000)
    expect(font.mathKern(glyphCount - 1, 'topRight', 0)).toBeDefined()
  })
})

describe('loadFont input', () => {
  it('a detached ArrayBuffer refuses instead of throwing', () => {
    const buffer = new ArrayBuffer(16)
    structuredClone(buffer, { transfer: [buffer] })
    expect(() => loadFont(buffer)).not.toThrow()
    expect(reason(buffer)).toBe('font-malformed')
  })
})
