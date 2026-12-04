import { describe, expect, it } from 'vitest'
import { loadFont, type MathFont } from '../src/index'
import { replaceTable } from './helpers/cff'
import { fixture, fontBytes, tableRange } from './helpers/font'

const oracle = fixture('math')
const metrics = fixture('metrics')
const CORNERS = ['topRight', 'topLeft', 'bottomRight', 'bottomLeft'] as const

function load(bytes: Uint8Array): MathFont {
  const result = loadFont(bytes)
  if ('refused' in result) throw new Error(`refused: ${result.reason} ${result.detail}`)
  return result
}

/** The OpenType rule: kern i applies for heights in [height i-1, height i). */
function expectedKern(entry: { heights: number[]; kerns: number[] }, height: number): number {
  let i = 0
  while (i < entry.heights.length && height >= entry.heights[i]) i++
  return entry.kerns[i]
}

describe('MATH table against the fontTools oracle', () => {
  const stix = load(fontBytes())
  const gid = (cp: number) => stix.glyphForCodePoint(cp)

  it('constants: every MathConstants field, in table order', () => {
    expect(Object.keys(stix.constants)).toEqual(Object.keys(oracle.constants))
    expect(stix.constants).toEqual(oracle.constants)
  })

  it('constants: spot values', () => {
    expect(stix.constants).toMatchObject({ ScriptPercentScaleDown: 70, ScriptScriptPercentScaleDown: 55, AxisHeight: 258, FractionRuleThickness: 68, DisplayOperatorMinHeight: 1800, AccentBaseHeight: 480 })
  })

  it('italic corrections', () => {
    let nonzero = 0
    for (let g = 0; g < stix.numGlyphs; g++) {
      const value = oracle.italicCorrections[g] ?? 0
      expect(stix.italicCorrection(g), String(g)).toBe(value)
      if (g in oracle.italicCorrections) nonzero++
    }
    expect(nonzero).toBe(889)
    expect(stix.italicCorrection(gid(0x1d453))).toBe(20)
    expect(stix.italicCorrection(-1)).toBe(0)
  })

  it('top accent attachments', () => {
    for (let g = 0; g < stix.numGlyphs; g++) expect(stix.topAccentAttachment(g), String(g)).toBe(oracle.topAccentAttachments[g])
    expect(Object.keys(oracle.topAccentAttachments).length).toBe(2652)
    expect(stix.topAccentAttachment(gid(0x1d465))).toBe(345)
  })

  it('extended shapes', () => {
    const extended = new Set<number>(oracle.extendedShapes)
    for (let g = 0; g < stix.numGlyphs; g++) expect(stix.isExtendedShape(g), String(g)).toBe(extended.has(g))
    expect(extended.size).toBe(494)
  })

  it('math kerns below, between and above each correction height', () => {
    expect(Object.keys(oracle.kerns).length).toBe(233)
    for (const [g, record] of Object.entries<Record<string, { heights: number[]; kerns: number[] } | null>>(oracle.kerns)) {
      for (const corner of CORNERS) {
        const entry = record[corner]
        if (!entry) { expect(stix.mathKern(Number(g), corner, 0)).toBe(0); continue }
        const probes = [-10_000, 10_000, ...entry.heights.flatMap(h => [h - 1, h, h + 1])]
        for (const h of probes) expect(stix.mathKern(Number(g), corner, h), `${g} ${corner} ${h}`).toBe(expectedKern(entry, h))
      }
    }
  })

  it('vertical and horizontal constructions and the connector overlap', () => {
    expect(stix.minConnectorOverlap).toBe(100)
    expect(stix.minConnectorOverlap).toBe(oracle.minConnectorOverlap)
    for (let g = 0; g < stix.numGlyphs; g++) {
      expect(stix.verticalConstruction(g), `v ${g}`).toEqual(oracle.vertical[g])
      expect(stix.horizontalConstruction(g), `h ${g}`).toEqual(oracle.horizontal[g])
    }
    expect(Object.keys(oracle.vertical).length).toBe(118)
    expect(Object.keys(oracle.horizontal).length).toBe(47)
  })

  it('∑ has two vertical variants, 1031 and 1326, and no assembly', () => {
    const sum = stix.verticalConstruction(gid(0x2211))!
    expect(sum.variants.map(v => v.advance)).toEqual([1031, 1326])
    expect(sum.assembly).toBeUndefined()
  })

  it('( has variants from 933, 1187, 1427 and a three-part assembly with an extender middle', () => {
    const paren = stix.verticalConstruction(gid(0x28))!
    expect(paren.variants.slice(0, 3).map(v => v.advance)).toEqual([933, 1187, 1427])
    const parts = paren.assembly!.parts
    expect(parts.length).toBe(3)
    expect(parts[1]).toMatchObject({ extender: true, startConnector: 1000, endConnector: 1000, fullAdvance: 1252 })
    expect(parts[0].extender || parts[2].extender).toBe(false)
  })

  it('ssty script variants', () => {
    for (let g = 0; g < stix.numGlyphs; g++) {
      const pair: [number, number] | undefined = oracle.ssty[g]
      expect(stix.scriptVariant(g, 1), `1 ${g}`).toBe(pair ? pair[0] : g)
      expect(stix.scriptVariant(g, 2), `2 ${g}`).toBe(pair ? pair[1] : g)
    }
    const x = gid(0x1d465)
    expect(stix.scriptVariant(x, 1)).toBe(4450) // u1D465.ssty
    expect(stix.scriptVariant(x, 2)).toBe(4699) // u1D465.ssty2
    expect(metrics.cmap[0x1d465]).toBe(x)
  })

  it('a truncated MATH table refuses at load with font-malformed', () => {
    const bytes = fontBytes()
    const [offset, length] = tableRange(bytes, 'MATH')
    const result = loadFont(replaceTable(bytes, 'MATH', bytes.slice(offset, offset + Math.floor(length / 2))))
    expect('refused' in result && result.reason).toBe('font-malformed')
  })
})
