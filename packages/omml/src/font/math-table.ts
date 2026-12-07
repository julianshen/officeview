/**
 * The OpenType MATH table (version 1.x), read in full at load: constants, italic corrections, top accent attachments,
 * extended shapes, math kerns and glyph constructions. Device tables are ignored (MathValueRecord values only). The
 * header's three offsets are required; the subtable offsets the specification lets be null may be 0. Kern tables and
 * glyph constructions shared by several glyphs are decoded once, so load work follows the distinct data, not the
 * number of references to it.
 */
import { readCoverage } from './coverage.js'
import { FontReadError, type Reader } from './reader.js'

export type GlyphConstruction = {
  variants: { glyphId: number; advance: number }[]
  assembly?: { italicCorrection: number; parts: { glyphId: number; startConnector: number; endConnector: number; fullAdvance: number; extender: boolean }[] }
}

export type MathKernCorner = 'topRight' | 'topLeft' | 'bottomRight' | 'bottomLeft'
export type MathKern = { heights: number[]; kerns: number[] }

export type MathTable = {
  constants: Readonly<Record<string, number>>
  italicCorrections: Map<number, number>
  topAccentAttachments: Map<number, number>
  extendedShapes: Set<number>
  kerns: Map<number, Partial<Record<MathKernCorner, MathKern>>>
  minConnectorOverlap: number
  vertical: Map<number, GlyphConstruction>
  horizontal: Map<number, GlyphConstruction>
}

/** MathConstants in table order: two int16 percentages, two uint16 heights, 51 MathValueRecords, one int16. */
const CONSTANTS = ('ScriptPercentScaleDown ScriptScriptPercentScaleDown DelimitedSubFormulaMinHeight DisplayOperatorMinHeight MathLeading AxisHeight ' +
  'AccentBaseHeight FlattenedAccentBaseHeight SubscriptShiftDown SubscriptTopMax SubscriptBaselineDropMin SuperscriptShiftUp ' +
  'SuperscriptShiftUpCramped SuperscriptBottomMin SuperscriptBaselineDropMax SubSuperscriptGapMin SuperscriptBottomMaxWithSubscript ' +
  'SpaceAfterScript UpperLimitGapMin UpperLimitBaselineRiseMin LowerLimitGapMin LowerLimitBaselineDropMin StackTopShiftUp ' +
  'StackTopDisplayStyleShiftUp StackBottomShiftDown StackBottomDisplayStyleShiftDown StackGapMin StackDisplayStyleGapMin ' +
  'StretchStackTopShiftUp StretchStackBottomShiftDown StretchStackGapAboveMin StretchStackGapBelowMin FractionNumeratorShiftUp ' +
  'FractionNumeratorDisplayStyleShiftUp FractionDenominatorShiftDown FractionDenominatorDisplayStyleShiftDown FractionNumeratorGapMin ' +
  'FractionNumDisplayStyleGapMin FractionRuleThickness FractionDenominatorGapMin FractionDenomDisplayStyleGapMin SkewedFractionHorizontalGap ' +
  'SkewedFractionVerticalGap OverbarVerticalGap OverbarRuleThickness OverbarExtraAscender UnderbarVerticalGap UnderbarRuleThickness ' +
  'UnderbarExtraDescender RadicalVerticalGap RadicalDisplayStyleVerticalGap RadicalRuleThickness RadicalExtraAscender ' +
  'RadicalKernBeforeDegree RadicalKernAfterDegree RadicalDegreeBottomRaisePercent').split(' ')

function constants(t: Reader, at: number): Record<string, number> {
  const out: Record<string, number> = {}
  out[CONSTANTS[0]] = t.i16(at)
  out[CONSTANTS[1]] = t.i16(at + 2)
  out[CONSTANTS[2]] = t.u16(at + 4)
  out[CONSTANTS[3]] = t.u16(at + 6)
  for (let i = 4; i < 55; i++) out[CONSTANTS[i]] = t.i16(at + 8 + (i - 4) * 4)
  out[CONSTANTS[55]] = t.i16(at + 8 + 51 * 4)
  return out
}

/** A coverage-indexed array of MathValueRecords: coverage offset, count, records. */
function valuesByGlyph(t: Reader, at: number): Map<number, number> {
  const out = new Map<number, number>()
  if (!at) return out
  const coverage = readCoverage(t, at + t.u16(at))
  const count = t.u16(at + 2)
  for (const [glyph, index] of coverage) if (index < count) out.set(glyph, t.i16(at + 4 + index * 4))
  return out
}

function kern(t: Reader, at: number): MathKern {
  const count = t.u16(at)
  const heights: number[] = [], kerns: number[] = []
  for (let i = 0; i < count; i++) heights.push(t.i16(at + 2 + i * 4))
  for (let i = 0; i <= count; i++) kerns.push(t.i16(at + 2 + (count + i) * 4))
  return { heights, kerns }
}

function construction(t: Reader, at: number): GlyphConstruction {
  const assemblyAt = t.u16(at)
  const count = t.u16(at + 2)
  const variants = Array.from({ length: count }, (_, i) => ({ glyphId: t.u16(at + 4 + i * 4), advance: t.u16(at + 6 + i * 4) }))
  if (!assemblyAt) return { variants }
  const a = at + assemblyAt
  const parts = Array.from({ length: t.u16(a + 4) }, (_, i) => {
    const p = a + 6 + i * 10
    return { glyphId: t.u16(p), startConnector: t.u16(p + 2), endConnector: t.u16(p + 4), fullAdvance: t.u16(p + 6), extender: (t.u16(p + 8) & 1) === 1 }
  })
  return { variants, assembly: { italicCorrection: t.i16(a), parts } }
}

/** Decodes each offset once: later references to the same offset share the first result. */
function memo<T>(decode: (t: Reader, at: number) => T): (t: Reader, at: number) => T {
  const seen = new Map<number, T>()
  return (t, at) => {
    let value = seen.get(at)
    if (value === undefined) seen.set(at, (value = decode(t, at)))
    return value
  }
}

function constructions(t: Reader, variantsAt: number, coverageAt: number, count: number, offsetsAt: number): Map<number, GlyphConstruction> {
  const out = new Map<number, GlyphConstruction>()
  if (!coverageAt) return out
  const decode = memo(construction)
  for (const [glyph, index] of readCoverage(t, variantsAt + coverageAt)) {
    if (index < count) out.set(glyph, decode(t, variantsAt + t.u16(offsetsAt + index * 2)))
  }
  return out
}

export function readMathTable(t: Reader): MathTable {
  const major = t.u16(0)
  if (major !== 1) throw new FontReadError(`MATH version ${major}.${t.u16(2)}`)
  const constantsAt = t.u16(4), infoAt = t.u16(6), variantsAt = t.u16(8)
  if (!constantsAt || !infoAt || !variantsAt) throw new FontReadError('MATH header has a null MathConstants, MathGlyphInfo or MathVariants offset')
  const info = (field: number) => (t.u16(infoAt + field) ? infoAt + t.u16(infoAt + field) : 0)
  const italicAt = info(0), accentAt = info(2), extendedAt = info(4), kernAt = info(6)

  const kerns = new Map<number, Partial<Record<MathKernCorner, MathKern>>>()
  if (kernAt) {
    const count = t.u16(kernAt + 2)
    const decode = memo(kern)
    for (const [glyph, index] of readCoverage(t, kernAt + t.u16(kernAt))) {
      if (index >= count) continue
      const record: Partial<Record<MathKernCorner, MathKern>> = {}
      ;(['topRight', 'topLeft', 'bottomRight', 'bottomLeft'] as const).forEach((corner, c) => {
        const offset = t.u16(kernAt + 4 + index * 8 + c * 2)
        if (offset) record[corner] = decode(t, kernAt + offset)
      })
      kerns.set(glyph, record)
    }
  }

  const vCount = t.u16(variantsAt + 6)
  const hCount = t.u16(variantsAt + 8)
  return {
    constants: Object.freeze(constants(t, constantsAt)),
    italicCorrections: valuesByGlyph(t, italicAt),
    topAccentAttachments: valuesByGlyph(t, accentAt),
    extendedShapes: new Set(extendedAt ? readCoverage(t, extendedAt).keys() : []),
    kerns,
    minConnectorOverlap: t.u16(variantsAt),
    vertical: constructions(t, variantsAt, t.u16(variantsAt + 2), vCount, variantsAt + 10),
    horizontal: constructions(t, variantsAt, t.u16(variantsAt + 4), hCount, variantsAt + 10 + vCount * 2),
  }
}
