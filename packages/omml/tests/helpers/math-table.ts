/**
 * A hand-built MATH table with zero constants, no glyph info and one vertical glyph construction, for assembly edge
 * cases STIX does not have. Layout follows the OpenType MATH spec; offsets are from each subtable's start.
 */
import { replaceTable } from './cff'
import { fontBytes } from './font'

export type Part = { glyphId: number; startConnector: number; endConnector: number; fullAdvance: number; extender: boolean }

const u16 = (v: number) => [(v >> 8) & 0xff, v & 0xff]

export function fontWithVerticalAssembly(glyph: number, parts: Part[], minConnectorOverlap: number): Uint8Array {
  const constants = Array<number>(214).fill(0)
  const info = [...u16(0), ...u16(0), ...u16(0), ...u16(0)]
  const coverage = [...u16(1), ...u16(1), ...u16(glyph)]
  const assembly = [...u16(0), ...u16(0), ...u16(parts.length)]
  for (const p of parts) assembly.push(...u16(p.glyphId), ...u16(p.startConnector), ...u16(p.endConnector), ...u16(p.fullAdvance), ...u16(p.extender ? 1 : 0))
  const construction = [...u16(8), ...u16(1), ...u16(glyph), ...u16(1)]
  const header = [...u16(minConnectorOverlap), ...u16(12), ...u16(0), ...u16(1), ...u16(0), ...u16(12 + coverage.length)]
  const variants = [...header, ...coverage, ...construction, ...assembly]
  const infoAt = 10 + constants.length, variantsAt = infoAt + info.length
  const table = new Uint8Array([...u16(1), ...u16(0), ...u16(10), ...u16(infoAt), ...u16(variantsAt), ...constants, ...info, ...variants])
  return replaceTable(fontBytes(), 'MATH', table)
}
