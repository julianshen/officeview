/**
 * OpenType Coverage tables (formats 1 and 2): glyph id → coverage index. Glyphs and ranges must be in increasing order
 * without overlap, as the specification requires, so one table decodes at most 65,536 entries.
 */
import { FontReadError, type Reader } from './reader.js'

export function readCoverage(table: Reader, at: number): Map<number, number> {
  const format = table.u16(at)
  const out = new Map<number, number>()
  if (format === 1) {
    const count = table.u16(at + 2)
    for (let i = 0; i < count; i++) {
      const glyph = table.u16(at + 4 + i * 2)
      if (i > 0 && glyph <= table.u16(at + 2 + i * 2)) throw new FontReadError('coverage glyphs out of order')
      out.set(glyph, i)
    }
  } else if (format === 2) {
    const count = table.u16(at + 2)
    for (let r = 0; r < count; r++) {
      const start = table.u16(at + 4 + r * 6), end = table.u16(at + 6 + r * 6), index = table.u16(at + 8 + r * 6)
      if (end < start) throw new FontReadError('coverage range end before start')
      if (r > 0 && start <= table.u16(at + 6 + (r - 1) * 6)) throw new FontReadError('coverage ranges out of order')
      for (let g = start; g <= end; g++) out.set(g, index + g - start)
    }
  } else throw new FontReadError(`coverage format ${format}`)
  return out
}
