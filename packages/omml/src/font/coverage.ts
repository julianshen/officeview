/** OpenType Coverage tables (formats 1 and 2): glyph id → coverage index. */
import { FontReadError, type Reader } from './reader'

export function readCoverage(table: Reader, at: number): Map<number, number> {
  const format = table.u16(at)
  const out = new Map<number, number>()
  if (format === 1) {
    const count = table.u16(at + 2)
    for (let i = 0; i < count; i++) out.set(table.u16(at + 4 + i * 2), i)
  } else if (format === 2) {
    const count = table.u16(at + 2)
    for (let r = 0; r < count; r++) {
      const start = table.u16(at + 4 + r * 6), end = table.u16(at + 6 + r * 6), index = table.u16(at + 8 + r * 6)
      if (end < start) throw new FontReadError('coverage range end before start')
      for (let g = start; g <= end; g++) out.set(g, index + g - start)
    }
  } else throw new FontReadError(`coverage format ${format}`)
  return out
}
