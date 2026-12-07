/**
 * Unicode cmap: a format 12 subtable from (3,10), (0,6) or (0,4) when present, else format 4 from (3,1), (0,4) or
 * (0,3). Everything is read at load, so lookups never touch the font bytes and cannot fail. Each subtable is read only
 * within its declared length, and groups or segments must be in order without overlap, so load work is bounded.
 */
import { FontReadError, type Reader } from './reader.js'

export type CodePointMap = (cp: number) => number

const FULL = [[3, 10], [0, 6], [0, 4]]
const BMP = [[3, 1], [0, 4], [0, 3]]

function format12(table: Reader, numGlyphs: number): CodePointMap {
  const count = table.u32(12)
  if (16 + count * 12 > table.length) throw new FontReadError('cmap format 12 groups past the table')
  const starts = new Uint32Array(count), ends = new Uint32Array(count), glyphs = new Uint32Array(count)
  for (let i = 0; i < count; i++) {
    starts[i] = table.u32(16 + i * 12)
    ends[i] = table.u32(20 + i * 12)
    glyphs[i] = table.u32(24 + i * 12)
    if (ends[i] < starts[i] || (i > 0 && starts[i] <= ends[i - 1])) throw new FontReadError('cmap format 12 groups out of order')
  }
  return cp => {
    let lo = 0, hi = count - 1
    while (lo <= hi) {
      const mid = (lo + hi) >> 1
      if (cp < starts[mid]) hi = mid - 1
      else if (cp > ends[mid]) lo = mid + 1
      else {
        const gid = glyphs[mid] + (cp - starts[mid])
        return gid < numGlyphs ? gid : 0
      }
    }
    return 0
  }
}

function format4(table: Reader, numGlyphs: number): CodePointMap {
  const segments = table.u16(6) >> 1
  const ends = 14, starts = 16 + segments * 2, deltas = starts + segments * 2, rangeOffsets = deltas + segments * 2
  const map = new Map<number, number>()
  for (let s = 0; s < segments; s++) {
    const start = table.u16(starts + s * 2), end = table.u16(ends + s * 2)
    const delta = table.u16(deltas + s * 2), rangeOffset = table.u16(rangeOffsets + s * 2)
    if (end < start) throw new FontReadError('cmap format 4 segment end before start')
    if (s > 0 && start <= table.u16(ends + (s - 1) * 2)) throw new FontReadError('cmap format 4 segments out of order')
    for (let cp = start; cp <= end && cp !== 0xffff; cp++) {
      let gid: number
      if (rangeOffset === 0) gid = (cp + delta) & 0xffff
      else {
        gid = table.u16(rangeOffsets + s * 2 + rangeOffset + (cp - start) * 2)
        if (gid !== 0) gid = (gid + delta) & 0xffff
      }
      if (gid !== 0 && gid < numGlyphs) map.set(cp, gid)
    }
  }
  return cp => map.get(cp) ?? 0
}

export function readCmap(cmap: Reader, numGlyphs: number): CodePointMap {
  const count = cmap.u16(2)
  const subtables: Array<{ platform: number; encoding: number; table: Reader; format: number }> = []
  for (let i = 0; i < count; i++) {
    const offset = cmap.u32(4 + i * 8 + 4)
    const table = cmap.sub(offset)
    subtables.push({ platform: cmap.u16(4 + i * 8), encoding: cmap.u16(4 + i * 8 + 2), table, format: table.u16(0) })
  }
  const find = (pairs: number[][], format: number) =>
    pairs.map(([p, e]) => subtables.find(s => s.platform === p && s.encoding === e && s.format === format)).find(Boolean)
  const full = find(FULL, 12)
  if (full) return format12(full.table.sub(0, full.table.u32(4)), numGlyphs)
  const bmp = find(BMP, 4)
  if (bmp) return format4(bmp.table.sub(0, bmp.table.u16(2)), numGlyphs)
  throw new FontReadError('no Unicode cmap subtable (format 12 or 4)')
}
