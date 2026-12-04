/** Builds small CFF tables for tests and splices them into a copy of the bundled font. */
import { recordOffset } from './font'

/** Type 2 charstring bytes: numbers become int16 operands (28 hi lo); `[op]` or `[12, op]` arrays are operators. */
export function cs(...items: Array<number | number[]>): number[] {
  const out: number[] = []
  for (const item of items) {
    if (Array.isArray(item)) out.push(...item)
    else out.push(28, (item >> 8) & 0xff, item & 0xff)
  }
  return out
}

export const OP = {
  rmoveto: [21], rlineto: [5], endchar: [14], callsubr: [10], callgsubr: [29], return: [11], add: [12, 10], abs: [12, 9],
  rrcurveto: [8],
}

function index(items: number[][]): number[] {
  if (!items.length) return [0, 0]
  const out = [(items.length >> 8) & 0xff, items.length & 0xff, 4]
  let offset = 1
  const u32 = (v: number) => [(v >>> 24) & 0xff, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff]
  out.push(...u32(offset))
  for (const item of items) {
    offset += item.length
    out.push(...u32(offset))
  }
  for (const item of items) out.push(...item)
  return out
}

/** A DICT int32 operand (29 b1 b2 b3 b4), so sizes do not depend on values. */
const int32 = (v: number) => [29, (v >>> 24) & 0xff, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff]

export function buildCff(opts: { glyphs: number[][]; localSubrs?: number[][]; globalSubrs?: number[][]; topExtra?: number[] }): Uint8Array {
  const header = [1, 0, 4, 4]
  const name = index([[0x41]])
  const strings = index([])
  const gsubrs = index(opts.globalSubrs ?? [])
  const charStrings = index(opts.glyphs)
  const locals = opts.localSubrs?.length ? index(opts.localSubrs) : []
  const topExtra = opts.topExtra ?? []
  // Top DICT: CharStrings (17), Private size offset (18), then any extra operators.
  const topSize = 5 + 1 + 10 + 1 + topExtra.length
  const topIndexSize = 2 + 1 + 8 + topSize
  const charStringsAt = header.length + name.length + topIndexSize + strings.length + gsubrs.length
  const privateAt = charStringsAt + charStrings.length
  const privateDict = locals.length ? [...int32(5 + 1), 19] : []
  const top = [...int32(charStringsAt), 17, ...int32(privateDict.length), ...int32(privateAt), 18, ...topExtra]
  const out = [...header, ...name, ...index([top]), ...strings, ...gsubrs, ...charStrings, ...privateDict, ...locals]
  return new Uint8Array(out)
}

/** A copy of `font` whose `tag` table is `table`, appended at the end. */
export function replaceTable(font: Uint8Array, tag: string, table: Uint8Array): Uint8Array {
  const at = (font.length + 3) & ~3
  const out = new Uint8Array(at + table.length)
  out.set(font)
  out.set(table, at)
  const record = recordOffset(out, tag)
  const view = new DataView(out.buffer)
  view.setUint32(record + 8, at)
  view.setUint32(record + 12, table.length)
  return out
}
