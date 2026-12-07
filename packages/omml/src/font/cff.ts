/**
 * CFF (version 1) table: header, Name, Top DICT, String and Global Subr INDEXes, CharStrings, Private DICT and local
 * Subrs. CID-keyed fonts refuse. INDEX elements are bounds-checked when read, so one bad charstring offset refuses
 * only its glyph.
 */
import { FontReadError, type Reader } from './reader.js'

export class CffRefusal extends Error {
  constructor(readonly reason: 'cff-cid' | 'outline-format', detail: string) {
    super(detail)
  }
}

export class Index {
  constructor(private readonly table: Reader, private readonly at: number, readonly count: number, private readonly offSize: number, private readonly dataStart: number) {}

  private offset(i: number): number {
    let value = 0
    for (let b = 0; b < this.offSize; b++) value = value * 256 + this.table.u8(this.at + 3 + i * this.offSize + b)
    return value
  }

  element(i: number): Reader {
    if (!Number.isInteger(i) || i < 0 || i >= this.count) throw new FontReadError(`INDEX element ${i} of ${this.count}`)
    const from = this.offset(i), to = this.offset(i + 1)
    if (from < 1 || to < from) throw new FontReadError(`INDEX element ${i} offsets ${from}..${to}`)
    return this.table.sub(this.dataStart + from - 1, to - from)
  }

  /** Where the data of an INDEX ends (where the next structure begins). */
  end(): number {
    return this.count ? this.dataStart + this.offset(this.count) - 1 : this.at + 2
  }
}

export function readIndex(table: Reader, at: number): Index {
  const count = table.u16(at)
  if (!count) return new Index(table, at, 0, 1, at + 2)
  const offSize = table.u8(at + 2)
  if (offSize < 1 || offSize > 4) throw new FontReadError(`INDEX offSize ${offSize}`)
  const dataStart = at + 3 + (count + 1) * offSize
  table.u8(dataStart - 1) // the offset array lies within the table
  return new Index(table, at, count, offSize, dataStart)
}

/** DICT operators as numbers; two-byte operators are 1200 + the second byte. */
export type Dict = Map<number, number[]>

const REAL_NIBBLES = '0123456789.EE?-'

export function readDict(dict: Reader): Dict {
  const out: Dict = new Map()
  let operands: number[] = []
  let i = 0
  while (i < dict.length) {
    const b0 = dict.u8(i)
    if (b0 <= 21) {
      let op = b0
      i++
      if (b0 === 12) { op = 1200 + dict.u8(i); i++ }
      out.set(op, operands)
      operands = []
    } else if (b0 === 28) { operands.push(dict.i16(i + 1)); i += 3 }
    else if (b0 === 29) { operands.push(dict.i32(i + 1)); i += 5 }
    else if (b0 === 30) {
      let text = ''
      i++
      for (let done = false; !done; i++) {
        const byte = dict.u8(i)
        for (const nibble of [byte >> 4, byte & 15]) {
          if (nibble === 15) { done = true; break }
          if (nibble === 13) throw new FontReadError('reserved real nibble')
          text += nibble === 12 ? 'E-' : REAL_NIBBLES[nibble]
        }
      }
      operands.push(Number(text))
    } else if (b0 >= 32 && b0 <= 246) { operands.push(b0 - 139); i++ }
    else if (b0 >= 247 && b0 <= 250) { operands.push((b0 - 247) * 256 + dict.u8(i + 1) + 108); i += 2 }
    else if (b0 >= 251 && b0 <= 254) { operands.push(-(b0 - 251) * 256 - dict.u8(i + 1) - 108); i += 2 }
    else throw new FontReadError(`DICT byte ${b0}`)
    if (operands.length > 48) throw new FontReadError('DICT operand stack overflow')
  }
  return out
}

export type CffFont = { charStrings: Index; globalSubrs: Index; localSubrs: Index | undefined }

const OP_CHARSTRINGS = 17, OP_PRIVATE = 18, OP_SUBRS = 19
const OP_CHARSTRING_TYPE = 1206, OP_ROS = 1230, OP_FDARRAY = 1236, OP_FDSELECT = 1237

export function readCff(table: Reader): CffFont {
  if (table.u8(0) !== 1) throw new FontReadError(`CFF major version ${table.u8(0)}`)
  const names = readIndex(table, table.u8(2))
  const tops = readIndex(table, names.end())
  const strings = readIndex(table, tops.end())
  const globalSubrs = readIndex(table, strings.end())
  if (tops.count < 1) throw new FontReadError('CFF has no Top DICT')
  const top = readDict(tops.element(0))
  if (top.has(OP_ROS) || top.has(OP_FDARRAY) || top.has(OP_FDSELECT)) throw new CffRefusal('cff-cid', 'CID-keyed CFF')
  const type = top.get(OP_CHARSTRING_TYPE)?.[0] ?? 2
  if (type !== 2) throw new CffRefusal('outline-format', `CharstringType ${type}`)
  const charStringsAt = top.get(OP_CHARSTRINGS)?.[0]
  if (charStringsAt === undefined) throw new FontReadError('CFF has no CharStrings')
  const charStrings = readIndex(table, charStringsAt)
  let localSubrs: Index | undefined
  const priv = top.get(OP_PRIVATE)
  if (priv && priv.length >= 2 && priv[0] > 0) {
    const [size, offset] = priv
    const privateDict = readDict(table.sub(offset, size))
    const subrs = privateDict.get(OP_SUBRS)?.[0]
    if (subrs !== undefined) localSubrs = readIndex(table, offset + subrs)
  }
  return { charStrings, globalSubrs, localSubrs }
}
