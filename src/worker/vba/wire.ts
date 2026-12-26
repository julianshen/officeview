// Single-use binary transport. No structured document, callbacks or ports.
// The host transfers the complete arena. Request and reply have disjoint
// fixed windows so an invalid length cannot overwrite VM storage.
export const ARENA = 16 * 1024 * 1024
export const REQUEST = 12 * 1024 * 1024
export const REPLY = ARENA - 256 * 1024
// v3 requires text-format evidence for Find, including newly written cells.
export const VERSION = 3
export const DATE_CELL = 4
export const FORMATTED_TEXT = 8
export const DEFAULT_FORMATTED_TEXT = 1 << 16 // active-sheet word, outside the sheet index

// Shared spelling rules for static Excel names. Never reinterpret a cell
// address (even an out-of-grid one) or an R1C1 selector as a writable name.
export function isRangeName(name: string) {
  return /^[A-Za-z_][A-Za-z0-9_]{0,63}$/.test(name) &&
    !/^(?:true|false|r|c|[a-z]{1,3}[0-9]+|r[0-9]*c[0-9]*)$/i.test(name)
}

// Optional table section before the named ranges. An older worker refuses
// this marker as an oversized name count, before interpreting a Sub.
export const TABLES = 0x54424c31
export const isTableName = isRangeName
export function isTableColumn(name: string) {
  return /^[ -~]{1,64}$/.test(name) && !/[\[\]#@']/.test(name) && name === name.trim()
}

// Additional request kind. Older workers reject unknown kinds.
export const CHAIN = 2
export const chainLimits = { cells: 128, ops: 2048, calls: 32, args: 64, rangeCells: 1024 } as const
export enum ChainOp { Number, Ref, Call, Add, Subtract, Multiply, Divide, Negate, Range, Match, VLookup, LookupText }

// Exact identifier lookup only. Do not trim, parse numbers, or give wildcard
// and escape characters any meaning. ASCII also bounds encoded bytes.
export function isLookupText(value: string) {
  return /^[ -~]{1,255}$/.test(value) && !/[*?~]/.test(value)
}

// Days representable on both the sheet and the Gregorian calendar.
export function validDateSerial(serial: number, date1904: boolean): boolean {
  return Number.isInteger(serial) && (date1904
    ? serial >= 0 && serial <= 2957003
    : serial >= 1 && serial !== 60 && serial <= 2958465)
}
export type Value = number | string | boolean | null

export class Wire {
  private readonly view: DataView
  private readonly utf8 = new TextEncoder()
  private readonly decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true })
  private offset = 4
  private limit: number
  constructor(readonly bytes: Uint8Array, reading = false) {
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.length)
    this.limit = reading ? this.view.getUint32(0, true) : bytes.length
    if (this.limit > bytes.length || this.limit < 4) throw new Error('wire size')
  }
  private take(n: number) {
    if (n < 0 || this.offset + n > this.limit) throw new Error('wire bounds')
    const at = this.offset
    this.offset += n
    return at
  }
  get remaining() { return this.limit - this.offset }
  done() { if (this.offset !== this.limit) throw new Error('trailing payload') }
  finish() { this.view.setUint32(0, this.offset, true) }
  uint() { return this.view.getUint32(this.take(4), true) }
  write(n: number) {
    if (n !== (n >>> 0)) throw new Error('wire integer')
    this.view.setUint32(this.take(4), n, true)
  }
  data(max: number) {
    const length = this.uint()
    if (length > max) throw new Error('wire field')
    return this.bytes.subarray(this.take(length), this.offset)
  }
  text(max = 32768) { return this.decoder.decode(this.data(max)) }
  string(text: string, max = 32768) {
    if (text.length > max) throw new Error('wire string')
    const prefix = this.take(4)
    const out = this.bytes.subarray(this.offset, Math.min(this.offset + max, this.limit))
    const { read, written } = this.utf8.encodeInto(text, out)
    if (read !== text.length) throw new Error('wire string')
    this.view.setUint32(prefix, written, true)
    this.take(written)
  }
  value(): Value {
    switch (this.uint()) {
      case 0: return null
      case 1: return false
      case 2: return true
      case 3: {
        const number = this.view.getFloat64(this.take(8), true)
        if (!Number.isFinite(number)) throw new Error('wire number')
        return number
      }
      case 4: return this.text()
      default: throw new Error('wire scalar')
    }
  }
  scalar(value: Value) {
    if (value === null) this.write(0)
    else if (typeof value === 'boolean') this.write(value ? 2 : 1)
    else if (typeof value === 'string') { this.write(4); this.string(value) }
    else {
      if (!Number.isFinite(value)) throw new Error('wire number')
      this.write(3)
      this.view.setFloat64(this.take(8), value, true)
    }
  }
}
