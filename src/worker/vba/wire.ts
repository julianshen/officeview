// Single-use binary transport. No structured document, callbacks or ports.
// The host transfers the complete arena. Request and reply have disjoint
// fixed windows so an invalid length cannot overwrite VM storage.
export const ARENA = 16 * 1024 * 1024
export const REQUEST = 12 * 1024 * 1024
export const REPLY = ARENA - 256 * 1024
// v7 adds sort eligibility, filtered row replies and formula-only requests.
// v8 adds the number-format cell flag and the currency-format patch prefix.
export const VERSION = 8
// Optional prefix on a Sub patch, followed by the zero-based source row.
// Older hosts reject the prefix as an invalid sheet rather than trusting it.
export const MOVED_TEXT = 0x80000000
export const SORT_UNSAFE = 64
// The cell has a number format other than General. A Currency written
// through Value replaces only a General format.
export const NUMBER_FORMAT = 128
// Optional prefix on a Sub patch: the cell took Excel's default currency
// format in this run. It comes before MOVED_TEXT and the sheet index.
export const CURRENCY_FORMAT = 0x40000000
// Mutually exclusive high bits of the sheet cell count. A v7 worker that
// doesn't know TABLE_ROWS_ONLY rejects the count as an oversized snapshot.
export const ROW_OPERATIONS_DISABLED = 0x80000000
export const TABLE_ROWS_ONLY = 0x40000000
// Only an exact, verified table may use the larger rectangle. The header
// consumes area but has no exclusion state and cannot be hidden.
export const filterLimits = { cells: 4096, tableCells: 8192, tableRows: 1000 } as const
export function filterFits(bodyRows: number, width: number, table: boolean) {
  const area = (bodyRows + 1) * width
  return area <= filterLimits.cells || (table && bodyRows <= filterLimits.tableRows && area <= filterLimits.tableCells)
}

export const sheetCellCount = (word: number) => word & ~(ROW_OPERATIONS_DISABLED | TABLE_ROWS_ONLY)
export const CURRENCY_CELL = 32
export const DEFAULT_CURRENCY = 1 << 17
export const DATE_CELL = 4
export const FORMATTED_TEXT = 8
export const WRITTEN_TEXT = 16 // text from an earlier Sub, without Excel entry coercion
export const DEFAULT_FORMATTED_TEXT = 1 << 16 // active-sheet word, outside the sheet index
export const DEFAULT_NUMBER_FORMAT = 1 << 19

// Optional procedure request field after the active-sheet word. Older
// workers fail the sheet-index check when this bit is present.
export const GRID_PICK = 1 << 18
// One-based source coordinates, including both ends of the rectangle.
export type GridPick = readonly [row: number, col: number, top: number, left: number, bottom: number, right: number]
export function validPick(pick: GridPick) {
  const [r, c, top, left, bottom, right] = pick
  return pick.length === 6 && pick.every(Number.isInteger) && 1 <= top && top <= r && r <= bottom && bottom <= 1048576 &&
    1 <= left && left <= c && c <= right && right <= 16384 && (bottom - top + 1) * (right - left + 1) <= 4096
}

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
export const DEPENDENT = 3
// Like DEPENDENT, with a count and sorted zero-based output indexes
// between the formula count and the first postfix stream.
export const BATCH = 4
// Before the batch cell count. Older workers reject this as oversized.
// Only verified table arithmetic gets a separate, bounded row budget.
export const TABLE_BATCH = 0x524f5731
export const rowLimits = { cells: 3000, ops: 16384, rounds: 2000, subtotalRefs: 6144 } as const
export const summaryKinds = ['average', 'min', 'max', 'count'] as const
export type SummaryKind = typeof summaryKinds[number]
// Manually hidden rows are refused at workbook admission. Both code
// families therefore exclude exactly the rows hidden by AutoFilter.
export function subtotalKind(code: number): SummaryKind | 'sum' | 'counta' | undefined {
  switch (code) {
    case 1: case 101: return 'average'
    case 2: case 102: return 'count'
    case 3: case 103: return 'counta'
    case 4: case 104: return 'max'
    case 5: case 105: return 'min'
    case 9: case 109: return 'sum'
  }
}
export const MAX_SUMMARY_RANGES = 30
// Reserve one of the 30 arguments for the function code.
export const MAX_SUBTOTAL_RANGES = MAX_SUMMARY_RANGES - 1
export const roundingKinds = ['round', 'roundup', 'rounddown'] as const
export type RoundingKind = typeof roundingKinds[number]
export const MAX_PRODUCT_RANGES = 30
export const chainLimits = { cells: 128, ops: 2048, calls: 32, args: 64, rangeCells: 1024 } as const
// Only SUBTOTAL over verified table columns can include a pair of
// complete 1,000-row fields. Bound dimensions before multiplying.
export function fitsSummaryRange(height: number, width: number, tableSubtotal: boolean) {
  return (height <= chainLimits.rangeCells && width <= Math.floor(chainLimits.rangeCells / height)) ||
    (tableSubtotal && height <= filterLimits.tableRows && width === 2)
}
export enum ChainOp { Number, Ref, Call, Add, Subtract, Multiply, Divide, Negate, Range, Match, VLookup, LookupText, Aggregate, Index, XLookup, SumProduct, Rounding, Summary, Ignored, FinalAdd, FinalSubtract, Subtotal, SubtotalRanges }

// Exact identifier lookup only. Do not trim, parse numbers, or give wildcard
// and escape characters any meaning. ASCII also bounds encoded bytes.
export function isLookupText(value: string) {
  return /^[ -~]{1,255}$/.test(value) && !/[*?~]/.test(value)
}

// Wire indices are append-only. A procedure and a chain see the same
// argument order, including the optional last range of SUMIF and AVERAGEIF.
export const aggregateKinds = ['sumif', 'countif', 'sumifs', 'countifs',
  'averageif', 'averageifs', 'minifs', 'maxifs'] as const
export type AggregateKind = typeof aggregateKinds[number]
export function aggregateMaxArgs(kind: AggregateKind) {
  switch (kind) {
    case 'countif': return 2
    case 'sumif': case 'averageif': return 3
    case 'countifs': return 16
    default: return 17 // initial values, then up to eight range/criterion pairs
  }
}
export function validAggregateArity(kind: AggregateKind, argc: number) {
  const max = aggregateMaxArgs(kind)
  return Number.isInteger(argc) && argc >= 2 && argc <= max && (max === 3 || (max - argc) % 2 === 0)
}
export function aggregateValueRange(kind: AggregateKind, argc: number) {
  if (kind === 'countif' || kind === 'countifs') return -1
  if (kind === 'sumif' || kind === 'averageif') return argc === 3 ? 2 : 0
  return 0
}
export function aggregateFirstCriterion(kind: AggregateKind) {
  return kind === 'sumifs' || kind === 'averageifs' || kind === 'minifs' || kind === 'maxifs' ? 2 : 1
}
export function aggregateRange(kind: AggregateKind, index: number) {
  return index === 0 || index % 2 !== aggregateFirstCriterion(kind) % 2
}

// A numeric-looking criterion is a comparison against numbers, unlike an
// exact identifier in MATCH. Never treat malformed operators as literal text.
export function parseCriterion(input: number | string) {
  if (typeof input === 'number') return Number.isFinite(input) ? { op: '=', value: input } : undefined
  if (!isLookupText(input)) return
  const prefix = /^(<=|>=|<>|=|<|>)/.exec(input)?.[0] ?? ''
  const op = prefix || '=', body = input.slice(prefix.length)
  if (!body || /^[<>=]/.test(body)) return
  if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(body)) {
    const value = Number(body)
    const digits = body.split(/[eE]/)[0].replace(/[.+-]/g, '').replace(/^0+|0+$/g, '')
    if (!Number.isFinite(value) || digits.length > 15 || (!value && digits.length)) return
    return { op, value }
  }
  if ((op !== '=' && op !== '<>') || /^(?:true|false|#.*)$/i.test(body.trim())) return
  // Do not guess locale-specific currency, percent, grouped numbers, dates
  // or times. Ordinary identifiers such as SKU-31 are still text.
  if (/\d/.test(body) && (!/[a-z]/i.test(body) || /^[\d eE.+-]+$/.test(body) ||
      /(?:^|[^a-z])(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?|am|pm)(?![a-z])/i.test(body) ||
      /^\s*\d{1,2}(?::\d{1,2}){0,2}\s*[ap]$/i.test(body))) return
  return { op, value: body.toLowerCase() }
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
