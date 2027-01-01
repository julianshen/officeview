import { cellAmount, checked, fromNumber, integerValue, product, rounded, toNumber } from './currency'
import { checkedDate, dateAdd, dateDiff, datePart, dateSerial } from './dates'
import { validDateSerial } from './wire'
import { LIMIT, Syntax } from './syntax'
import { instr, replace } from './strings'

// Variant is a declaration only. Missing is a private, unreadable slot
// state, observable only through a bound IsMissing(parameter) call. Integer
// is a declaration too. Its slots hold a Long within the 16-bit range, and the
// binder decides which operations must stay within it.
export enum Kind { Empty, Long, Double, String, Boolean, Currency, Variant, Missing, Date, Integer }
export function numberKind(raw: string) {
  return raw.includes('.') || Number(raw) > 2147483647 ? Kind.Double : Kind.Long
}
export function scalar(name: string) {
  switch (name) {
    case 'date': return Kind.Date
    case 'variant': return Kind.Variant
    case 'currency': return Kind.Currency
    case 'integer': return Kind.Integer
    case 'long': return Kind.Long
    case 'double': return Kind.Double
    case 'string': return Kind.String
    case 'boolean': return Kind.Boolean
    default: return Kind.Empty
  }
}

// Each value occupies a typed slot. String payloads use a monotonic UTF-16
// pool so a copy or ByVal call only copies the handle. No JS object values.
export class Scalars {
  readonly type: Int32Array
  readonly value: Float64Array
  private readonly units: BigInt64Array
  private readonly pool: Uint16Array
  private used = 1
  private readonly utf8 = new TextEncoder()
  constructor(readonly s: Syntax, readonly date1904 = false) {
    this.type = s.words(65536)
    const storage = s.words(this.type.length * 2 + 1)
    this.value = new Float64Array(s.memory, storage.byteOffset + (storage.byteOffset % 8), this.type.length)
    this.units = new BigInt64Array(s.memory, this.value.byteOffset, this.type.length)
    const block = s.words(1024 * 1024)
    this.pool = new Uint16Array(s.memory, block.byteOffset, block.byteLength / 2)
  }
  amount(slot: number, n: bigint, t: number) {
    this.s.spend(t)
    if (slot < 0 || slot >= this.type.length) this.s.fail('Limit', 'value slots', t)
    this.units[slot] = checked(this.s, t, n)
    this.type[slot] = Kind.Currency
  }
  // Arithmetic widens Long exactly. Assignment, CCur, a comparison and a sum
  // or difference convert a Double. A product or quotient uses mixed().
  private money(slot: number, t: number, convert = false) {
    this.s.spend(t)
    if (this.type[slot] === Kind.Currency) return this.units[slot]
    if (this.type[slot] === Kind.Long) return BigInt(this.value[slot]) * 10_000n
    if (convert && this.type[slot] === Kind.Double) return fromNumber(this.s, t, this.value[slot])
    return this.s.fail('Unsupported', 'Currency operand', t)
  }
  // An operand of Currency arithmetic that Excel carries out in Doubles.
  private mixed(slot: number, t: number) {
    if (this.type[slot] === Kind.Double) { this.s.spend(t); return this.value[slot] }
    return toNumber(this.s, t, this.money(slot, t))
  }
  worksheetDate(serial: number, t: number) {
    if (!validDateSerial(serial, this.date1904)) this.s.fail('Unsupported', 'worksheet date', t)
    // Excel inserts a fictitious 1900-02-29 between serials 59 and 61.
    return this.date1904 ? serial + 1462 : serial < 60 ? serial + 1 : serial
  }
  worksheetNumber(slot: number, t: number) {
    if (this.type[slot] === Kind.Date) {
      const date = this.value[slot]
      const serial = this.date1904 ? date - 1462 : date <= 60 ? date - 1 : date
      if (!validDateSerial(serial, this.date1904)) this.s.fail('Unsupported', 'worksheet date', t)
      return serial
    }
    if (this.type[slot] === Kind.Currency) return toNumber(this.s, t, this.money(slot, t))
    return this.number(slot, t)
  }
  // The worksheet number for a Currency slot. Value2 stores all four
  // decimals. Value stores the amount rounded to cents.
  cellMoney(slot: number, t: number, value2: boolean) {
    const units = this.money(slot, t)
    return toNumber(this.s, t, value2 ? units : cellAmount(units))
  }
  // What a formula receives when a function returns. Excel hands a Date
  // back as its automation serial and does not shift it into the 1904
  // system, so the cell lands 1,462 days later than the same date written
  // by a Sub (measured in Excel for Mac 16.118, validation V58). The 1900
  // result still goes through the worksheet mapping above.
  resultNumber(slot: number, t: number) {
    if (this.date1904 && this.type[slot] === Kind.Date) {
      const serial = this.value[slot]
      if (!validDateSerial(serial, true)) this.s.fail('Unsupported', 'worksheet date', t)
      return serial
    }
    return this.worksheetNumber(slot, t)
  }
  put(slot: number, kind: Kind, value: number, t: number) {
    if (slot < 0 || slot >= this.type.length) this.s.fail('Limit', 'value slots', t)
    if (kind === Kind.Date) value = checkedDate(this.s, t, value)
    if (kind === Kind.Currency) return this.amount(slot, fromNumber(this.s, t, value), t)
    if (kind === Kind.Integer) {
      if (value << 16 >> 16 !== value) this.s.fail('Runtime', 'overflow', t)
      kind = Kind.Long
    }
    if (!Number.isFinite(value) || (kind === Kind.Long && (value | 0) !== value)) this.s.fail('Runtime', 'overflow', t)
    this.type[slot] = kind === Kind.Variant ? Kind.Empty : kind
    this.value[slot] = value
  }
  // Relocate initialized array slots, including overlapping ranges. Move
  // raw bits so Currency values never round-trip through a JS number.
  move(to: number, from: number, end: number, t: number) {
    if (from < 0 || end < from || end > this.type.length || to < 0 || to + end - from > this.type.length)
      this.s.fail('Limit', 'value slots', t)
    this.s.spend(t, end - from)
    this.type.copyWithin(to, from, end)
    this.units.copyWithin(to, from, end)
  }
  // Round a number to a whole one, with ties to even.
  private whole(slot: number, t: number, bits: 16 | 32, feature: string) {
    switch (this.type[slot]) {
      case Kind.Long: return this.value[slot]
      case Kind.Double: return integerValue(this.s, t, this.value[slot], bits)
      case Kind.Currency: return integerValue(this.s, t, this.units[slot], bits)
      default: return this.s.fail('Unsupported', feature, t)
    }
  }
  copy(to: number, from: number, t: number, required?: Kind) {
    const type = this.type[from]
    if (type === Kind.Missing) this.s.fail('Unsupported', 'missing argument', t)
    if (required === Kind.Variant) required = undefined
    if ((required ?? type) === Kind.Currency) return this.amount(to, this.money(from, t, true), t)
    if (required === Kind.Integer || required === Kind.Long)
      return this.put(to, required, this.whole(from, t, required === Kind.Integer ? 16 : 32, 'implicit conversion'), t)
    if (required === Kind.Double && type === Kind.Currency) return this.put(to, Kind.Double, toNumber(this.s, t, this.units[from]), t)
    if (required !== undefined && type !== required && !(required === Kind.Double && type === Kind.Long))
      this.s.fail('Unsupported', 'implicit conversion', t)
    this.put(to, required ?? type, this.value[from], t)
  }
  string(slot: number, text: string, t: number) {
    if (text.length > LIMIT.string || this.used + text.length + 1 > this.pool.length) this.s.fail('Limit', 'string pool', t)
    this.s.spend(t, 1 + Math.ceil(text.length / 16))
    if (/[\uD800-\uDFFF]/u.test(text) || this.utf8.encode(text).length > LIMIT.string) this.s.fail('Limit', 'string bytes', t)
    this.put(slot, Kind.String, this.used, t)
    this.pool[this.used++] = text.length
    for (let i = 0; i < text.length; i++) this.pool[this.used++] = text.charCodeAt(i)
  }
  // Append directly into the arena for expanding operations. Charge and
  // check each piece before copying, publishing the handle only on success.
  buildString(slot: number, t: number, produce: (append: (text: string, start?: number, end?: number) => void) => void) {
    const first = this.used + 1
    if (first > this.pool.length) this.s.fail('Limit', 'string pool', t)
    let next = first, bytes = 0
    produce((text, start = 0, end = text.length) => {
      const size = end - start
      if (size > LIMIT.string - bytes) this.s.fail('Limit', 'string bytes', t)
      if (size > this.pool.length - next) this.s.fail('Limit', 'string pool', t)
      this.s.spend(t, Math.ceil(size / 16))
      for (let i = start; i < end; i++) {
        const code = text.codePointAt(i)!
        if (code >= 0xd800 && code <= 0xdfff) this.s.fail('Limit', 'string bytes', t)
        bytes += code < 128 ? 1 : code < 2048 ? 2 : code < 65536 ? 3 : 4
        if (bytes > LIMIT.string || (code >= 65536 && i + 1 >= end)) this.s.fail('Limit', 'string bytes', t)
        this.pool[next++] = text.charCodeAt(i)
        if (code >= 65536) this.pool[next++] = text.charCodeAt(++i)
      }
    })
    this.pool[this.used] = next - first
    this.put(slot, Kind.String, this.used, t)
    this.used = next
  }
  stringIndex(slot: number, t: number, minimum: number) {
    if (this.type[slot] !== Kind.Long) this.s.fail('Unsupported', 'string index type', t)
    const n = this.value[slot]
    if (n < minimum) this.s.fail('Runtime', 'string argument', t)
    return n
  }
  text(slot: number, t: number) {
    if (this.type[slot] !== Kind.String) this.s.fail('Unsupported', 'expected string', t)
    const p = this.value[slot], n = this.pool[p]
    this.s.spend(t, 1 + Math.ceil(n / 16))
    let out = ''
    for (let i = 1; i <= n; i += 1024) out += String.fromCharCode(...this.pool.subarray(p + i, p + Math.min(n + 1, i + 1024)))
    return out
  }
  number(slot: number, t: number) {
    if (this.type[slot] !== Kind.Long && this.type[slot] !== Kind.Double) this.s.fail('Unsupported', 'expected number', t)
    return this.value[slot]
  }
  bool(slot: number, t: number) {
    if (this.type[slot] !== Kind.Boolean) this.s.fail('Unsupported', 'expected Boolean', t)
    return this.value[slot] !== 0
  }
  unary(slot: number, t: number) {
    const op = this.s.word(t)
    if (op === 'not') this.put(slot, Kind.Boolean, Number(!this.bool(slot, t)), t)
    else if (this.type[slot] === Kind.Currency) this.amount(slot, op === '-' ? -this.units[slot] : this.units[slot], t)
    else this.put(slot, this.type[slot], this.number(slot, t) * (op === '-' ? -1 : 1), t)
  }
  compare(left: number, right: number, op: string, t: number) {
    const comparable = (i: number) => {
      if (this.type[left] === Kind.Date || this.type[right] === Kind.Date) {
        if (this.type[i] !== Kind.Date) this.s.fail('Unsupported', 'date comparison', t)
        return this.value[i]
      }
      // Excel compares a Currency with a Double as Currencies: 2.35 equals
      // 2.35000001 and is not above 2.34999 (Excel for Mac 16.118).
      if (this.type[left] === Kind.Currency || this.type[right] === Kind.Currency) return this.money(i, t, true)
      if (this.type[i] === Kind.String && this.type[left] === this.type[right]) return this.text(i, t)
      if (this.type[i] === Kind.Boolean && this.type[left] === this.type[right]) return -this.value[i]
      return this.number(i, t)
    }
    const a = comparable(left), b = comparable(right)
    switch (op) {
      case '=': return a === b
      case '<>': return a !== b
      case '<': return a < b
      case '>': return a > b
      case '<=': return a <= b
      case '>=': return a >= b
      default: return this.s.fail('Unsupported', 'comparison', t)
    }
  }
  binary(slot: number, t: number) {
    const op = this.s.word(t), right = slot + 1
    if (op === '&') {
      const a = this.text(slot, t), b = this.text(right, t)
      if (a.length + b.length > LIMIT.string) this.s.fail('Limit', 'concatenation', t)
      return this.string(slot, a + b, t)
    }
    if (op === 'and' || op === 'or') {
      const a = this.bool(slot, t), b = this.bool(right, t)
      return this.put(slot, Kind.Boolean, Number(op === 'and' ? a && b : a || b), t)
    }
    if (['=', '<>', '<', '>', '<=', '>='].includes(op)) {
      return this.put(slot, Kind.Boolean, Number(this.compare(slot, right, op, t)), t)
    }
    const lhs = this.type[slot], rhs = this.type[right]
    if (lhs === Kind.Date || rhs === Kind.Date) {
      const a = this.value[slot], b = this.value[right]
      if (op === '-' && lhs === Kind.Date && rhs === Kind.Date) return this.put(slot, Kind.Double, a - b, t)
      if (op === '+' && (lhs === Kind.Long || rhs === Kind.Long)) return this.put(slot, Kind.Date, a + b, t)
      if (op === '-' && rhs === Kind.Long) return this.put(slot, Kind.Date, a - b, t)
      return this.s.fail('Unsupported', 'date operator', t)
    }
    if (lhs === Kind.Currency || rhs === Kind.Currency) {
      // Measured in Excel for Mac 16.118. Division, and a product with a
      // Double, are ordinary Double arithmetic. In a sum or difference the
      // Double becomes a Currency first, as CCur would make it, and the
      // result is a Currency: 0.3@ + 0.00005 is 0.3001.
      const real = lhs === Kind.Double || rhs === Kind.Double
      if (op === '/' || (real && op === '*')) {
        const x = this.mixed(slot, t), y = this.mixed(right, t)
        if (op === '/' && !y) this.s.fail('Runtime', 'division by zero', t)
        return this.put(slot, Kind.Double, op === '/' ? x / y : x * y, t)
      }
      const a = this.money(slot, t, real), b = this.money(right, t, real)
      switch (op) {
        case '+': return this.amount(slot, a + b, t)
        case '-': return this.amount(slot, a - b, t)
        case '*': return this.amount(slot, product(this.s, t, a, b), t)
        default: return this.s.fail('Unsupported', 'Currency operator', t)
      }
    }
    const a = this.number(slot, t), b = this.number(right, t)
    const kind = op === '/' || this.type[slot] === Kind.Double || this.type[right] === Kind.Double ? Kind.Double : Kind.Long
    if (op === '/' && !b) this.s.fail('Runtime', 'division by zero', t)
    switch (op) {
      case '+': return this.put(slot, kind, a + b, t)
      case '-': return this.put(slot, kind, a - b, t)
      case '*': return this.put(slot, kind, a * b, t)
      case '/': return this.put(slot, kind, a / b, t)
      default: this.s.fail('Unsupported', 'operator', t)
    }
  }
  builtin(slot: number, t: number, count: number) {
    const name = this.s.word(t)
    const arg = (i: number, kind: Kind) => {
      if (this.type[slot + i] !== kind) this.s.fail('Unsupported', 'date argument', t)
      return this.value[slot + i]
    }
    const index = (i: number) => {
      const n = this.number(slot + i, t)
      if (!Number.isInteger(n) || n < 0 || n > 2147483647) this.s.fail('Runtime', 'substring index', t)
      return n
    }
    switch (name) {
      case 'dateserial':
        return this.put(slot, Kind.Date, dateSerial(this.s, t, arg(0, Kind.Long), arg(1, Kind.Long), arg(2, Kind.Long)), t)
      case 'dateadd':
        return this.put(slot, Kind.Date, dateAdd(this.s, t, this.text(slot, t), arg(1, Kind.Long), arg(2, Kind.Date)), t)
      case 'datediff':
        return this.put(slot, Kind.Long, dateDiff(this.s, t, this.text(slot, t), arg(1, Kind.Date), arg(2, Kind.Date)), t)
      case 'cdate':
        if (![Kind.Long, Kind.Double, Kind.Date].includes(this.type[slot])) this.s.fail('Unsupported', 'date argument', t)
        return this.put(slot, Kind.Date, this.value[slot], t)
      case 'year': case 'month': case 'day': case 'weekday':
        return this.put(slot, Kind.Long, datePart(this.s, t, name, arg(0, Kind.Date)), t)
      case 'isempty': return this.put(slot, Kind.Boolean, Number(this.type[slot] === Kind.Empty), t)
      case 'cdbl': {
        const type = this.type[slot]
        // VBA True converts to -1, independently of the internal Boolean slot.
        if (type === Kind.Boolean) return this.put(slot, Kind.Double, this.bool(slot, t) ? -1 : 0, t)
        if (type !== Kind.Long && type !== Kind.Double && type !== Kind.Currency)
          return this.s.fail('Unsupported', 'CDbl argument', t)
        return this.copy(slot, slot, t, Kind.Double)
      }
      case 'cbool': {
        const type = this.type[slot]
        if (type === Kind.Boolean) return
        if (type !== Kind.Long && type !== Kind.Double && type !== Kind.Currency)
          return this.s.fail('Unsupported', 'CBool argument', t)
        const nonzero = type === Kind.Currency ? this.units[slot] !== 0n : this.value[slot] !== 0
        return this.put(slot, Kind.Boolean, Number(nonzero), t)
      }
      case 'cstr': {
        // Only spell whole Long-range numbers. No locale-dependent decimal,
        // scientific or calendar formatting, and no lossy Currency conversion.
        const type = this.type[slot]
        if (type === Kind.String) return
        if (type === Kind.Empty) return this.string(slot, '', t)
        if (type === Kind.Boolean) return this.string(slot, this.bool(slot, t) ? 'True' : 'False', t)
        let n: number
        if (type === Kind.Currency && this.units[slot] % 10_000n === 0n) n = Number(this.units[slot] / 10_000n)
        else if (type === Kind.Long || type === Kind.Double) n = this.value[slot]
        else return this.s.fail('Unsupported', 'CStr argument', t)
        if ((n | 0) !== n) return this.s.fail('Unsupported', 'CStr argument', t)
        return this.string(slot, String(n), t)
      }
      case 'ccur': return this.amount(slot, this.money(slot, t, true), t)
      case 'cint': return this.put(slot, Kind.Integer, this.whole(slot, t, 16, 'CInt argument'), t)
      case 'clng': return this.put(slot, Kind.Long, this.whole(slot, t, 32, 'CLng argument'), t)
      case 'round': {
        if (this.type[slot] !== Kind.Currency || (count === 2 && this.type[slot + 1] !== Kind.Long))
          this.s.fail('Unsupported', 'Round arguments', t)
        const places = count === 2 ? this.value[slot + 1] : 0
        return this.amount(slot, rounded(this.s, t, this.units[slot], places), t)
      }
      case 'abs':
        if (this.type[slot] === Kind.Currency) {
          const n = this.units[slot]
          return this.amount(slot, n < 0n ? -n : n, t)
        }
        return this.put(slot, this.type[slot], Math.abs(this.number(slot, t)), t)
      case 'int': return this.put(slot, this.type[slot], Math.floor(this.number(slot, t)), t)
      case 'fix': return this.put(slot, this.type[slot], Math.trunc(this.number(slot, t)), t)
      case 'len': return this.put(slot, Kind.Long, this.text(slot, t).length, t)
      case 'ucase': case 'lcase': {
        const str = this.text(slot, t)
        this.s.spend(t, 1 + Math.ceil(str.length / 16))
        if (/[^\x00-\x7f]/.test(str)) this.s.fail('Unsupported', 'case mapping', t)
        return this.string(slot, name === 'ucase' ? str.toUpperCase() : str.toLowerCase(), t)
      }
      case 'instr': return this.put(slot, Kind.Long, instr(this, slot, t, count), t)
      case 'replace': return replace(this, slot, t, count)
      case 'trim': {
        const str = this.text(slot, t)
        let a = 0, b = str.length
        while (a < b && str[a] === ' ') a++
        while (b > a && str[b - 1] === ' ') b--
        return this.string(slot, str.slice(a, b), t)
      }
      case 'left': return this.string(slot, this.text(slot, t).slice(0, index(1)), t)
      case 'right': {
        const str = this.text(slot, t)
        return this.string(slot, str.slice(Math.max(0, str.length - index(1))), t)
      }
      case 'mid': {
        const start = index(1)
        if (!start) this.s.fail('Runtime', 'Mid start', t)
        return this.string(slot, this.text(slot, t).slice(start - 1, count === 3 ? start - 1 + index(2) : undefined), t)
      }
      default: this.s.fail('Unsupported', 'built-in', t)
    }
  }
}
