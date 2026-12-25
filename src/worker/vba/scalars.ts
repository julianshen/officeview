import { LIMIT, Syntax } from './syntax'

export enum Kind { Empty, Long, Double, String, Boolean }
export function scalar(name: string) {
  switch (name) {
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
  private readonly pool: Uint16Array
  private used = 1
  private readonly utf8 = new TextEncoder()
  constructor(readonly s: Syntax) {
    this.type = s.words(65536)
    const storage = s.words(this.type.length * 2 + 1)
    this.value = new Float64Array(s.memory, storage.byteOffset + (storage.byteOffset % 8), this.type.length)
    const block = s.words(1024 * 1024)
    this.pool = new Uint16Array(s.memory, block.byteOffset, block.byteLength / 2)
  }
  put(slot: number, kind: Kind, value: number, t: number) {
    if (slot < 0 || slot >= this.type.length) this.s.fail('Limit', 'value slots', t)
    if (!Number.isFinite(value) || (kind === Kind.Long && (value | 0) !== value)) this.s.fail('Runtime', 'overflow', t)
    this.type[slot] = kind
    this.value[slot] = value
  }
  copy(to: number, from: number, t: number, required?: Kind) {
    const type = this.type[from]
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
    else this.put(slot, this.type[slot], this.number(slot, t) * (op === '-' ? -1 : 1), t)
  }
  compare(left: number, right: number, op: string, t: number) {
    const comparable = (i: number) => {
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
    const index = (i: number) => {
      const n = this.number(slot + i, t)
      if (!Number.isInteger(n) || n < 0 || n > 2147483647) this.s.fail('Runtime', 'substring index', t)
      return n
    }
    switch (name) {
      case 'abs': return this.put(slot, this.type[slot], Math.abs(this.number(slot, t)), t)
      case 'int': return this.put(slot, this.type[slot], Math.floor(this.number(slot, t)), t)
      case 'fix': return this.put(slot, this.type[slot], Math.trunc(this.number(slot, t)), t)
      case 'len': return this.put(slot, Kind.Long, this.text(slot, t).length, t)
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
