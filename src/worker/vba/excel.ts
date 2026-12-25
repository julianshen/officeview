import { Kind, Scalars } from './scalars'
import { Syntax, Tag } from './syntax'
import type { Adapter } from './program'
import type { Wire, Value } from './wire'

const CELLS = 1, QUALIFIED = 2, ROWS = 4, COLUMNS = 8, WRITE = 16, CLEAR = 32, READ = 64
const HASH = 16384, FIRST = 35000
const ROWS_MAX = 1048576, COLS_MAX = 16384
const cellKey = (sheet: number, row: number, col: number) => ((sheet * ROWS_MAX + row - 1) * COLS_MAX + col - 1)

// The adapter receives only scalar cells in admitted sheets. No Office handles,
// formula evaluator, document callbacks or JS property lookup.
export class Excel implements Adapter {
  private readonly names: Int32Array
  private readonly keys: Float64Array
  private readonly flags: Int32Array
  private readonly dirty: Int32Array
  private readonly target: Int32Array
  private readonly active: number
  private readonly sheets: number
  private changes = 0
  constructor(private readonly s: Syntax, private readonly v: Scalars, input: Wire) {
    this.target = s.words(5 * 35000)
    this.names = s.words(256)
    this.flags = s.words(HASH)
    this.dirty = s.words(1000)
    const storage = s.words(HASH * 2 + 1)
    this.keys = new Float64Array(s.memory, storage.byteOffset + storage.byteOffset % 8, HASH)
    this.sheets = input.uint()
    this.active = input.uint()
    if (this.sheets > 256 || this.active >= this.sheets) s.fail('Protection', 'sheet scope')
    let total = 0
    for (let i = 0; i < this.sheets; i++) {
      this.names[i] = FIRST + HASH + i
      v.string(this.names[i], input.text(128), 0)
      const count = input.uint()
      total += count
      if (total > 10000) s.fail('Limit', 'snapshot')
      for (let n = 0; n < count; n++) {
        const row = input.uint(), col = input.uint()
        if (!row || row > ROWS_MAX || !col || col > COLS_MAX) s.fail('Protection', 'coordinate')
        const id = this.locate(cellKey(i, row, col), 0)
        if (this.flags[id]) s.fail('Protection', 'duplicate cell')
        const state = input.uint()
        if (state > 2) s.fail('Protection', 'cell state')
        this.flags[id] = state + 1 // editable, read only, unavailable
        const value = input.value()
        if (typeof value === 'string') v.string(FIRST + id, value, 0)
        else if (typeof value === 'boolean') v.put(FIRST + id, Kind.Boolean, Number(value), 0)
        else if (typeof value === 'number') v.put(FIRST + id, Kind.Double, value, 0)
      }
    }
  }

  private locate(key: number, t: number) {
    let id = Math.imul((key ^ (key / 65536)) | 0, 0x9e3779b1) >>> 18
    while (this.flags[id] && this.keys[id] !== key) {
      this.s.spend(t)
      id = (id + 1) % HASH
    }
    this.keys[id] = key
    return id
  }
  reserves(name: string) {
    return name === 'activesheet' || name === 'worksheets' || name === 'range' || name === 'cells'
  }
  bind(id: number, write: boolean, invoke: boolean, argument: (id: number) => void) {
    const s = this.s
    const name = (node: number) => s.word(s.token[node])
    if (s.tag[id] !== Tag.Member) return 0
    let ref = s.a[id], mode = 0
    if (name(id) === 'count' && !write && !invoke && s.tag[ref] === Tag.Member) {
      mode = name(ref) === 'rows' ? ROWS : name(ref) === 'columns' ? COLUMNS : 0
      ref = s.a[ref]
    } else if (name(id) === 'clearcontents' && invoke) mode = CLEAR
    else if ((name(id) === 'value' || name(id) === 'value2') && !invoke) mode = write ? WRITE : READ
    if (!mode || s.tag[ref] !== Tag.Call) return 0
    const target = s.a[ref], args = s.b[ref], cells = name(target) === 'cells'
    if ((!cells && name(target) !== 'range') || !args) return 0
    if (s.tag[target] === Tag.Member) {
      const parent = s.a[target]
      if (s.tag[parent] === Tag.Call && s.tag[s.a[parent]] === Tag.Name && name(s.a[parent]) === 'worksheets') {
        const sheet = s.b[parent]
        if (!sheet || s.next[sheet] || (s.tag[sheet] !== Tag.Number && s.tag[sheet] !== Tag.Text)) return 0
        argument(s.b[parent])
        mode |= QUALIFIED
      } else if (s.tag[parent] !== Tag.Name || name(parent) !== 'activesheet') return 0
    }
    argument(args)
    if (cells) {
      if (!s.next[args] || s.next[s.next[args]]) return 0
      argument(s.next[args])
      mode |= CELLS
    } else if (s.next[args] || s.tag[args] !== Tag.Text) return 0
    return mode
  }

  member(id: number, op: number, slot: number) {
    const s = this.s, v = this.v, t = s.token[id]
    let sheet = this.active, arg = slot
    if (op & QUALIFIED) {
      if (v.type[arg] === Kind.String) {
        const name = v.text(arg, t).toUpperCase()
        sheet = -1
        for (let i = 0; i < this.sheets; i++) if (v.text(this.names[i], t).toUpperCase() === name) sheet = i
      } else sheet = v.number(arg, t) - 1
      arg++
    }
    if (!Number.isInteger(sheet) || sheet < 0 || sheet >= this.sheets) s.fail('Protection', 'worksheet', t)
    let r: number, c: number, lastRow: number, lastCol: number
    if (op & CELLS) {
      r = lastRow = v.number(arg, t)
      c = lastCol = v.number(arg + 1, t)
    } else {
      const ref = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/.exec(v.text(arg, t))
      if (!ref) return s.fail('Unsupported', 'range address', t)
      const column = (str: string) => {
        let n = 0
        for (const ch of str.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64
        return n
      }
      r = Number(ref[2]); c = column(ref[1])
      lastRow = Number(ref[4] ?? ref[2]); lastCol = column(ref[3] ?? ref[1])
    }
    if (!Number.isInteger(r) || !Number.isInteger(c) || r < 1 || c < 1 || lastRow < r || lastCol < c ||
        lastRow > ROWS_MAX || lastCol > COLS_MAX) s.fail('Protection', 'range bounds', t)
    if (op & (ROWS | COLUMNS)) return v.put(slot, Kind.Long, op & ROWS ? lastRow - r + 1 : lastCol - c + 1, t)
    if (op & READ) {
      if (lastRow !== r || lastCol !== c) s.fail('Unsupported', 'array read', t)
      const hit = this.locate(cellKey(sheet, r, c), t)
      if (this.flags[hit] === 3) s.fail('Unsupported', 'unavailable cell', t)
      // Match numeric entry arguments. Classify on read so saved cells and
      // values written earlier in this run have identical worksheet semantics.
      const source = FIRST + hit
      if (v.type[source] === Kind.Double && (v.value[source] | 0) === v.value[source])
        return v.put(slot, Kind.Long, v.value[source], t)
      return v.copy(slot, source, t)
    }
    this.target.set([sheet, r, c, lastRow, lastCol], slot * 5)
    if (op & CLEAR) this.assign(slot, -1, t)
  }

  assign(target: number, slot: number, t: number) {
    const [sheet, r, c, lastRow, lastCol] = this.target.subarray(target * 5, target * 5 + 5)
    this.s.spend(t, (lastRow - r + 1) * (lastCol - c + 1))
    for (let row = r; row <= lastRow; row++) for (let col = c; col <= lastCol; col++) {
      const id = this.locate(cellKey(sheet, row, col), t)
      if (this.flags[id] === 2 || this.flags[id] === 3) this.s.fail('Protection', 'read-only cell', t)
      // Worksheet cells expose numbers on readback, never raw Currency slots.
      if (slot >= 0 && this.v.type[slot] === Kind.Currency)
        this.v.put(slot, Kind.Double, this.v.worksheetNumber(slot, t), t)
      if (this.flags[id] !== 4) {
        if (this.changes >= this.dirty.length) this.s.fail('Limit', 'writes', t)
        this.dirty[this.changes++] = id
        this.flags[id] = 4
      }
      if (slot < 0) this.v.put(FIRST + id, Kind.Empty, 0, t)
      else this.v.copy(FIRST + id, slot, t)
    }
  }
  publish(out: Wire) {
    out.write(this.changes)
    for (let i = 0; i < this.changes; i++) {
      const id = this.dirty[i], key = this.keys[id], slot = FIRST + id
      out.write(Math.floor(key / COLS_MAX / ROWS_MAX))
      out.write(Math.floor(key / COLS_MAX) % ROWS_MAX)
      out.write(key % COLS_MAX)
      const value: Value = this.v.type[slot] === Kind.Empty ? null :
        this.v.type[slot] === Kind.String ? this.v.text(slot, 0) :
        this.v.type[slot] === Kind.Boolean ? !!this.v.value[slot] : this.v.value[slot]
      out.scalar(value)
    }
  }
}
