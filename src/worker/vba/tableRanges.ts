import { Kind, type Scalars } from './scalars'
import type { Syntax } from './syntax'
import { isTableColumn, isTableName, type Wire } from './wire'

export const TABLES_MAX = 64
const COLUMNS_MAX = 512, NAME_MAX = 64
const ENTRIES = TABLES_MAX + COLUMNS_MAX + 1, HASH = 2048, FIELDS = 6
// ASCII case only. Other letters must match exactly.
const fold = (text: string) => text.replace(/[a-z]/g, letter => letter.toUpperCase())

// Fixed table rectangles from the host: a header row and at least one data
// row, without a totals row. A macro reads them and can never change them.
export class Tables {
  // Per table: sheet, first row, first column, last row, last column, and
  // the number of written cells already checked against its edges.
  readonly fields: Int32Array
  // Open-addressed index of (owner, name). Owner zero holds table names,
  // otherwise one plus the table that has the column. Zero is a free slot.
  private readonly index: Int32Array
  private readonly owner: Int32Array
  private readonly place: Int32Array // table, or one-based column
  private readonly text: Int32Array // scalar slot of the name
  private entries = 0
  constructor(private readonly s: Syntax, private readonly v: Scalars, private readonly nameSlots: number) {
    this.fields = s.words(TABLES_MAX * FIELDS)
    this.index = s.words(HASH)
    this.owner = s.words(ENTRIES)
    this.place = s.words(ENTRIES)
    this.text = s.words(ENTRIES)
  }

  // header returns the scalar slot of a read-only text cell, or zero.
  read(input: Wire, sheets: number, rows: number, cols: number, header: (sheet: number, row: number, col: number) => number) {
    const { s, v, fields } = this, count = input.uint()
    if (!count || count > TABLES_MAX) s.fail('Protection', 'tables')
    let columns = 0
    for (let table = 0; table < count; table++) {
      s.spend(0)
      const sheet = input.uint(), name = input.text(NAME_MAX)
      const r = input.uint(), c = input.uint(), lastRow = input.uint(), lastCol = input.uint()
      if (sheet >= sheets || !isTableName(name) || !r || !c || lastRow <= r || lastCol < c || lastRow > rows || lastCol > cols)
        s.fail('Protection', 'table')
      columns += lastCol - c + 1
      if (columns > COLUMNS_MAX) s.fail('Limit', 'table columns')
      for (let at = 0; at < table * FIELDS; at += FIELDS) {
        s.spend(0)
        if (fields[at] === sheet && r <= fields[at + 3] && lastRow >= fields[at + 1] && c <= fields[at + 4] && lastCol >= fields[at + 2])
          s.fail('Protection', 'table overlap')
      }
      fields.set([sheet, r, c, lastRow, lastCol, 0], table * FIELDS)
      v.string(this.nameSlots + table, name, 0)
      this.add(0, name, table, this.nameSlots + table, 'duplicate table')
      for (let col = c; col <= lastCol; col++) {
        s.spend(0)
        const title = input.text(NAME_MAX), slot = header(sheet, r, col)
        if (!isTableColumn(title) || !slot || v.type[slot] !== Kind.String || v.text(slot, 0) !== title)
          s.fail('Protection', 'table header')
        // The cell is read-only, so its own text can serve as the name.
        this.add(table + 1, title, col - c + 1, slot, 'duplicate column')
      }
    }
  }
  private add(owner: number, name: string, place: number, slot: number, fault: string) {
    const at = this.locate(owner, name, 0)
    if (this.index[at]) this.s.fail('Protection', fault)
    const entry = ++this.entries
    this.owner[entry] = owner
    this.place[entry] = place
    this.text[entry] = slot
    this.index[at] = entry
  }
  // The index is at most a third full, so every probe sequence ends.
  private locate(owner: number, name: string, t: number) {
    const key = fold(name)
    let hash = owner + 1
    for (let i = 0; i < key.length; i++) hash = Math.imul(hash ^ key.charCodeAt(i), 0x01000193)
    let at = Math.imul(hash, 0x9e3779b1) >>> 21
    this.s.spend(t)
    for (let entry = this.index[at]; entry; entry = this.index[at]) {
      if (this.owner[entry] === owner && fold(this.v.text(this.text[entry], t)) === key) break
      this.s.spend(t)
      at = (at + 1) % HASH
    }
    return at
  }
  // A table-only sheet must describe exactly one table, even if the macro
  // only uses ordinary addresses and never looks up the table by name.
  onlyOn(sheet: number) {
    let found = -1
    for (let at = 0; at < this.fields.length && this.fields[at + 3]; at += FIELDS) {
      this.s.spend(0)
      if (this.fields[at] !== sheet) continue
      if (found >= 0) this.s.fail('Protection', 'table layout')
      found = at
    }
    return found >= 0 ? found : this.s.fail('Protection', 'table layout')
  }
  // Without the explicit sheet flag even an exact match stays off limits.
  checkPlain(sheet: number, r: number, c: number, lastRow: number, lastCol: number, t: number) {
    const { fields } = this
    for (let at = 0; at < fields.length; at += FIELDS) {
      this.s.spend(t)
      if (fields[at + 3] && fields[at] === sheet && r <= fields[at + 3] && lastRow >= fields[at + 1] &&
          c <= fields[at + 4] && lastCol >= fields[at + 2]) this.s.fail('Unsupported', 'table rows', t)
    }
  }
  // The offset of the table's fields. A name is visible only on its sheet.
  find(sheet: number, name: string, t: number): number {
    const entry = name.length <= NAME_MAX ? this.index[this.locate(0, name, t)] : 0
    const at = this.place[entry] * FIELDS
    return entry && this.fields[at] === sheet ? at : this.s.fail('Unsupported', 'table', t)
  }
  // The sheet column of a table column given by name or one-based position.
  column(at: number, slot: number, t: number): number {
    const { s, v, fields } = this
    let place: number
    if (v.type[slot] === Kind.String) {
      const name = v.text(slot, t)
      const entry = name.length <= NAME_MAX ? this.index[this.locate(at / FIELDS + 1, name, t)] : 0
      place = this.place[entry]
    } else place = v.type[slot] === Kind.Long ? v.value[slot] : 0
    if (place < 1 || place > fields[at + 4] - fields[at + 2] + 1) s.fail('Unsupported', 'table column', t)
    return fields[at + 2] + place - 1
  }
}
