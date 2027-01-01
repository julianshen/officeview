import { aggregate, summarize, sumProduct } from './aggregate'
import { checkVectors, exactLookup, indexValue, xlookup } from './lookup'
import { worksheetRound } from './rounding'
import { Kind, Scalars } from './scalars'
import { LIMIT, Syntax, Tag } from './syntax'
import { LOCALS, STACK, type Adapter } from './program'
import { growRegion } from './rangeGeometry'
import { constants, endOf, findFrom, matches, searchText, wildcard } from './search'
import { applyOrder, BLANK_KEY, compareKey, filterCriterion, filterMatches, NUMBER_KEY, SORT_MAX_CELLS, sortText, stableSort, TEXT_KEY } from './sortFilter'
import { Tables } from './tableRanges'
import { GRID_PICK, type GridPick, validPick, aggregateKinds, aggregateRange, chainLimits, filterFits, filterLimits, CURRENCY_CELL, CURRENCY_FORMAT, DATE_CELL, DEFAULT_CURRENCY, DEFAULT_FORMATTED_TEXT, DEFAULT_NUMBER_FORMAT, FORMATTED_TEXT, NUMBER_FORMAT, ROW_OPERATIONS_DISABLED, sheetCellCount, MOVED_TEXT, SORT_UNSAFE, TABLE_ROWS_ONLY, WRITTEN_TEXT, isRangeName, MAX_PRODUCT_RANGES, MAX_SUBTOTAL_RANGES, MAX_SUMMARY_RANGES, subtotalKind, summaryKinds, roundingKinds, TABLES, validAggregateArity, type Wire, type Value } from './wire'

const CELLS = 1, QUALIFIED = 2, ROWS = 4, COLUMNS = 8, WRITE = 16, CLEAR = 32, READ = 64
const CAPTURE = 128, EACH = 256, SHEET_OP = 512, REF_SHEET = 1024, REF_RANGE = 2048, RANGE_OP = 4096, VALUE2 = 8192, TRANSFER = 16384
// A sheet qualifier is either literal or captured, never both. Reserve
// the pair for a frozen selection. CELLS narrows it to the active cell.
const PICKED = QUALIFIED | REF_SHEET
// One navigation step, applied to the rectangle its receiver yields. DERIVED
// means an earlier step left that rectangle in the first argument's target.
const OFFSET = 1 << 15, RESIZE = 1 << 16, USED = 1 << 17, REGION = 1 << 18, DERIVED = 1 << 19, COUNT = 1 << 20
// One part of a table: its data rows, its header row or neither for both,
// limited to a single column by COLUMN.
const TABLE = 1 << 21, BODY = 1 << 22, HEADER = 1 << 23, COLUMN = 1 << 24
// Two more steps, each yielding one cell. VERTICAL moves along a column, or
// searches down each column first. BACKWARD is up, left or previous.
const END = 1 << 25, FIND = 1 << 26, VERTICAL = 1 << 27, BACKWARD = 1 << 28, MATCH_CASE = 1 << 29
const LOOKUP = 1 << 30
// Sheet operations never combine with LOOKUP. Use exact combinations for
// functions whose arguments have independent rectangle slots.
// The low bits of dest hold how many arguments there are, then the kind.
const AGGREGATE = SHEET_OP | LOOKUP, ARGC_BITS = 5
const INDEX = AGGREGATE | CELLS, XLOOKUP = AGGREGATE | QUALIFIED
const PRODUCT = AGGREGATE | CELLS | QUALIFIED
const SUBTOTAL = AGGREGATE | ROWS | CELLS
const ROUNDING = AGGREGATE | ROWS, SUMMARY = AGGREGATE | COLUMNS
// Sort: three direction bits, a header bit and then the number of keys.
const SORT = AGGREGATE | ROWS | COLUMNS, FILTER = AGGREGATE | CLEAR
const HAS_HEADER = 8, KEY_COUNT_SHIFT = 4
const FILTER_AND = 1, FILTER_OR = 2
const MOVING = DATE_CELL | CURRENCY_CELL | FORMATTED_TEXT
// Flags a request can carry, and one that only this run sets: the cell
// took the default currency format from a Currency written through Value.
const CELL_FLAGS = DATE_CELL | CURRENCY_CELL | FORMATTED_TEXT | WRITTEN_TEXT | SORT_UNSAFE | NUMBER_FORMAT
const CURRENCY_ADDED = 256
const RECEIVER_SHEET = 1, RECEIVER_RANGE = 2, RECEIVER_FILTER = 3, RECEIVER_VISIBLE = 4
// The target table is independent of scalar storage. Saved Range locals
// use offsets 1..LOCALS-1, disjoint from the two block bands and the stack.
const CAPTURE_OFFSET = STACK - LIMIT.depth, EACH_OFFSET = CAPTURE_OFFSET - LIMIT.depth
const TARGET_SLOTS = 35000
const HASH = 16384, FIRST = TARGET_SLOTS
// Scalar slots after the cells hold sheet, range and then table names.
// The 64 table names end below the collection items at 52000.
const SHEETS_MAX = 256, SHEET_NAME = FIRST + HASH, RANGE_NAME = SHEET_NAME + SHEETS_MAX
const NAMED_MAX = 256, NAMED_HASH = 512, TABLE_NAME = RANGE_NAME + NAMED_MAX
const ROWS_MAX = 1048576, COLS_MAX = 16384
const EACH_MAX_CELLS = 4096, TRANSFER_MAX_CELLS = 4096, REGION_MAX_CELLS = 4096, FIND_MAX_CELLS = 4096
const cellKey = (sheet: number, row: number, col: number) => ((sheet * ROWS_MAX + row - 1) * COLS_MAX + col - 1)

// The adapter receives only scalar cells in admitted sheets. No Office handles,
// formula evaluator, document callbacks or JS property lookup.
export class Excel implements Adapter {
  private readonly names: Int32Array
  private readonly keys: Float64Array
  private readonly formats: Int32Array
  private readonly defaultFormat: number
  private readonly flags: Int32Array
  // One-based snapshot row of saved text. Only Sort carries it to another
  // cell. Ordinary writes clear it even when the new string is identical.
  private readonly textRow: Int32Array
  private readonly dirty: Int32Array
  private readonly target: Int32Array
  // Whether each target slot was bound through Value2.
  private readonly value2: Int32Array
  private readonly receiver: Int32Array
  private readonly source: Int32Array
  private readonly dest: Int32Array
  // Open-addressed index of (sheet, uppercase name). Zero is a free slot,
  // otherwise one plus the entry in ranges: sheet, first cell, last cell.
  private readonly named: Int32Array
  private readonly ranges: Int32Array
  private readonly tables: Tables
  private readonly active: number
  private readonly pick?: GridPick
  private readonly sheets: number
  // First and last used cell of each sheet. A zero first row means none.
  private readonly extents: Int32Array
  private readonly rect: Int32Array
  private readonly spans: Int32Array
  // Every materialized cell, so a search can skip the gaps between them.
  private readonly cells: Int32Array
  private materialized = 0
  private changes = 0
  private revision = 0 // cell writes so far
  // Per sheet: -1 disables row operations, 0 allows plain ranges, and a
  // positive value is one plus the field offset of the only eligible table.
  private readonly rowScope: Int32Array
  // Row positions while sorting: the order, a merge buffer and each key cell.
  private readonly order: Int32Array
  private readonly merged: Int32Array
  private readonly sortKeys: Int32Array
  // The one filter of this run: one plus its sheet, its rectangle, how many
  // rows it hides and then those rows.
  private readonly filter: Int32Array
  // One exclusion per field per data row. Replacing a field updates each
  // row's exclusion count without reevaluating any other field.
  private readonly excluded: Uint8Array
  private readonly exclusions: Int32Array
  private filterRevision = 0
  constructor(private readonly s: Syntax, private readonly v: Scalars, input: Wire) {
    this.target = s.words(5 * TARGET_SLOTS)
    this.value2 = s.words(TARGET_SLOTS)
    this.receiver = s.words(LIMIT.nodes + 1)
    this.source = s.words(LIMIT.nodes + 1)
    this.dest = s.words(LIMIT.nodes + 1)
    this.names = s.words(SHEETS_MAX)
    this.named = s.words(NAMED_HASH)
    this.ranges = s.words(NAMED_MAX * 5)
    this.formats = s.words(HASH)
    this.flags = s.words(HASH)
    this.textRow = s.words(HASH)
    this.dirty = s.words(1000)
    this.cells = s.words(HASH)
    this.extents = s.words(SHEETS_MAX * 4)
    this.rect = s.words(4)
    this.rowScope = s.words(SHEETS_MAX)
    this.order = s.words(SORT_MAX_CELLS)
    this.merged = s.words(SORT_MAX_CELLS)
    this.sortKeys = s.words(SORT_MAX_CELLS)
    // Per-row state still fits the plain single-column limit. Only the
    // per-field exclusion flags scale with area, one byte per cell.
    this.filter = s.words(6 + filterLimits.cells)
    const flags = s.words(filterLimits.tableCells / 4)
    this.excluded = new Uint8Array(flags.buffer, flags.byteOffset, flags.byteLength)
    this.exclusions = s.words(filterLimits.cells)
    this.spans = s.words(8)
    const storage = s.words(HASH * 2 + 1)
    this.keys = new Float64Array(s.memory, storage.byteOffset + storage.byteOffset % 8, HASH)
    this.tables = new Tables(s, v, TABLE_NAME)
    this.sheets = input.uint()
    const active = input.uint()
    this.active = (active & ~(DEFAULT_FORMATTED_TEXT | DEFAULT_CURRENCY | DEFAULT_NUMBER_FORMAT | GRID_PICK)) >>> 0
    this.defaultFormat = (active & DEFAULT_FORMATTED_TEXT ? FORMATTED_TEXT : 0) |
      (active & DEFAULT_CURRENCY ? CURRENCY_CELL : 0) | (active & DEFAULT_NUMBER_FORMAT ? NUMBER_FORMAT : 0)
    if (this.sheets > SHEETS_MAX || this.active >= this.sheets) s.fail('Protection', 'sheet scope')
    if (active & GRID_PICK) {
      this.pick = [input.uint(), input.uint(), input.uint(), input.uint(), input.uint(), input.uint()]
      if (!validPick(this.pick)) s.fail('Protection', 'selection')
    }
    let total = 0
    for (let i = 0; i < this.sheets; i++) {
      this.names[i] = SHEET_NAME + i
      v.string(this.names[i], input.text(128), 0)
      const counted = input.uint(), count = sheetCellCount(counted)
      const disabled = counted & ROW_OPERATIONS_DISABLED, tableOnly = counted & TABLE_ROWS_ONLY
      if (disabled && tableOnly) s.fail('Protection', 'table layout')
      this.rowScope[i] = disabled ? -1 : tableOnly
      total += count
      if (total > 10000) s.fail('Limit', 'snapshot')
      for (let n = 0; n < count; n++) {
        const row = input.uint(), col = input.uint()
        if (!row || row > ROWS_MAX || !col || col > COLS_MAX) s.fail('Protection', 'coordinate')
        const id = this.locate(cellKey(i, row, col), 0)
        if (this.flags[id]) s.fail('Protection', 'duplicate cell')
        const raw = input.uint(), state = (raw & ~CELL_FLAGS) >>> 0
        this.formats[id] = raw & CELL_FLAGS
        if (state > 2 || ((raw & CURRENCY_CELL) && (raw & DATE_CELL))) s.fail('Protection', 'cell state')
        this.flags[id] = state + 1 // editable, read only, unavailable
        this.cells[this.materialized++] = id
        this.extend(i, row, col)
        const value = input.value()
        if ((raw & WRITTEN_TEXT) && (state !== 0 || typeof value !== 'string')) s.fail('Protection', 'cell state')
        if ((this.formats[id] & DATE_CELL) && typeof value === 'number') v.worksheetDate(value, 0)
        if (typeof value === 'string') {
          if (!(raw & WRITTEN_TEXT)) this.textRow[id] = row
          v.string(FIRST + id, value, 0)
        } else if (typeof value === 'boolean') v.put(FIRST + id, Kind.Boolean, Number(value), 0)
        else if (typeof value === 'number') v.put(FIRST + id, Kind.Double, value, 0)
      }
    }
    // Tables come before names. Their marker is too large for a name count.
    let count = input.remaining ? input.uint() : undefined
    if (count === TABLES) {
      this.tables.read(input, this.sheets, ROWS_MAX, COLS_MAX, (sheet, row, col) => {
        const id = this.locate(cellKey(sheet, row, col), 0)
        return this.flags[id] === 2 ? FIRST + id : 0
      })
      count = input.remaining ? input.uint() : undefined
    }
    for (let i = 0; i < this.sheets; i++) {
      if (this.rowScope[i] === TABLE_ROWS_ONLY) this.rowScope[i] = 1 + this.tables.onlyOn(i)
    }
    if (count !== undefined) this.readNames(input, count)
  }

  // The host resolves scope and shadowing. Each entry is one fixed
  // rectangle on the sheet whose Range call can use the name.
  private readNames(input: Wire, count: number) {
    const { s } = this
    if (!count || count > NAMED_MAX) s.fail('Protection', 'named ranges')
    for (let i = 0; i < count; i++) {
      s.spend(0)
      const sheet = input.uint(), raw = input.text(64)
      const r = input.uint(), c = input.uint(), lastRow = input.uint(), lastCol = input.uint()
      if (sheet >= this.sheets || !isRangeName(raw) || !r || !c || lastRow < r || lastCol < c ||
          lastRow > ROWS_MAX || lastCol > COLS_MAX) s.fail('Protection', 'named range')
      // Uppercase only after the ASCII check, because ß would become SS.
      const name = raw.toUpperCase(), slot = this.locateName(sheet, name, 0)
      if (this.named[slot]) s.fail('Protection', 'duplicate name')
      this.v.string(RANGE_NAME + i, name, 0)
      this.ranges.set([sheet, r, c, lastRow, lastCol], i * 5)
      this.named[slot] = i + 1
    }
  }
  // The table is at most half full, so every probe sequence ends.
  private locateName(sheet: number, name: string, t: number) {
    let hash = sheet + 1
    for (let i = 0; i < name.length; i++) hash = Math.imul(hash ^ name.charCodeAt(i), 0x01000193)
    let slot = Math.imul(hash, 0x9e3779b1) >>> 23
    this.s.spend(t)
    for (let entry = this.named[slot]; entry; entry = this.named[slot]) {
      if (this.ranges[(entry - 1) * 5] === sheet && this.v.text(RANGE_NAME + entry - 1, t) === name) break
      this.s.spend(t)
      slot = (slot + 1) % NAMED_HASH
    }
    return slot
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
  private extend(sheet: number, row: number, col: number) {
    const e = this.extents, at = sheet * 4, fresh = !e[at]
    if (fresh || row < e[at]) e[at] = row
    if (fresh || col < e[at + 1]) e[at + 1] = col
    if (row > e[at + 2]) e[at + 2] = row
    if (col > e[at + 3]) e[at + 3] = col
  }
  private slotOf(base: number, offset: number, stmt: number, t: number) {
    if (stmt < 0) {
      if (-stmt >= LOCALS || base - stmt >= TARGET_SLOTS) this.s.fail('Limit', 'target slots', t)
      return base - stmt
    }
    const depth = this.s.depth[stmt]
    if (depth < 1 || depth > LIMIT.depth) this.s.fail('Limit', 'block depth', t)
    const slot = base + offset + depth - 1
    if (slot < 0 || slot >= TARGET_SLOTS) this.s.fail('Limit', 'target slots', t)
    return slot
  }
  // Row zero is never a valid worksheet coordinate.
  clearRange(slot: number) {
    this.target.fill(0, slot * 5, slot * 5 + 5)
  }
  isNothing(slot: number) {
    return this.target[slot * 5 + 1] === 0
  }
  private resolveSheet(slot: number, t: number) {
    const v = this.v
    if (v.type[slot] === Kind.String) {
      const name = v.text(slot, t).toUpperCase()
      let sheet = -1
      for (let i = 0; i < this.sheets; i++) {
        if (v.text(this.names[i], t).toUpperCase() !== name) continue
        if (sheet !== -1) this.s.fail('Protection', 'ambiguous worksheet', t)
        sheet = i
      }
      return sheet
    }
    return v.number(slot, t) - 1
  }
  reserves(name: string) {
    return name === 'selection' || name === 'activecell' || name === 'thisworkbook' || name === 'activesheet' || name === 'worksheets' || name === 'range' || name === 'cells' ||
      name === 'rows' || name === 'columns' || name === 'application' || name === 'worksheetfunction' || constants.has(name) ||
      name === 'xlascending' || name === 'xldescending' || name === 'xlyes' || name === 'xlno' ||
      name === 'xlor' || name === 'xland' || name === 'xlcelltypevisible'
  }
  transfer(op: number) {
    return op & READ ? op | TRANSFER : 0
  }
  bind(
    id: number,
    write: boolean,
    invoke: boolean,
    argument: (id: number) => void,
    capture: number,
    reference: (node: number) => number,
  ): number {
    const s = this.s
    const name = (node: number) => s.word(s.token[node])
    const ungroupedName = (node: number) => s.tag[node] === Tag.Name && !s.flags[node]
    const sheetArgOf = (node: number) => {
      const target = s.a[node]
      if (s.tag[node] !== Tag.Call || name(target) !== 'worksheets') return 0
      // ThisWorkbook only qualifies this literal sheet lookup. Never
      // evaluate the root or create a workbook object in the interpreter.
      if (!ungroupedName(target)) {
        const root = s.a[target]
        if (s.tag[target] !== Tag.Member || !ungroupedName(root) || name(root) !== 'thisworkbook') return 0
      }
      const sheet = s.b[node]
      return sheet && !s.next[sheet] && (s.tag[sheet] === Tag.Number || s.tag[sheet] === Tag.Text) ? sheet : 0
    }
    const bindSheet = (owner: number, node: number) => {
      if (ungroupedName(node) && name(node) === 'activesheet') return SHEET_OP
      const sheet = sheetArgOf(node)
      if (sheet) {
        argument(sheet)
        return SHEET_OP | QUALIFIED
      }
      const ref = reference(node)
      if (ref > 0 && this.receiver[ref] === RECEIVER_SHEET) {
        this.source[owner] = ref
        return SHEET_OP | REF_SHEET
      }
      return 0
    }
    // The Member called with one literal argument, or zero.
    const literalCall = (node: number, method: string) => {
      const target = s.a[node], arg = s.b[node]
      return s.tag[node] === Tag.Call && s.tag[target] === Tag.Member && name(target) === method && arg && !s.next[arg] &&
        (s.tag[arg] === Tag.Text || (method === 'listcolumns' && s.tag[arg] === Tag.Number)) ? target : 0
    }
    const bindTable = (owner: number, node: number) => {
      const target = literalCall(node, 'listobjects')
      const flags = target && bindSheet(owner, s.a[target])
      if (!flags) return 0
      argument(s.b[node])
      return TABLE | (flags & ~SHEET_OP)
    }
    // A table's rectangle never changes, so it needs no step of its own.
    const bindPart = (owner: number, node: number) => {
      const part = name(node), base = s.a[node], column = literalCall(base, 'listcolumns')
      if (s.tag[node] !== Tag.Member || (part !== 'range' && part !== 'databodyrange' && (part !== 'headerrowrange' || column))) return 0
      const flags = bindTable(owner, column ? s.a[column] : base)
      if (!flags) return 0
      if (column) argument(s.b[base])
      return flags | (column ? COLUMN : 0) | (part === 'databodyrange' ? BODY : part === 'headerrowrange' ? HEADER : 0)
    }
    // The Member of a navigation step, or zero.
    const stepOf = (node: number) => {
      if (s.tag[node] === Tag.Member) return name(node) === 'usedrange' || name(node) === 'currentregion' ? node : 0
      if (s.tag[node] !== Tag.Call || s.tag[s.a[node]] !== Tag.Member) return 0
      return ['offset', 'resize', 'end', 'find'].includes(name(s.a[node])) ? s.a[node] : 0
    }
    const endFlags = (arg: number) => {
      if (!arg || s.next[arg] || !ungroupedName(arg)) return 0
      switch (name(arg)) {
        case 'xlup': return END | VERTICAL | BACKWARD
        case 'xldown': return END | VERTICAL
        case 'xltoleft': return END | BACKWARD
        case 'xltoright': return END
        default: return 0
      }
    }
    // What, After, LookIn, LookAt, SearchOrder, SearchDirection, MatchCase,
    // MatchByte, SearchFormat. Excel remembers omitted options between calls.
    const findFlags = (what: number) => {
      const after = s.next[what], lookIn = s.next[after], lookAt = s.next[lookIn], order = s.next[lookAt]
      const direction = s.next[order], matchCase = s.next[direction], matchByte = s.next[matchCase], format = s.next[matchByte]
      const constant = (node: number, ...allowed: string[]) => ungroupedName(node) && allowed.includes(name(node))
      const no = (node: number) => s.tag[node] === Tag.Boolean && name(node) === 'false'
      if (!format || s.next[format] || s.tag[after] !== Tag.Call || name(s.a[after]) !== 'range' ||
          !constant(lookIn, 'xlvalues') || !constant(lookAt, 'xlwhole') || !constant(order, 'xlbyrows', 'xlbycolumns') ||
          !constant(direction, 'xlnext', 'xlprevious') || s.tag[matchCase] !== Tag.Boolean || !no(matchByte) || !no(format)) return 0
      return FIND | (name(order) === 'xlbycolumns' ? VERTICAL : 0) | (name(direction) === 'xlprevious' ? BACKWARD : 0) |
        (no(matchCase) ? 0 : MATCH_CASE)
    }
    // Steps are separate operations. Each one finishes before the arguments
    // of the next, which may call a helper that changes the sheet.
    const bindStep = (owner: number, node: number): number => {
      const step = stepOf(node), from = s.a[step]
      if (name(step) === 'usedrange') {
        const sheetFlags = bindSheet(owner, from)
        return sheetFlags && (USED | (sheetFlags & ~SHEET_OP))
      }
      if (step === node) {
        const flags = bindRange(owner, from)
        return flags && (REGION | flags)
      }
      const first = s.b[node], second = s.next[first]
      if (name(step) === 'end' || name(step) === 'find') {
        const options = name(step) === 'end' ? endFlags(first) : findFlags(first)
        const flags = options && bindRange(owner, from)
        if (!flags) return 0
        if (options & FIND) {
          argument(first)
          // After is a range operand with its own sheet.
          this.receiver[second] = RECEIVER_RANGE
          argument(second)
        }
        return options | flags
      }
      if (!first || !second || s.next[second]) return 0
      const flags = bindRange(owner, from)
      if (!flags) return 0
      argument(first)
      argument(second)
      return flags | (name(step) === 'offset' ? OFFSET : RESIZE)
    }
    // Only literal Range calls, table columns and captured Range locals
    // can supply coordinates to these readers while a filter is active.
    const fieldSource = (node: number) =>
      (s.tag[node] === Tag.Member && name(node) === 'databodyrange' && !!literalCall(s.a[node], 'listcolumns')) ||
      (s.tag[node] === Tag.Call && name(s.a[node]) === 'range') || reference(node) < 0
    const picked = (node: number) => ungroupedName(node) && (name(node) === 'selection' || name(node) === 'activecell')
    const bindRange = (owner: number, node: number): number => {
      if (picked(node)) return RANGE_OP | PICKED | (name(node) === 'activecell' ? CELLS : 0)
      if (stepOf(node)) {
        if (node === owner) return bindStep(owner, node)
        // Admit this node as an operand of its owner. Anywhere else a bare
        // range has no value and stays unbound.
        this.receiver[node] = RECEIVER_RANGE
        argument(node)
        return DERIVED
      }
      const ref = reference(node)
      if (ref < 0 || (ref && this.receiver[ref] === RECEIVER_RANGE)) {
        this.source[owner] = ref
        return REF_RANGE
      }
      if (s.tag[node] !== Tag.Call) return bindPart(owner, node)
      const target = s.a[node], args = s.b[node], cells = name(target) === 'cells'
      if ((!cells && name(target) !== 'range') || !args) return 0
      // Validate arguments before appending any qualifier so failed binds leave no side effects.
      if (cells) {
        if (!s.next[args] || s.next[s.next[args]]) return 0
      } else if (s.next[args] || s.tag[args] !== Tag.Text) return 0
      let flags = RANGE_OP | (cells ? CELLS : 0)
      if (s.tag[target] === Tag.Member) {
        const sheetFlags = bindSheet(owner, s.a[target])
        if (!sheetFlags) return 0
        flags |= sheetFlags & ~SHEET_OP
      } else if (!ungroupedName(target)) return 0
      argument(args)
      if (cells) argument(s.next[args])
      return flags
    }
    if (capture) {
      if (write || invoke) return 0
      const tag = capture < 0 ? Tag.Set : s.tag[capture]
      const isEach = tag === Tag.Each, isWith = tag === Tag.With
      if (!isEach && !isWith && capture >= 0) return 0
      if (isEach && s.tag[id] === Tag.Call && s.tag[s.a[id]] === Tag.Member && name(s.a[id]) === 'specialcells') {
        const source = s.a[s.a[id]], arg = s.b[id]
        // No navigation or general expression evaluation on a filtered sheet.
        if (!fieldSource(source)) return 0
        if (!ungroupedName(arg) || name(arg) !== 'xlcelltypevisible' || s.next[arg]) return 0
        const flags = bindRange(id, source)
        if (!flags) return 0
        this.receiver[capture] = RECEIVER_VISIBLE
        this.dest[id] = capture
        return CAPTURE | EACH | flags
      }
      const rangeFlags = bindRange(id, id)
      if (rangeFlags) {
        if (capture > 0) this.receiver[capture] = RECEIVER_RANGE
        this.dest[id] = capture
        return CAPTURE | (isEach ? EACH : 0) | rangeFlags
      }
      if (isWith) {
        const sheetFlags = bindSheet(id, id)
        if (sheetFlags) {
          this.receiver[capture] = RECEIVER_SHEET
          this.dest[id] = capture
          return CAPTURE | sheetFlags
        }
      }
      return 0
    }
    if (this.receiver[id] === RECEIVER_RANGE || this.receiver[id] === RECEIVER_FILTER) return bindRange(id, id)
    // These are syntax-only roots. Neither Application nor WorksheetFunction
    // is ever a value.
    const worksheetFunction = (root: number) => {
      const app = s.a[root]
      return name(root) === 'worksheetfunction' && (ungroupedName(root) ||
        (s.tag[root] === Tag.Member && ungroupedName(app) && name(app) === 'application'))
    }
    // The spellings that only bindRange can bind. Any other operand might
    // leave a scalar on the stack and no rectangle in its target. A step is
    // always a member, as a bare Offset(1) can be a macro's own function.
    const rangeOperand = (node: number) => picked(node) || !!stepOf(node) || (s.tag[node] === Tag.Call
      ? name(s.a[node]) === 'range' || name(s.a[node]) === 'cells'
      : s.tag[node] === Tag.Member && ['range', 'databodyrange', 'headerrowrange'].includes(name(node)))
    const rangeArgument = (node: number, kind = RECEIVER_RANGE) => {
      // A leading dot in a Sort or AutoFilter statement can supply a
      // captured With range. bindRange checks the captured receiver kind.
      if (!rangeOperand(node) && s.tag[node] !== Tag.WithRef && reference(node) >= 0) return false
      this.receiver[node] = kind
      argument(node)
      return true
    }
    if (!invoke && !write && s.tag[id] === Tag.Call && s.tag[s.a[id]] === Tag.Member) {
      const method = s.a[id], fn = name(method), root = s.a[method]
      const rounding = roundingKinds.findIndex(each => each === fn)
      if (rounding >= 0) {
        const first = s.b[id], second = s.next[first]
        if (!worksheetFunction(root) || !second || s.next[second]) return 0
        argument(first)
        argument(second)
        this.dest[id] = rounding
        return ROUNDING
      }
      if (fn === 'subtotal' && worksheetFunction(root)) {
        const first = s.b[id], field = s.next[first]
        if (s.tag[first] !== Tag.Number || !field) return 0
        const raw = s.raw(s.token[first]), code = Number(raw)
        if (raw !== String(code) || !subtotalKind(code)) return 0
        let argc = 0
        for (let a = field; a; a = s.next[a]) {
          if (++argc > MAX_SUBTOTAL_RANGES || !fieldSource(a) || !rangeArgument(a, RECEIVER_FILTER)) return 0
        }
        this.dest[id] = code << ARGC_BITS | argc
        return SUBTOTAL
      }
      const summary = summaryKinds.findIndex(each => each === fn)
      if (summary >= 0 || fn === 'sumproduct' || fn === 'sum') {
        if (!worksheetFunction(root)) return 0
        let argc = 0
        for (let a = s.b[id]; a; a = s.next[a]) argc++
        if (summary >= 0) {
          if (!argc || argc > MAX_SUMMARY_RANGES) return 0
        } else if (fn === 'sum' ? argc !== 1 : argc < 2 || argc > MAX_PRODUCT_RANGES) return 0
        for (let a = s.b[id]; a; a = s.next[a]) if (!rangeArgument(a)) return 0
        this.dest[id] = summary >= 0 ? (summary << ARGC_BITS) | argc : argc
        return summary >= 0 ? SUMMARY : PRODUCT
      }
      const kind = aggregateKinds.findIndex(each => each === fn)
      if (kind >= 0) {
        let argc = 0
        for (let a = s.b[id]; a; a = s.next[a]) argc++
        if (!worksheetFunction(root) || !validAggregateArity(aggregateKinds[kind], argc)) return 0
        for (let a = s.b[id], i = 0; a; a = s.next[a], i++) {
          if (aggregateRange(aggregateKinds[kind], i)) {
            if (!rangeArgument(a)) return 0
          } else argument(a)
        }
        this.dest[id] = kind << ARGC_BITS | argc
        return AGGREGATE
      }
      if (fn === 'index' || fn === 'xlookup') {
        if (!worksheetFunction(root)) return 0
        const first = s.b[id], second = s.next[first], third = s.next[second]
        if (!second) return 0
        if (fn === 'index') {
          if (s.next[third] || !rangeArgument(first)) return 0
          argument(second)
          if (third) argument(third)
          this.dest[id] = third ? 3 : 2
          return INDEX
        }
        if (!third) return 0
        const fallback = s.next[third]
        // A fallback cannot run code, read a cell or fault on a successful
        // match. Accept a signed numeric literal only. Modes are syntax.
        if (fallback) {
          const signed = s.tag[fallback] === Tag.Unary && (name(fallback) === '-' || name(fallback) === '+')
          const literal = signed ? s.a[fallback] : fallback
          if (s.tag[literal] !== Tag.Number) return 0
          const match = s.next[fallback], search = s.next[match]
          const mode = (node: number, raw: string) => s.tag[node] === Tag.Number && s.raw(s.token[node]) === raw
          if ((match && !mode(match, '0')) || (search && (!mode(search, '1') || s.next[search]))) return 0
        }
        argument(first)
        if (!rangeArgument(second) || !rangeArgument(third)) return 0
        if (fallback) argument(fallback)
        this.dest[id] = fallback ? 4 : 3
        return XLOOKUP
      }
      // Evaluate the key before any range operands.
      if (fn === 'match' || fn === 'vlookup') {
        if (!worksheetFunction(root)) return 0
        const key = s.b[id], data = s.next[key], third = s.next[data]
        const mode = fn === 'match' ? third : s.next[third]
        const zero = s.tag[mode] === Tag.Number && s.raw(s.token[mode]) === '0'
        if (!mode || s.next[mode] || (!zero && !(fn === 'vlookup' && s.tag[mode] === Tag.Boolean && name(mode) === 'false'))) return 0
        if (fn === 'vlookup') {
          const column = s.raw(s.token[third])
          if (s.tag[third] !== Tag.Number || !/^[1-9][0-9]{0,3}$/.test(column)) return 0
          this.dest[id] = Number(column)
        }
        argument(key)
        const flags = bindRange(id, data)
        return flags && (LOOKUP | flags)
      }
    }
    if (invoke && !write && s.tag[id] === Tag.Call && s.tag[s.a[id]] === Tag.Member && s.b[id]) {
      const method = s.a[id], first = s.b[id], second = s.next[first], third = second && s.next[second]
      const constant = (node: number, ...allowed: string[]) => ungroupedName(node) && allowed.includes(name(node))
      // Require an explicit Header so no saved sort preference is needed.
      if (name(method) === 'sort') {
        if (!rangeArgument(s.a[method])) return 0
        let key = first, count = 0, options = 0
        while (s.next[key]) {
          const order = s.next[key]
          if (count >= 3 || !constant(order, 'xlascending', 'xldescending') || !rangeArgument(key)) return 0
          if (name(order) === 'xldescending') options |= 1 << count
          count++
          key = s.next[order]
        }
        if (!count) return 0
        if (!key || !constant(key, 'xlyes', 'xlno')) s.fail('Unsupported', 'sort header', s.token[key || method])
        this.dest[id] = (count << KEY_COUNT_SHIFT) | options | (name(key) === 'xlyes' ? HAS_HEADER : 0)
        return SORT
      }
      if (name(method) === 'autofilter') {
        const fourth = s.next[third]
        if (!second || (third && (!constant(third, 'xland', 'xlor') || !fourth || s.next[fourth])) ||
            !rangeArgument(s.a[method], RECEIVER_FILTER)) return 0
        argument(first)
        argument(second)
        if (third) {
          this.dest[id] = name(third) === 'xland' ? FILTER_AND : FILTER_OR
          argument(fourth)
        }
        return FILTER
      }
    }
    // Call .ClearContents() and .ClearContents have the same receiver.
    const member = invoke && s.tag[id] === Tag.Call && !s.b[id] ? s.a[id] : id
    if (s.tag[member] !== Tag.Member) return 0
    let ref = s.a[member], mode = 0
    if (name(member) === 'showalldata' && invoke && !write) {
      const flags = bindSheet(id, ref)
      return flags && (flags | CLEAR)
    }
    if (name(member) === 'count' && !write && !invoke && ungroupedName(ref)) {
      if (name(ref) === 'rows') return SHEET_OP | ROWS
      if (name(ref) === 'columns') return SHEET_OP | COLUMNS
    }
    if (name(member) === 'count' && !write && !invoke && s.tag[ref] === Tag.Member) {
      mode = name(ref) === 'rows' ? ROWS : name(ref) === 'columns' ? COLUMNS : 0
      if (mode) {
        ref = s.a[ref]
        const sheet = bindSheet(id, ref)
        if (sheet) return sheet | mode
      } else if (name(ref) === 'listrows' || name(ref) === 'listcolumns') {
        const flags = bindTable(id, s.a[ref])
        return flags && (flags | (name(ref) === 'listrows' ? BODY | ROWS : COLUMNS))
      }
    }
    if (!mode && name(member) === 'count' && !write && !invoke) mode = COUNT
    // The first row or column, as opposed to how many there are.
    else if (name(member) === 'row' && !write && !invoke) mode = COUNT | ROWS
    else if (name(member) === 'column' && !write && !invoke) mode = COUNT | COLUMNS
    else if (name(member) === 'clearcontents' && invoke) mode = CLEAR
    else if ((name(member) === 'value' || name(member) === 'value2') && !invoke) mode = (write ? WRITE : READ) | (name(member) === 'value2' ? VALUE2 : 0)
    if (!mode) return 0
    if ((mode & (READ | WRITE)) && ungroupedName(ref)) {
      const source = reference(ref)
      if (source > 0 && this.receiver[source] === RECEIVER_VISIBLE) {
        this.source[id] = source
        return mode | REF_RANGE
      }
    }
    const rangeFlags = bindRange(id, ref)
    return rangeFlags ? mode | rangeFlags : 0
  }

  member(id: number, op: number, slot: number, base: number) {
    const s = this.s, v = this.v, t = s.token[id]
    if (op === ROUNDING) {
      const value = v.type[slot] === Kind.Currency ? v.worksheetNumber(slot, t) : v.number(slot, t)
      const result = worksheetRound(s, t, roundingKinds[this.dest[id]], value, v.number(slot + 1, t))
      return v.put(slot, Kind.Double, result, t)
    }
    if (op === AGGREGATE || op === PRODUCT || op === SUMMARY || op === SUBTOTAL) return this.aggregate(id, slot, t, op)
    if (op === INDEX || op === XLOOKUP) return this.selectValue(op, this.dest[id], slot, t)
    if (op === SORT) return this.sort(this.dest[id], slot, t)
    if (op === FILTER) return this.hideRows(this.dest[id], slot, t)
    if (op & SHEET_OP) {
      let sheet = this.active
      if (op & QUALIFIED) sheet = this.resolveSheet(slot, t)
      else if (op & REF_SHEET) sheet = this.target[this.slotOf(base, CAPTURE_OFFSET, this.source[id], t) * 5]
      if (!Number.isInteger(sheet) || sheet < 0 || sheet >= this.sheets) s.fail('Protection', 'worksheet', t)
      if (op & CLEAR) {
        if (this.filter[0] !== sheet + 1) s.fail('Unsupported', 'filter sheet', t)
        this.filter[0] = 0
        this.filterRevision++
        return
      }
      if (op & (ROWS | COLUMNS)) return v.put(slot, Kind.Long, op & ROWS ? ROWS_MAX : COLS_MAX, t)
      const dest = this.slotOf(base, CAPTURE_OFFSET, this.dest[id], t)
      this.target.set([sheet, 0, 0, 0, 0], dest * 5)
      return
    }
    let sheet: number, r: number, c: number, lastRow: number, lastCol: number
    let arg = slot + (op & LOOKUP ? 1 : 0)
    if (op & DERIVED) {
      [sheet, r, c, lastRow, lastCol] = this.target.subarray(arg * 5, arg * 5 + 5)
      arg++
    } else if (op & REF_RANGE) {
      const source = this.slotOf(base, CAPTURE_OFFSET, this.source[id], t)
      if (this.source[id] < 0 && this.isNothing(source)) {
        // Set a = b copies Nothing too. Navigation and all other uses
        // dereference b and must fail before its coordinates can be used.
        if (op === (CAPTURE | REF_RANGE) && this.dest[id] < 0)
          return this.clearRange(this.slotOf(base, CAPTURE_OFFSET, this.dest[id], t))
        s.fail('Runtime', 'range not set', t)
      }
      const from = source * 5
      sheet = this.target[from]
      r = this.target[from + 1]
      c = this.target[from + 2]
      lastRow = this.target[from + 3]
      lastCol = this.target[from + 4]
    } else if ((op & PICKED) === PICKED) {
      if (!this.pick) return s.fail('Unsupported', 'selection', t)
      sheet = this.active
      if (op & CELLS) {
        r = lastRow = this.pick[0]
        c = lastCol = this.pick[1]
      } else {
        r = this.pick[2]
        c = this.pick[3]
        lastRow = this.pick[4]
        lastCol = this.pick[5]
      }
    } else {
      if (op & QUALIFIED) {
        sheet = this.resolveSheet(arg, t)
        arg++
      } else if (op & REF_SHEET) {
        sheet = this.target[this.slotOf(base, CAPTURE_OFFSET, this.source[id], t) * 5]
      } else sheet = this.active
      if (!Number.isInteger(sheet) || sheet < 0 || sheet >= this.sheets) s.fail('Protection', 'worksheet', t)
      if (op & TABLE) {
        const { fields } = this.tables, at = this.tables.find(sheet, v.text(arg++, t), t)
        this.checkEdges(at, t)
        r = fields[at + 1] + (op & BODY ? 1 : 0)
        c = fields[at + 2]
        lastRow = op & HEADER ? r : fields[at + 3]
        lastCol = fields[at + 4]
        if (op & COLUMN) c = lastCol = this.tables.column(at, arg++, t)
      } else if (op & USED) {
        const at = sheet * 4, none = !this.extents[at]
        r = none ? 1 : this.extents[at]
        c = none ? 1 : this.extents[at + 1]
        lastRow = none ? 1 : this.extents[at + 2]
        lastCol = none ? 1 : this.extents[at + 3]
      } else if (op & CELLS) {
        r = lastRow = v.number(arg, t)
        c = lastCol = v.number(arg + 1, t)
        arg += 2
      } else {
        const text = v.text(arg++, t)
        const ref = /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/.exec(text)
        if (ref) {
          const column = (str: string) => {
            let n = 0
            for (const ch of str.toUpperCase()) n = n * 26 + ch.charCodeAt(0) - 64
            return n
          }
          r = Number(ref[2]); c = column(ref[1])
          lastRow = Number(ref[4] ?? ref[2]); lastCol = column(ref[3] ?? ref[1])
        } else {
          const entry = text.length <= 64 && isRangeName(text) ? this.named[this.locateName(sheet, text.toUpperCase(), t)] : 0
          if (!entry) return s.fail('Unsupported', 'range address', t)
          const at = (entry - 1) * 5
          r = this.ranges[at + 1]
          c = this.ranges[at + 2]
          lastRow = this.ranges[at + 3]
          lastCol = this.ranges[at + 4]
        }
      }
    }
    if (!Number.isInteger(sheet) || sheet < 0 || sheet >= this.sheets) s.fail('Protection', 'worksheet', t)
    // AutoFilter and Subtotal can resolve a filtered rectangle. Never admit a
    // navigation step that reads cells just because its result is filtered.
    const filtering = this.receiver[id] === RECEIVER_FILTER && !(op & (END | FIND | REGION))
    const visible = !!(op & REF_RANGE) && this.source[id] > 0 && this.receiver[this.source[id]] === RECEIVER_VISIBLE
    const capturing = !!(op & EACH) && this.receiver[this.dest[id]] === RECEIVER_VISIBLE
    if (visible) this.checkCursor(this.source[id], base, t)
    else if (!filtering && !capturing) this.unfiltered(sheet, t)
    const check = () => {
      if (!Number.isInteger(r) || !Number.isInteger(c) || r < 1 || c < 1 || lastRow < r || lastCol < c ||
          lastRow > ROWS_MAX || lastCol > COLS_MAX) s.fail('Protection', 'range bounds', t)
    }
    check()
    if (op & (OFFSET | RESIZE)) {
      if (v.type[arg] !== Kind.Long || v.type[arg + 1] !== Kind.Long) s.fail('Unsupported', 'range index', t)
      const rows = v.value[arg], cols = v.value[arg + 1]
      lastRow = op & OFFSET ? lastRow + rows : r + rows - 1
      lastCol = op & OFFSET ? lastCol + cols : c + cols - 1
      if (op & OFFSET) { r += rows; c += cols }
      check()
    } else if (op & REGION) {
      if (lastRow !== r || lastCol !== c) s.fail('Unsupported', 'region source', t)
      ;[r, c, lastRow, lastCol] = this.region(sheet, r, c, t)
    } else if (op & END) {
      if (lastRow !== r || lastCol !== c) s.fail('Unsupported', 'End source', t)
      const line = (at: number) => this.filled(sheet, op & VERTICAL ? at : r, op & VERTICAL ? c : at, t)
      const step = op & BACKWARD ? -1 : 1
      const at = endOf(op & VERTICAL ? r : c, op & VERTICAL ? ROWS_MAX : COLS_MAX, step, line,
        from => this.nearest(sheet, op & VERTICAL ? c : r, from, !!(op & VERTICAL), step, line, t))
      if (op & VERTICAL) r = lastRow = at
      else c = lastCol = at
    } else if (op & FIND) {
      const rows = lastRow - r + 1, cols = lastCol - c + 1, after = (arg + 1) * 5
      const [on, row, col, endRow, endCol] = this.target.subarray(after, after + 5)
      if (rows * cols > FIND_MAX_CELLS) s.fail('Limit', 'search cells', t)
      // Excel can widen a search of a single cell to the whole sheet.
      if (rows * cols === 1) s.fail('Unsupported', 'search range', t)
      if (on !== sheet || row !== endRow || col !== endCol || row < r || row > lastRow || col < c || col > lastCol)
        s.fail('Unsupported', 'search start', t)
      const what = v.type[arg] === Kind.String ? v.text(arg, t) : ''
      if (!searchText(what)) s.fail('Unsupported', 'search text', t)
      if (wildcard(what)) s.fail('Unsupported', 'search wildcard', t)
      const width = op & VERTICAL ? rows : cols
      const start = op & VERTICAL ? (col - c) * rows + row - r : (row - r) * cols + col - c
      const hit = findFrom(start, rows * cols, op & BACKWARD ? -1 : 1, index => {
        const major = Math.floor(index / width), minor = index % width
        return this.equals(sheet, r + (op & VERTICAL ? minor : major), c + (op & VERTICAL ? major : minor), what, !!(op & MATCH_CASE), t)
      })
      if (hit < 0) {
        // Only a terminal Find assigned directly to a Range local may
        // return Nothing. An intermediate step still requires a rectangle.
        if ((op & CAPTURE) && this.dest[id] < 0)
          return this.clearRange(this.slotOf(base, CAPTURE_OFFSET, this.dest[id], t))
        s.fail('Runtime', 'search result', t)
      }
      const major = Math.floor(hit / width), minor = hit % width
      r = lastRow = r + (op & VERTICAL ? minor : major)
      c = lastCol = c + (op & VERTICAL ? major : minor)
    }
    if (op & LOOKUP) {
      const width = lastCol - c + 1, height = lastRow - r + 1, column = this.dest[id]
      if (height * width > chainLimits.rangeCells) s.fail('Limit', 'range elements', t)
      if (!column && height > 1 && width > 1) s.fail('Unsupported', 'lookup vector', t)
      if (column > width) s.fail('Unsupported', 'lookup column', t)
      const key = v.type[slot] === Kind.String ? v.text(slot, t) : v.number(slot, t)
      const result = exactLookup(s, t, key, height * width, width, column, (index, text) => {
        return this.lookupCell(sheet, r, c, width, index, text, t)
      })
      return v.put(slot, (result | 0) === result ? Kind.Long : Kind.Double, result, t)
    }
    if (op & CAPTURE) {
      const stmt = this.dest[id]
      if ((op & EACH) && (lastRow - r + 1) * (lastCol - c + 1) > EACH_MAX_CELLS)
        s.fail('Limit', 'range elements', t)
      if (capturing) {
        // In a single-column cursor the last column is implicit. Keep the
        // filter version there so a suspended traversal cannot change rows.
        if (this.filter[0] !== sheet + 1 || c !== lastCol || r === lastRow) s.fail('Unsupported', 'visible range', t)
        // The table filter covers exactly its full rectangle. Even a saved
        // Range must address one whole body column, never an adjacent cell.
        if (this.rowScope[sheet] > 0) {
          if (r !== this.filter[1] + 2 || lastRow !== this.filter[3] + 1 || c < this.filter[2] + 1 || c > this.filter[4] + 1)
            s.fail('Unsupported', 'visible range', t)
        } else if (op & TABLE) s.fail('Unsupported', 'visible range', t)
        lastCol = this.filterRevision
      }
      const dest = this.slotOf(base, op & EACH ? EACH_OFFSET : CAPTURE_OFFSET, stmt, t)
      this.target.set([sheet, r, c, lastRow, lastCol], dest * 5)
      return
    }
    if (op & COUNT && op & (ROWS | COLUMNS)) return v.put(slot, Kind.Long, op & ROWS ? r : c, t)
    if (op & COUNT) return v.put(slot, Kind.Long, (lastRow - r + 1) * (lastCol - c + 1), t)
    if (op & (ROWS | COLUMNS)) return v.put(slot, Kind.Long, op & ROWS ? lastRow - r + 1 : lastCol - c + 1, t)
    if (op & READ) {
      const single = lastRow === r && lastCol === c
      if (op & TRANSFER) this.setTarget(slot, sheet, r, c, lastRow, lastCol, t)
      else if (!single) s.fail('Unsupported', 'array read', t)
      // Read one cell now. A larger source is read at its transfer, after
      // the target's arguments, so record the writes its value depends on.
      if (single) this.read(sheet, r, c, op, slot, t, visible)
      else v.put(slot, Kind.Long, this.revision, t)
      return
    }
    // Only the direct write of a visible iterator can carry a negative
    // endpoint. The destination remains one cell, never a bulk target.
    this.setTarget(slot, sheet, r, c, lastRow, visible ? -this.filterRevision : lastCol, t, !!(op & VALUE2))
    if (op & CLEAR) this.assign(slot, -1, t)
    else if (!(op & WRITE)) v.put(slot, Kind.Missing, 0, t) // a step has no scalar value
  }
  private lookupCell(sheet: number, row: number, col: number, width: number, index: number, text: boolean, t: number) {
    const { s, v } = this
    const hit = this.locate(cellKey(sheet, row + Math.floor(index / width), col + index % width), t)
    if (this.flags[hit] === 3) s.fail('Unsupported', 'unavailable cell', t)
    if (this.formats[hit] & DATE_CELL) s.fail('Unsupported', 'lookup date', t)
    if (!text) return v.number(FIRST + hit, t)
    return v.type[FIRST + hit] === Kind.String ? v.text(FIRST + hit, t) : s.fail('Unsupported', 'lookup text', t)
  }

  private selectValue(op: number, argc: number, slot: number, t: number) {
    const { s, v, target } = this
    const rectangle = (at: number, text = false) => {
      if (v.type[at] !== Kind.Missing) s.fail('Protection', 'range argument', t)
      const pos = at * 5
      const sheet = target[pos], row = target[pos + 1], col = target[pos + 2]
      this.unfiltered(sheet, t)
      const height = target[pos + 3] - row + 1, width = target[pos + 4] - col + 1
      return { height, width, read: (i: number) => this.lookupCell(sheet, row, col, width, i, text, t) }
    }
    let result: number
    if (op === INDEX) {
      const data = rectangle(slot)
      result = indexValue(s, t, data.height, data.width, v.number(slot + 1, t),
        argc === 3 ? v.number(slot + 2, t) : undefined, data.read)
    } else {
      const key = v.type[slot] === Kind.String ? v.text(slot, t) : v.number(slot, t)
      const keys = rectangle(slot + 1, typeof key === 'string'), output = rectangle(slot + 2)
      checkVectors(s, t, keys.height, keys.width, output.height, output.width)
      result = xlookup(s, t, key, keys.height * keys.width, keys.read, output.read,
        argc === 4 ? v.number(slot + 3, t) : undefined)
    }
    v.put(slot, (result | 0) === result ? Kind.Long : Kind.Double, result, t)
  }

  // Each operand has its own slot. A range left only its rectangle there, so
  // the cells are read now, after every argument has been evaluated.
  private aggregate(id: number, slot: number, t: number, op: number) {
    const { s, v, target } = this, packed = this.dest[id]
    const subtotal = op === SUBTOTAL ? subtotalKind(packed >> ARGC_BITS) : undefined
    const kind = aggregateKinds[packed >> ARGC_BITS], argc = packed & ((1 << ARGC_BITS) - 1)
    const filtered = op === SUBTOTAL && this.filter[0] === target[slot * 5] + 1
    // A bound range has no scalar value, so anything else here has no target.
    for (let arg = 0; arg < argc; arg++) {
      if (op === AGGREGATE && !aggregateRange(kind, arg)) continue
      if (v.type[slot + arg] !== Kind.Missing) s.fail('Protection', 'range argument', t)
      // A later argument can call a helper that filtered this sheet.
      if (!filtered) this.unfiltered(target[(slot + arg) * 5], t)
    }
    const cols = (arg: number) => target[(slot + arg) * 5 + 4] - target[(slot + arg) * 5 + 2] + 1
    const rows = (arg: number) => target[(slot + arg) * 5 + 3] - target[(slot + arg) * 5 + 1] + 1
    const cell = (arg: number, index: number) => {
      const at = (slot + arg) * 5, width = cols(arg)
      const hit = this.locate(cellKey(target[at], target[at + 1] + Math.floor(index / width), target[at + 2] + index % width), t)
      if (this.flags[hit] === 3) s.fail('Unsupported', 'unavailable cell', t)
      // A protected cell could itself be a nested subtotal. Its cached
      // number does not establish that it belongs in the calculation.
      if (subtotal && this.flags[hit] === 2) s.fail('Unsupported', 'subtotal input', t)
      if (this.formats[hit] & DATE_CELL)
        s.fail('Unsupported', op === SUMMARY || subtotal ? 'summary date' : op === PRODUCT ? 'product date' : 'aggregate type', t)
      return FIRST + hit
    }
    if (op === SUMMARY || subtotal) {
      // A single visibility mask must cover every reference. Verify
      // both ends of every rectangle before reading even the first one.
      if (subtotal) for (let i = 0; i < argc; i++) {
        const at = (slot + i) * 5
        if (target[at] !== target[slot * 5] || (filtered &&
            (target[at + 1] !== this.filter[1] + 2 || target[at + 3] !== this.filter[3] + 1 ||
             target[at + 2] < this.filter[2] + 1 || target[at + 4] > this.filter[4] + 1)))
          s.fail('Unsupported', 'subtotal range', t)
      }
      const result = summarize(s, t, subtotal ?? summaryKinds[packed >> ARGC_BITS], argc, rows, cols, (i, j) => {
        if (filtered && this.hidden(this.filter[1] + 2 + Math.floor(j / cols(i)))) return undefined
        const at = cell(i, j), type = v.type[at]
        // Excel may coerce a newly entered string to a number or formula.
        // Only saved text is eligible, even when counting nonblank cells.
        if (type === Kind.String && !this.textRow[at - FIRST])
          s.fail('Unsupported', 'summary text', t)
        if (type === Kind.Empty) return undefined
        if (type === Kind.String || type === Kind.Boolean) return subtotal === 'counta' ? 1 : undefined
        return v.number(at, t)
      })
      return v.put(slot, Kind.Double, result, t)
    }
    if (op === PRODUCT)
      return v.put(slot, Kind.Double, sumProduct(s, t, argc, rows, cols, (i, j) => v.number(cell(i, j), t)), t)
    const read = (i: number, j: number) => this.plain(cell(i, j), 'aggregate type', t)
    const result = aggregate(s, t, kind, argc, rows, cols, arg => this.plain(slot + arg, 'aggregate criterion', t), read)
    v.put(slot, (result | 0) === result ? Kind.Long : Kind.Double, result, t)
  }
  // Text or an ordinary number. Blank, Boolean, Date and Currency are neither.
  private plain(slot: number, feature: string, t: number) {
    const { s, v } = this
    if (v.type[slot] === Kind.String) return v.text(slot, t)
    if (v.type[slot] !== Kind.Long && v.type[slot] !== Kind.Double) s.fail('Unsupported', feature, t)
    return v.value[slot]
  }
  // Excel can grow a table when a macro writes just below or to the right of
  // it. Refuse the table after such a write instead of using its old size.
  private checkEdges(at: number, t: number) {
    const { fields } = this.tables
    const sheet = fields[at], r = fields[at + 1], c = fields[at + 2], lastRow = fields[at + 3], lastCol = fields[at + 4]
    for (let i = fields[at + 5]; i < this.changes; i++) {
      this.s.spend(t)
      const key = this.keys[this.dirty[i]], cell = Math.floor(key / COLS_MAX)
      const row = cell % ROWS_MAX + 1, col = key % COLS_MAX + 1
      if (Math.floor(cell / ROWS_MAX) === sheet && ((row === lastRow + 1 && col >= c && col <= lastCol) ||
          (col === lastCol + 1 && row >= r && row <= lastRow))) this.s.fail('Unsupported', 'table size', t)
    }
    fields[at + 5] = this.changes
  }
  private region(sheet: number, row: number, col: number, t: number) {
    const { rect } = this
    if (!this.filled(sheet, row, col, t)) this.s.fail('Unsupported', 'region anchor', t)
    rect.set([row, col, row, col])
    growRegion(rect, this.spans, ROWS_MAX, COLS_MAX, (r, c) => this.filled(sheet, r, c, t), () => {
      if ((rect[2] - rect[0] + 1) * (rect[3] - rect[1] + 1) > REGION_MAX_CELLS) this.s.fail('Limit', 'region cells', t)
    })
    return rect
  }
  // Formulas count even when their value is empty text.
  private filled(sheet: number, row: number, col: number, t: number) {
    this.s.spend(t)
    const id = this.locate(cellKey(sheet, row, col), t), state = this.flags[id], slot = FIRST + id
    if (state === 3) this.s.fail('Unsupported', 'unavailable cell', t)
    if (state === 2) return true
    // Excel leaves a cell blank when a macro writes empty text to it, but
    // here that write is kept as text.
    if (state && this.v.type[slot] === Kind.String && !this.v.text(slot, t)) this.s.fail('Unsupported', 'blank text', t)
    return !!state && this.v.type[slot] !== Kind.Empty
  }
  // The first occupied position after from on one row or column, or zero.
  // Walk a short used span. Visit every materialized cell when that is less.
  private nearest(sheet: number, line: number, from: number, vertical: boolean, step: number, filled: (at: number) => boolean, t: number) {
    const at = sheet * 4 + (vertical ? 0 : 1), low = this.extents[at], high = this.extents[at + 2]
    if (!low) return 0
    const first = step > 0 ? Math.max(from + 1, low) : Math.min(from - 1, high)
    const span = (step > 0 ? high - first : first - low) + 1
    if (span <= this.materialized) {
      for (let i = 0; i < span; i++) if (filled(first + i * step)) return first + i * step
      return 0
    }
    let best = 0
    for (let i = 0; i < this.materialized; i++) {
      this.s.spend(t)
      const id = this.cells[i], key = this.keys[id], cell = Math.floor(key / COLS_MAX)
      const row = cell % ROWS_MAX + 1, col = key % COLS_MAX + 1, position = vertical ? row : col
      if (Math.floor(cell / ROWS_MAX) !== sheet || (vertical ? col : row) !== line || (position - first) * step < 0 ||
          (best && (position - best) * step >= 0)) continue
      // Keep a cell without a usable value, so that filled refuses it below.
      if (this.v.type[FIRST + id] !== Kind.Empty || this.flags[id] === 2 || this.flags[id] === 3) best = position
    }
    return best && filled(best) ? best : 0
  }
  // Find compares displayed text. A number, date or Boolean is displayed in
  // a format unknown here, so it could match and cannot be passed over.
  private equals(sheet: number, row: number, col: number, what: string, matchCase: boolean, t: number) {
    const { s, v } = this
    s.spend(t)
    const id = this.locate(cellKey(sheet, row, col), t), slot = FIRST + id
    if (this.flags[id] === 3) s.fail('Unsupported', 'unavailable cell', t)
    if (!this.flags[id] || v.type[slot] === Kind.Empty) return false
    if (v.type[slot] !== Kind.String) s.fail('Unsupported', 'search value', t)
    if (this.formats[id] & FORMATTED_TEXT) s.fail('Unsupported', 'search format', t)
    const text = v.text(slot, t)
    s.spend(t, Math.ceil(text.length / 16))
    return matches(text, what, matchCase) ?? s.fail('Unsupported', 'search value', t)
  }
  // General sheet access remains disabled until ShowAllData.
  private unfiltered(sheet: number, t: number) {
    if (this.filter[0] === sheet + 1) this.s.fail('Unsupported', 'filtered sheet', t)
  }
  private hidden(row: number) {
    // Row numbers here are one-based. The wire rectangle is zero-based,
    // and exclusions start one row below its header.
    const firstData = this.filter[1] + 2
    return row >= firstData && row <= this.filter[3] + 1 && this.exclusions[row - firstData] !== 0
  }
  private checkCell(sheet: number, row: number, visible: boolean, t: number) {
    if (!visible) return this.unfiltered(sheet, t)
    if (this.filter[0] !== sheet + 1 || this.hidden(row)) this.s.fail('Unsupported', 'filtered sheet', t)
  }
  // Validate the resolved rectangle after every argument has run. A saved
  // range may have lost its table origin, or a helper may have grown it.
  private rows(slot: number, t: number, mode: 'filter' | 'sortWithHeader' | 'sortBody') {
    const { s, v, target } = this, at = slot * 5
    if (v.type[slot] !== Kind.Missing) s.fail('Protection', 'range argument', t)
    const sheet = target[at], r = target[at + 1], c = target[at + 2], lastRow = target[at + 3], lastCol = target[at + 4]
    if (mode !== 'filter') this.unfiltered(sheet, t)
    const scope = this.rowScope[sheet], width = lastCol - c + 1
    if (scope < 0) s.fail('Unsupported', 'sheet layout', t)
    if (mode === 'filter' ? !filterFits(lastRow - r, width, scope > 0) : (lastRow - r + 1) * width > SORT_MAX_CELLS)
      s.fail('Limit', 'range elements', t)
    if (scope > 0) {
      const { fields } = this.tables, table = scope - 1
      this.checkEdges(table, t)
      if (r !== fields[table + 1] + (mode === 'sortBody' ? 1 : 0) || c !== fields[table + 2] ||
          lastRow !== fields[table + 3] || lastCol !== fields[table + 4]) s.fail('Unsupported', 'table rows', t)
    } else this.tables.checkPlain(sheet, r, c, lastRow, lastCol, t)
    return { sheet, r, c, lastRow, lastCol, table: scope > 0 }
  }
  // The format a write to this cell keeps. A new cell takes the default.
  private moving(id: number) {
    return (this.flags[id] ? this.formats[id] : this.defaultFormat) & MOVING
  }
  // Check every cell before the first write, so a refusal changes nothing.
  private sort(options: number, slot: number, t: number) {
    const { s, v, order, sortKeys } = this
    const { sheet, r, c, lastRow, lastCol, table } = this.rows(slot, t, options & HAS_HEADER ? 'sortWithHeader' : 'sortBody')
    const first = r + (options & HAS_HEADER ? 1 : 0), count = lastRow - first + 1
    const keys = options >> KEY_COUNT_SHIFT
    const keyCol = (k: number) => this.target[(slot + 1 + k) * 5 + 2]
    for (let k = 0; k < keys; k++) {
      const key = (slot + 1 + k) * 5, col = keyCol(k)
      if (v.type[slot + 1 + k] !== Kind.Missing) s.fail('Protection', 'range argument', t)
      const row = this.target[key + 1], endRow = this.target[key + 3]
      const bodyColumn = table && row === first && endRow === lastRow
      if (this.target[key] !== sheet || (endRow !== row && !bodyColumn) || this.target[key + 4] !== col ||
          row < r || row > lastRow || col < c || col > lastCol) s.fail('Unsupported', 'sort key', t)
      for (let j = 0; j < k; j++) if (keyCol(j) === col) s.fail('Unsupported', 'sort key', t)
    }
    // Excel widens a single cell to the region around it.
    if (lastRow === r && lastCol === c) s.fail('Unsupported', 'sort range', t)
    for (let i = 0; i < count; i++) {
      for (let col = c; col <= lastCol; col++) {
        s.spend(t)
        const id = this.locate(cellKey(sheet, first + i, col), t)
        if (this.flags[id] === 3) s.fail('Unsupported', 'unavailable cell', t)
        if (this.flags[id] === 2) s.fail('Protection', 'read-only cell', t)
        if (this.formats[id] & SORT_UNSAFE) s.fail('Unsupported', 'sort cell', t)
        // A format moves with its row in Excel. A write here leaves it behind.
        if (this.moving(id) !== this.moving(this.locate(cellKey(sheet, first, col), t))) s.fail('Unsupported', 'sort format', t)
      }
      // Distinct key columns guarantee count * keys <= SORT_MAX_CELLS.
      for (let k = 0; k < keys; k++) {
        const id = this.locate(cellKey(sheet, first + i, keyCol(k)), t), cell = FIRST + id
        if (v.type[cell] === Kind.String) {
          // Excel may have read text entered by a macro as a number.
          if (!this.textRow[id]) s.fail('Unsupported', 'sort key text', t)
          if (!sortText(v.text(cell, t))) s.fail('Unsupported', 'sort key text', t)
        } else if (v.type[cell] !== Kind.Empty && v.type[cell] !== Kind.Long && v.type[cell] !== Kind.Double)
          s.fail('Unsupported', 'sort key type', t)
        sortKeys[i * keys + k] = cell
      }
      order[i] = i
    }
    const kind = (cell: number) => v.type[cell] === Kind.Empty ? BLANK_KEY : v.type[cell] === Kind.String ? TEXT_KEY : NUMBER_KEY
    const text = (cell: number) => v.type[cell] === Kind.String ? v.text(cell, t) : ''
    stableSort(order, this.merged, count, (b, a) => {
      for (let k = 0; k < keys; k++) {
        s.spend(t)
        const x = sortKeys[b * keys + k], y = sortKeys[a * keys + k]
        const result = compareKey(!!(options & (1 << k)), kind(x), v.value[x], text(x), kind(y), v.value[y], text(y))
        if (result) return result < 0
      }
      return false
    })
    // A blank that replaces a blank is not a write.
    const moves = (to: number, from: number, col: number) =>
      v.type[FIRST + to] !== Kind.Empty || v.type[FIRST + this.locate(cellKey(sheet, first + from, col), t)] !== Kind.Empty
    let writes = 0
    for (let i = 0; i < count; i++) {
      if (order[i] === i) continue
      for (let col = c; col <= lastCol; col++) {
        s.spend(t)
        const to = this.locate(cellKey(sheet, first + i, col), t)
        if (this.flags[to] !== 4 && moves(to, order[i], col)) writes++
      }
    }
    if (this.changes + writes > this.dirty.length) s.fail('Limit', 'writes', t)
    // Rows move one column at a time through the two operand slots, which
    // hold nothing else now. Cells store worksheet values, so a copy is exact.
    const scratch = slot, saved = slot + 1
    const cell = (row: number, col: number) => FIRST + this.locate(cellKey(sheet, first + row, col), t)
    let savedTextRow = 0
    const put = (to: number, col: number, from: number) => {
      s.spend(t)
      if (v.type[from] === Kind.Empty && v.type[cell(to, col)] === Kind.Empty) return
      if (v.type[from] === Kind.Empty) return this.write(sheet, first + to, col, -1, t)
      v.copy(scratch, from, t)
      const origin = from === saved ? savedTextRow : this.textRow[from - FIRST]
      this.write(sheet, first + to, col, scratch, t, false, origin)
    }
    for (let col = c; col <= lastCol; col++) {
      // applyOrder leaves the identity, so each column starts from the merge buffer.
      this.merged.set(order.subarray(0, count))
      applyOrder(this.merged, count,
        row => {
          const source = cell(row, col)
          savedTextRow = this.textRow[source - FIRST]
          v.copy(saved, source, t)
        },
        (to, from) => put(to, col, cell(from, col)),
        to => put(to, col, saved))
    }
    v.put(slot, Kind.Missing, 0, t)
    v.put(slot + 1, Kind.Missing, 0, t)
  }
  // The first row stays. Fields combine by AND. Each field keeps the
  // result of its last evaluation, even if a visible cell is later edited.
  private hideRows(operator: number, slot: number, t: number) {
    const { s, v, filter } = this
    const { sheet, r, c, lastRow, lastCol } = this.rows(slot, t, 'filter')
    if (filter[0] && (filter[0] !== sheet + 1 || filter[1] !== r - 1 || filter[2] !== c - 1 ||
        filter[3] !== lastRow - 1 || filter[4] !== lastCol - 1)) s.fail('Unsupported', 'second filter', t)
    if (lastRow === r) s.fail('Unsupported', 'filter range', t)
    const field = v.type[slot + 1] === Kind.Long ? v.value[slot + 1] : 0
    if (field < 1 || field > lastCol - c + 1) s.fail('Unsupported', 'filter field', t)
    const criterion = (wanted: number) => {
      const type = v.type[wanted]
      const input = type === Kind.Long || type === Kind.Double ? v.value[wanted] :
        type === Kind.String ? v.text(wanted, t) : ''
      return filterCriterion(input) ?? s.fail('Unsupported', 'filter criterion', t)
    }
    const first = criterion(slot + 2), second = operator ? criterion(slot + 3) : undefined
    const numeric = typeof first.value === 'number' || typeof second?.value === 'number'
    const presenceOnly = first.value === null && (!second || second.value === null)
    const height = lastRow - r
    if (!filter[0]) {
      const cells = height * (lastCol - c + 1)
      s.spend(t, cells + height)
      this.excluded.fill(0, 0, cells)
      this.exclusions.fill(0, 0, height)
    }
    let hidden = 0
    for (let row = r + 1; row <= lastRow; row++) {
      s.spend(t, operator ? 2 : 1)
      const id = this.locate(cellKey(sheet, row, c + field - 1), t), cell = FIRST + id, type = v.type[cell]
      if (this.flags[id] === 3) s.fail('Unsupported', 'unavailable cell', t)
      // Excel compares what a cell displays, which only a plain cell shows as stored.
      if (this.formats[id] & (SORT_UNSAFE | MOVING)) s.fail('Unsupported', 'filter format', t)
      let value: string | number | boolean | null = null
      if (type === Kind.String) {
        const text = v.text(cell, t)
        s.spend(t, Math.ceil(text.length / 16))
        // A presence test needs no collation. Numeric filters never
        // coerce a label, even if the other criterion already matches.
        if (text.length) {
          if (numeric || (!presenceOnly && !/^[ -~]*$/.test(text))) s.fail('Unsupported', 'filter value', t)
          value = presenceOnly ? text : text.toLowerCase()
        }
      } else if (type === Kind.Long || type === Kind.Double) value = v.value[cell]
      else if (type === Kind.Boolean && presenceOnly) value = !!v.value[cell]
      else if (type !== Kind.Empty) s.fail('Unsupported', 'filter value', t)
      const hit = filterMatches(first, value)
      const shown = !second ? hit : operator === FILTER_AND ? hit && filterMatches(second, value) :
        hit || filterMatches(second, value)
      const i = row - r - 1, at = (field - 1) * height + i
      this.exclusions[i] += Number(!shown) - this.excluded[at]
      this.excluded[at] = Number(!shown)
      if (this.exclusions[i]) filter[6 + hidden++] = row - 1
    }
    filter.set([sheet + 1, r - 1, c - 1, lastRow - 1, lastCol - 1, hidden])
    this.filterRevision++
  }
  private setTarget(slot: number, sheet: number, r: number, c: number, lastRow: number, lastCol: number, t: number, value2 = false) {
    if (slot < 0 || slot >= TARGET_SLOTS) this.s.fail('Limit', 'target slots', t)
    this.target.set([sheet, r, c, lastRow, lastCol], slot * 5)
    this.value2[slot] = Number(value2)
  }
  private read(sheet: number, row: number, col: number, op: number, slot: number, t: number, visible = false) {
    this.checkCell(sheet, row, visible, t)
    const v = this.v, hit = this.locate(cellKey(sheet, row, col), t)
    if (this.flags[hit] === 3) this.s.fail('Unsupported', 'unavailable cell', t)
    // Match numeric entry arguments. Classify on read so saved cells and
    // values written earlier in this run have identical worksheet semantics.
    const source = FIRST + hit
    if ((this.formats[hit] & DATE_CELL) && !(op & VALUE2) && (v.type[source] === Kind.Double || v.type[source] === Kind.Long))
      return v.put(slot, Kind.Date, v.worksheetDate(v.number(source, t), t), t)
    if ((this.formats[hit] & CURRENCY_CELL) && !(op & VALUE2) && (v.type[source] === Kind.Double || v.type[source] === Kind.Long))
      return v.put(slot, Kind.Currency, v.number(source, t), t)
    if (v.type[source] === Kind.Double && (v.value[source] | 0) === v.value[source])
      return v.put(slot, Kind.Long, v.value[source], t)
    return v.copy(slot, source, t)
  }

  private checkCursor(start: number, base: number, t: number) {
    const at = this.slotOf(base, EACH_OFFSET, start, t) * 5
    if (this.target[at + 4] !== this.filterRevision || this.target[at] + 1 !== this.filter[0])
      this.s.fail('Unsupported', 'filter changed', t)
  }
  advance(start: number, base: number, index: number): boolean {
    const t = this.s.token[start]
    const rectSlot = this.slotOf(base, EACH_OFFSET, start, t) * 5
    const sheet = this.target[rectSlot], r = this.target[rectSlot + 1], c = this.target[rectSlot + 2]
    const lastRow = this.target[rectSlot + 3], lastCol = this.target[rectSlot + 4]
    const cellSlot = this.slotOf(base, CAPTURE_OFFSET, start, t)
    if (this.receiver[start] === RECEIVER_VISIBLE) {
      this.checkCursor(start, base, t)
      // Resume after the preceding visible row. Never scan a gap twice.
      const next = index ? this.target[cellSlot * 5 + 1] + 1 : r
      for (let row = next; row <= lastRow; row++) {
        this.s.spend(t)
        if (this.hidden(row)) continue
        this.target.set([sheet, row, c, row, c], cellSlot * 5)
        return true
      }
      if (!index) this.s.fail('Unsupported', 'no visible cells', t)
      return false
    }
    const rows = lastRow - r + 1, cols = lastCol - c + 1
    if (rows < 1 || cols < 1 || !Number.isInteger(index) || index < 0 || index >= rows * cols) return false
    this.unfiltered(sheet, t)
    this.s.spend(t)
    const row = r + Math.floor(index / cols)
    const col = c + (index % cols)
    this.target.set([sheet, row, col, row, col], cellSlot * 5)
    return true
  }

  assign(target: number, slot: number, t: number) {
    const [sheet, r, c, lastRow, lastCol] = this.target.subarray(target * 5, target * 5 + 5)
    if (lastCol < 0) {
      if (-lastCol !== this.filterRevision || sheet + 1 !== this.filter[0]) this.s.fail('Unsupported', 'filter changed', t)
      this.s.spend(t)
      return this.write(sheet, r, c, slot, t, true, 0, !!this.value2[target])
    }
    this.s.spend(t, (lastRow - r + 1) * (lastCol - c + 1))
    for (let row = r; row <= lastRow; row++) for (let col = c; col <= lastCol; col++)
      this.write(sheet, row, col, slot, t, false, 0, !!this.value2[target])
  }
  // Converts a Date in the source slot in place. Transfers must pass a
  // scratch copy. A Currency stays, because one assignment can store it in
  // several cells.
  private write(sheet: number, row: number, col: number, slot: number, t: number, visible = false, textRow = 0, value2 = false) {
    this.checkCell(sheet, row, visible, t)
    const id = this.locate(cellKey(sheet, row, col), t)
    if (this.flags[id] === 2 || this.flags[id] === 3) this.s.fail('Protection', 'read-only cell', t)
    // Store worksheet numbers so Value and Value2 can read the same write.
    if (slot >= 0 && this.v.type[slot] === Kind.Date)
      this.v.put(slot, Kind.Double, this.v.worksheetNumber(slot, t), t)
    // Through Value, Excel stores a Currency rounded to cents whatever the
    // cell's format, and gives a General cell its default currency format.
    // Value2 stores all four decimals and leaves the format alone.
    const money = slot >= 0 && this.v.type[slot] === Kind.Currency
    const amount = money ? this.v.cellMoney(slot, t, value2) : 0
    const format = this.flags[id] ? this.formats[id] : this.defaultFormat
    if ((format & DATE_CELL) && slot >= 0 && (money || this.v.type[slot] === Kind.Double || this.v.type[slot] === Kind.Long))
      this.v.worksheetDate(money ? amount : this.v.number(slot, t), t)
    if (this.flags[id] !== 4) {
      if (this.changes >= this.dirty.length) this.s.fail('Limit', 'writes', t)
      if (!this.flags[id]) {
        this.formats[id] = this.defaultFormat
        this.cells[this.materialized++] = id
      }
      this.dirty[this.changes++] = id
      this.flags[id] = 4
    }
    // The cell is no longer plain, so a later sort or filter refuses it,
    // as it will when the next run sees the format in the snapshot.
    if (money && !value2 && !(format & (NUMBER_FORMAT | MOVING)))
      this.formats[id] |= CURRENCY_CELL | NUMBER_FORMAT | SORT_UNSAFE | CURRENCY_ADDED
    this.revision++
    this.textRow[id] = textRow
    if (slot < 0) this.v.put(FIRST + id, Kind.Empty, 0, t)
    else if (money) this.v.put(FIRST + id, Kind.Double, amount, t)
    else this.v.copy(FIRST + id, slot, t)
    // Count every materialized cell, just as the next run does when the
    // host encodes the combined overlay. Clearing cannot shrink this box.
    this.extend(sheet, row, col)
  }

  // Array elements are contiguous with the row varying fastest.
  load(target: number, op: number, t: number, allocate: (rows: number, cols: number) => number) {
    const [sheet, r, c, lastRow, lastCol] = this.target.subarray(target * 5, target * 5 + 5)
    const rows = lastRow - r + 1, cols = lastCol - c + 1
    // One cell yields a scalar, which VBA cannot assign to an array.
    if (rows === 1 && cols === 1) this.s.fail('Runtime', 'array shape', t)
    const start = allocate(rows, cols)
    for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
      this.s.spend(t)
      this.read(sheet, r + row, c + col, op, start + row + col * rows, t)
    }
  }
  store(target: number, start: number, rows: number, cols: number, scratch: number, t: number) {
    const [sheet, r, c, lastRow, lastCol] = this.target.subarray(target * 5, target * 5 + 5)
    if (lastRow - r + 1 !== rows || lastCol - c + 1 !== cols) this.s.fail('Runtime', 'array shape', t)
    for (let row = 0; row < rows; row++) for (let col = 0; col < cols; col++) {
      this.s.spend(t)
      this.v.copy(scratch, start + row + col * rows, t)
      this.write(sheet, r + row, c + col, scratch, t, false, 0, !!this.value2[target])
    }
  }
  copy(target: number, source: number, op: number, t: number) {
    const [from, r, c, lastRow, lastCol] = this.target.subarray(source * 5, source * 5 + 5)
    if (lastRow === r && lastCol === c) return this.assign(target, source, t)
    const [sheet, toRow, toCol, toLastRow, toLastCol] = this.target.subarray(target * 5, target * 5 + 5)
    const rows = lastRow - r + 1, cols = lastCol - c + 1, cells = rows * cols
    if (toLastRow - toRow + 1 !== rows || toLastCol - toCol + 1 !== cols) this.s.fail('Runtime', 'array shape', t)
    if (cells > TRANSFER_MAX_CELLS) this.s.fail('Limit', 'range elements', t)
    // Excel reads the source before it evaluates the target. A helper in the
    // target's arguments has since written cells, so that value is gone.
    if (this.v.value[source] !== this.revision) this.s.fail('Unsupported', 'range source changed', t)
    // Walk away from the shift, as memmove does, so every overlapping cell
    // is read before it is overwritten. The source value slot is scratch.
    const backward = sheet === from && (toRow > r || (toRow === r && toCol > c))
    for (let i = 0; i < cells; i++) {
      this.s.spend(t, 2)
      const at = backward ? cells - 1 - i : i, row = Math.floor(at / cols), col = at % cols
      this.read(from, r + row, c + col, op, source, t)
      this.write(sheet, toRow + row, toCol + col, source, t, false, 0, !!this.value2[target])
    }
  }
  publish(out: Wire) {
    out.write(this.changes)
    for (let i = 0; i < this.changes; i++) {
      const id = this.dirty[i], key = this.keys[id], slot = FIRST + id
      if (this.formats[id] & CURRENCY_ADDED) out.write(CURRENCY_FORMAT)
      if (this.textRow[id]) {
        out.write(MOVED_TEXT)
        out.write(this.textRow[id] - 1)
      }
      out.write(Math.floor(key / COLS_MAX / ROWS_MAX))
      out.write(Math.floor(key / COLS_MAX) % ROWS_MAX)
      out.write(key % COLS_MAX)
      const value: Value = this.v.type[slot] === Kind.Empty ? null :
        this.v.type[slot] === Kind.String ? this.v.text(slot, 0) :
        this.v.type[slot] === Kind.Boolean ? !!this.v.value[slot] : this.v.value[slot]
      out.scalar(value)
    }
    // Present only after an AutoFilter, so every other reply is unchanged.
    if (!this.filter[0]) return
    out.write(1)
    out.write(this.filter[0] - 1)
    for (let i = 1; i < 6 + this.filter[5]; i++) out.write(this.filter[i])
  }
}
