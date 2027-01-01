import { isDateFormat } from '../../charts/dates'
import { isDateNumberStyle } from '../dateNumberFormat'
import { isClockSensitive } from '../view/values'
import { FUNCTIONS } from '../formula/functions'
import { columnToLetters, isValidCoordinate, lettersToColumn } from '../view/coordinates'
import type { XlsxCell, XlsxDocument, XlsxRow } from '../types'
import type { StaticTable } from './tables'
import type { CalculatedColumn } from './calculatedColumn'
import { batchTargets, formulaMagnitude, planChain } from './chain'
import { recognizesCurrency } from './currencyFormat'
import { regionOf, REGION_TAGS } from '../region'
import { GRID_PICK, type GridPick, validPick, aggregateKinds, chainLimits, filterFits, roundingKinds, summaryKinds, subtotalKind, ChainOp, ROW_OPERATIONS_DISABLED, TABLE_ROWS_ONLY, MOVED_TEXT, SORT_UNSAFE, TABLE_BATCH, TABLES, CURRENCY_CELL, CURRENCY_FORMAT, DATE_CELL, DEFAULT_CURRENCY, DEFAULT_FORMATTED_TEXT, DEFAULT_NUMBER_FORMAT, FORMATTED_TEXT, NUMBER_FORMAT, WRITTEN_TEXT, validDateSerial, type Value, type Wire } from '../../worker/vba/wire'
import { allowsRowOperations, allowsTableOperations, admittedTables, admittedRanges, admittedSheetNames, eligible, supportsChainPrecision } from './admission'

export interface Address { sheet: number; row: number; col: number }
// currency: a Currency written through Value gave this General cell Excel's
// default currency format. It stays for every later value of the cell.
interface Change extends Address { value: Value; movedText?: true; currency?: true }
// What Excel for Mac 16.118 reports as the cell's NumberFormat afterwards
// (validation V58). It shows 100 as "$100.00 " and -7 as "($7.00)".
export const WRITTEN_CURRENCY_FORMAT = '$#,##0.00_);($#,##0.00)'
// The format follows the region: Excel for Windows under Taiwan reports
// `$#,##0.00;-$#,##0.00` (docs/validation/xlsx-region.md). US when the region is unset.
export const writtenCurrencyFormat = (locale: string | undefined): string => regionOf(locale)?.writtenCurrency ?? WRITTEN_CURRENCY_FORMAT
const general = (style: XlsxCell['style']) => !style?.numFmtId && !style?.formatCode
export type Overlay = ReadonlyMap<string, Change>
export interface ProcedureChoice { index: number; name: string; fn: boolean; rangeArgs?: readonly boolean[] }
export interface Invocation { name: string; args: Value[]; cell?: Address }
// Some built-ins supported by the reviewed chain are absent from the
// general formula engine. Never offer those names as direct VBA calls.
const builtin = (id: string) => id === 'SUBTOTAL' || id === 'SUMPRODUCT' || Object.prototype.hasOwnProperty.call(FUNCTIONS, id) ||
  aggregateKinds.some(fn => fn.toUpperCase() === id) || roundingKinds.some(fn => fn.toUpperCase() === id) ||
  summaryKinds.some(fn => fn.toUpperCase() === id)
const key = ({ sheet, row, col }: Address) => [sheet, row, col].join('/')
const size = (value: Value) => typeof value === 'string' ? new TextEncoder().encode(value).length : 8
function requireValid(valid: unknown): asserts valid {
  if (!valid) throw new Error('MacroProtectionError')
}
function budget(valid: boolean) {
  if (!valid) throw new Error('MacroLimitError')
}

// Any section can hold a date format. A built-in date ID counts even when the
// workbook gives it another code. The parser caps a code at 255 units.
const dated = (style: XlsxCell['style']) => !!style && (isDateNumberStyle({ numFmtId: style.numFmtId }) ||
  isDateFormat(style.formatCode, 'all'))
// Find compares displayed text. Withhold custom formats that can hide or
// decorate text, even if a particular section might leave it unchanged.
// The format a macro's Currency write gives a cell quotes its symbol in most
// regions ("£"#,##0.00), which the saved-format recogniser reads as text, so
// those generated codes are recognised by name.
const WRITTEN_CURRENCY_CODES = new Set(REGION_TAGS.map(tag => regionOf(tag)?.writtenCurrency))
export const currencyFormat = (style: XlsxCell['style']) => !!style &&
  (recognizesCurrency(style.numFmtId, style.formatCode) || (style.numFmtId === 7 && WRITTEN_CURRENCY_CODES.has(style.formatCode)))
function textFormat(style: XlsxCell['style']) {
  if (!style) return false
  const code = style.formatCode
  // Built-in accounting formats can pad text without an authored code.
  if (code === undefined) return (style.numFmtId >= 41 && style.numFmtId <= 44) || style.numFmtId >= 164
  // A fourth section can hide text even without @. Counting quoted or
  // escaped separators too is conservative. Codes are capped at 255 units.
  return code !== '@' && (code.includes('@') || code.split(';').length >= 4)
}
// Year, month and day tokens with plain separators, in a Gregorian English
// locale. Every other date, time or calendar format is refused.
const wholeDay = (style: XlsxCell['style']) => {
  const code = style?.formatCode
  if (code === undefined) return !!style && style.numFmtId >= 14 && style.numFmtId <= 17
  return /[ymd]/i.test(code) && /^(?:\[\$-(?:409|809|en-US|en-GB)\])?(?:[ymd]|\\?[ ,./-])+(?:;@)?$/i.test(code) && !/y{5}|m{6}|d{5}/i.test(code)
}

// Constructed once per immutable document. A first release conservatively
// refuses workbooks with any inaccessible sheets, merges or oversized inputs.
export class WorkbookSnapshot {
  private readonly filters = new WeakMap<Overlay, {
    sheet: number; top: number; left: number; bottom: number; right: number; hidden: readonly number[]
    before: Overlay
  }>()
  filter(overlay: Overlay) {
    const f = this.filters.get(overlay)
    return f && { sheet: f.sheet, hidden: f.hidden }
  }
  // Keep the procedure edits but drop all results that depended on this
  // visibility snapshot. Never publish a filtered total as an all-rows total.
  clearFilter(overlay: Overlay): Overlay {
    const f = this.filters.get(overlay)
    return f ? new Map(f.before) : overlay
  }
  // Tie permission to the original sheet inventory and a still-current,
  // privately verified table. Never infer permission from a client's table name.
  private rowPolicy(sheet: number, current: ReturnType<typeof admittedTables>) {
    const fallback = this.doc.cellStyles?.[0], ws = this.doc.sheets[sheet]
    if (!ws || fallback?.numFmtId || fallback?.formatCode) return ROW_OPERATIONS_DISABLED
    if (allowsRowOperations(ws)) return 0
    if (allowsTableOperations(ws) && current.some(table => table.first.sheet === sheet)) return TABLE_ROWS_ONLY
    return ROW_OPERATIONS_DISABLED
  }
  private readonly cells = new Map<string, XlsxCell>()
  private readonly dates = new Set<string>()
  private readonly ranges: ReturnType<typeof admittedRanges>
  private readonly tables: ReturnType<typeof admittedTables>
  private readonly calculated = new Map<string, { column: CalculatedColumn; table: StaticTable; label: string }>()
  private readonly headers = new Set<string>()
  readonly date1904: boolean
  constructor(readonly doc: XlsxDocument) {
    // New cells take the default style.
    requireValid(eligible(doc) && !dated(doc.cellStyles?.[0]))
    this.ranges = admittedRanges(doc)
    this.date1904 = doc.semantics?.dateSystem === '1904'
    let bytes = 0, rows = 0
    for (const [sheet, ws] of doc.sheets.entries()) {
      for (const row of ws.rows) {
        budget(++rows <= 10000)
        for (const cell of row.cells) {
          const id = key({ sheet, ...cell })
          requireValid(isValidCoordinate(cell.row, cell.col) && row.index === cell.row && !this.cells.has(id) &&
            !cell.arrayRef && !cell.dynamicArray && !cell.sharedFormula && (!cell.formulaType || cell.formulaType === 'normal'))
          if (dated(cell.style)) {
            requireValid(wholeDay(cell.style))
            this.dates.add(id)
            this.checkDate(id, cell.value)
          }
          budget(this.cells.size < 10000 && (typeof cell.value !== 'string' || cell.value.length <= 32768))
          const length = size(cell.value)
          bytes += length + 20
          budget(length <= 32768 && bytes <= 2097152)
          this.cells.set(id, cell)
        }
      }
    }
    // A header is part of the schema. Never grant table access based on
    // a formula cache, stale metadata or an edited public table descriptor.
    const tables = admittedTables(doc)
    this.tables = tables.every(({ first, columns }) => columns.every((title, i) => {
      const cell = this.cells.get(key({ ...first, col: first.col + i }))
      return cell?.value === title && !cell.valueIsError && cell.formula === undefined
    })) ? tables : []
    for (const table of this.tables) {
      const { name, first, last, columns } = table
      for (const column of table.calculations) {
        const { col, formula, parts } = column
        const text = parts.map(p => typeof p === 'number' ? '[@' + columns[p] + ']' : p).join('')
        const item = { table, column, label: name + '[' + columns[col] + '] = ' + text }
        for (let row = first.row + 1; row <= last.row; row++) {
          const id = key({ sheet: first.sheet, row, col: first.col + col })
          if (this.cells.get(id)?.formula !== formula) {
            this.tables = []
            this.calculated.clear()
            return
          }
          this.calculated.set(id, item)
        }
      }
    }
    for (const { first, columns } of this.tables) {
      for (let i = 0; i < columns.length; i++) this.headers.add(key({ ...first, col: first.col + i }))
    }
  }
  // Match the worker's edge guard across runs. Never infer that an edit
  // adjacent to a table did or did not resize it in Excel.
  private currentTables(overlay: Overlay) {
    if (!overlay.size) return this.tables
    return this.tables.filter(({ first, last }) => {
      for (const [id, { sheet, row, col }] of overlay) {
        // Recalculating an existing formula cannot grow a table.
        if (this.cells.get(id)?.formula !== undefined) continue
        if (first.sheet === sheet && ((row === last.row + 1 && col >= first.col && col <= last.col) ||
            (col === last.col + 1 && row >= first.row && row <= last.row))) return false
      }
      return true
    })
  }
  // A date cell can hold text, a Boolean or nothing. Any number must be a
  // whole day of the workbook's date system.
  private checkDate(id: string, value: Value) {
    requireValid(typeof value !== 'number' || !this.dates.has(id) || validDateSerial(value, this.date1904))
  }
  // Match one direct function call only. This never invokes the formula
  // engine. Only literals or single local scalar cells may enter the worker.
  formula(cell: Address, overlay: Overlay): Invocation | undefined {
    if (this.filter(overlay)) return
    const source = this.cells.get(key(cell))?.formula
    if (!source || source.length > 8192) return
    const match = /^=?([a-z][a-z0-9_]*)\((.*)\)$/i.exec(source)
    if (!match || match[1].length > 255 || builtin(match[1].toUpperCase()) ||
        this.doc.definedNames?.some(n => n.name.toUpperCase() === match[1].toUpperCase())) return
    const args: Value[] = []
    const token = /\s*("(?:[^"]|"")*"|true|false|[+-]?\d+(?:\.\d+)?|\$?[a-z]{1,3}\$?[1-9]\d{0,6})\s*(,|$)/iy
    const input = match[2]
    while (token.lastIndex < input.length) {
      const part = token.exec(input)
      if (!part || args.length >= 64 || (part[2] && token.lastIndex === input.length)) return
      const text = part[1]
      if (text.startsWith('"')) args.push(text.slice(1, -1).replace(/""/g, '"'))
      else if (/^(true|false)$/i.test(text)) args.push(text.toLowerCase() === 'true')
      else if (/^[+\d-]/.test(text)) {
        const magnitude = formulaMagnitude(text.replace(/^[+-]/, ''))
        if (magnitude === undefined) return
        args.push(text[0] === '-' ? -magnitude : magnitude)
      } else {
        const ref = /^\$?([a-z]{1,3})\$?(\d+)$/i.exec(text)
        if (!ref) return
        let col: number
        try { col = lettersToColumn(ref[1]) } catch { return }
        const id = key({ sheet: cell.sheet, row: Number(ref[2]) - 1, col })
        const sourceCell = this.cells.get(id)
        if (sourceCell?.valueIsError || sourceCell?.formula !== undefined) return
        const value = overlay.has(id) ? overlay.get(id)!.value : sourceCell?.value
        if (value == null) return
        args.push(value)
      }
    }
    return { name: match[1], args, cell }
  }

  hasFormula(cell: Address) {
    return this.cells.get(key(cell))?.formula !== undefined
  }

  // Resolve input cells from the current view. Follow formula text even
  // when an older run left a numeric value or the saved cache was an error.
  reviewDependent(target: Address, overlay: Overlay) {
    return this.reviewChain(target, overlay, [], true)
  }

  // All-row review is a separate choice. Never reinterpret a real filter,
  // infer table dimensions from the output formula, or reuse cached results.
  private editedTable(overlay: Overlay) {
    if (!overlay.size || this.filters.has(overlay)) return
    const tables = this.currentTables(overlay)
    let match: StaticTable | undefined
    for (const table of tables) {
      const { first, last, calculations } = table
      if (!calculations.length || this.rowPolicy(first.sheet, tables) !== TABLE_ROWS_ONLY) continue
      for (const change of overlay.values()) {
        if (change.sheet !== first.sheet || change.row <= first.row || change.row > last.row ||
            change.col < first.col || change.col > last.col || this.hasFormula(change)) continue
        if (match) return
        match = table
        break
      }
    }
    return match
  }

  canReviewAllRows(overlay: Overlay) {
    return !!this.editedTable(overlay)
  }

  reviewAllRows(sheet: number, text: string, overlay: Overlay) {
    const table = this.editedTable(overlay)
    if (!table) throw new Error('MacroUnsupportedError (table edit)')
    const [first, ...others] = batchTargets(sheet, text)
    return this.plan(first!, overlay, [], true, others, table)
  }

  reviewBatch(sheet: number, text: string, overlay: Overlay) {
    const [first, ...others] = batchTargets(sheet, text)
    return this.reviewChain(first!, overlay, [], true, others)
  }

  reviewChain(target: Address, overlay: Overlay, choices: readonly ProcedureChoice[], dependent = false,
    additional: readonly Address[] = []) {
    return this.plan(target, overlay, choices, dependent, additional)
  }

  private plan(target: Address, overlay: Overlay, choices: readonly ProcedureChoice[], dependent: boolean,
    additional: readonly Address[], tableSource?: StaticTable) {
    const active = this.filters.get(overlay)
    const filter = tableSource ? {
      sheet: tableSource.first.sheet, top: tableSource.first.row, left: tableSource.first.col,
      bottom: tableSource.last.row, right: tableSource.last.col, hidden: [] as number[], allRows: true,
    } : active
    if (filter) requireValid(dependent && (target.sheet !== filter.sheet || !filter.hidden.includes(target.row)))
    const edited: Address[] = []
    if (!supportsChainPrecision(this.doc)) throw new Error('MacroUnsupportedError (workbook precision)')
    const names = admittedSheetNames(this.doc), tables = this.currentTables(overlay)
    // A table reference bypasses sheet-name lookup, and an entirely
    // hidden column has no disclosed inputs. Verify both identities even then.
    const dashboard = !!filter && filter.sheet !== target.sheet
    if (dashboard && (!names?.[filter.sheet] || !names[target.sheet]))
      throw new Error('MacroUnsupportedError (sheet reference)')
    // Match ASCII case without conflating different Unicode sheet names.
    const fold = (name: string) => name.replace(/[a-z]/g, letter => letter.toUpperCase())
    const sheets = new Map(names?.map((name, i) => [fold(name), i]))
    const { cells, outputs, subtotalInputs = [], externalInputs = [], tableInputs = [] } = planChain(target, cell => {
      const id = key(cell), source = this.cells.get(id), change = overlay.get(id)
      if (!source && !change) return
      const input = dependent && !!change && source?.formula === undefined
      if (input) edited.push(cell)
      if (source?.formula !== undefined && isClockSensitive({ text: source.formula, calcAlways: !!source.ca }, false))
        throw new Error('MacroUnsupportedError (volatile formula)')
      let formula = source?.formula
      const calculation = this.calculated.get(id)
      if (calculation) {
        const { table, column } = calculation
        if (!filter || !tables.includes(table) || cell.sheet !== filter.sheet ||
            cell.col < filter.left || cell.col > filter.right || cell.row <= filter.top ||
            cell.row > filter.bottom || formula !== column.formula || this.dates.has(id))
          throw new Error('MacroUnsupportedError (calculated column)')
        // Resolve only verified same-row columns. The planner follows
        // calculated inputs as formula cells, never as their saved values.
        formula = column.parts.map(part => {
          if (typeof part === 'string') return part
          const col = table.first.col + part
          const field = key({ ...cell, col }), origin = this.cells.get(field)
          if (!this.calculated.has(field) && (origin?.formula !== undefined || origin?.valueIsError ||
              this.dates.has(field) || typeof (overlay.get(field) ?? origin)?.value !== 'number'))
            throw new Error('MacroUnsupportedError (calculated input)')
          return columnToLetters(col) + (cell.row + 1)
        }).join('')
      }
      return {
        value: change ? change.value : source!.value, formula, column: calculation?.column,
        edited: input, error: source?.valueIsError, date: this.dates.has(id),
        writtenText: source?.formula === undefined && typeof change?.value === 'string' && !change.movedText,
      }
    }, name => {
      const id = name.toUpperCase()
      if (name.length > 255 || builtin(id) ||
          this.doc.definedNames?.some(n => n.name.toUpperCase() === id)) return
      const matches = choices.filter(c => c.fn && c.name.toUpperCase() === id)
      return matches.length === 1 ? matches[0].index : undefined
    }, (name, sheet) => {
      const id = name.toUpperCase()
      return this.ranges.find(r => r.first.sheet === sheet && r.name === id)
    }, (module, name, index) => {
      const id = name.toUpperCase()
      return !!choices.find(c => c.fn && c.index === module && c.name.toUpperCase() === id)?.rangeArgs?.[index]
    }, name => sheets.get(fold(name)), (name, column) => {
      const table = tables.find(t => fold(t.name) === fold(name))
      if (!table) return
      const index = table.columns.findIndex(c => fold(c) === fold(column))
      if (index < 0) return
      const col = table.first.col + index
      return { first: { ...table.first, row: table.first.row + 1, col }, last: { ...table.last, col } }
    }, dependent, additional, filter)
    if (!filter && dependent && !edited.length) throw new Error('MacroUnsupportedError (no edited input)')
    const cross = dashboard || externalInputs.length > 0 || cells.some(c => c.cell.sheet !== target.sheet)
    const local = (cell: Address) => columnToLetters(cell.col) + (cell.row + 1)
    const address = (cell: Address) => cross
      ? "'" + names![cell.sheet].replace(/'/g, "''") + "'!" + local(cell)
      : local(cell)
    // Use the shorter exact list of horizontal or vertical spans. Never
    // include gaps or combine references from different sheets.
    const spans = (items: Address[], axis: 'row' | 'col') => {
      const fixed = axis === 'row' ? 'col' : 'row'
      const sorted = [...items].sort((a, b) => a.sheet - b.sheet || a[fixed] - b[fixed] || a[axis] - b[axis])
      const result: string[] = []
      for (let i = 0; i < sorted.length; i++) {
        const first = sorted[i]
        while (i + 1 < sorted.length && sorted[i + 1].sheet === first.sheet &&
          sorted[i + 1][fixed] === first[fixed] && sorted[i + 1][axis] === sorted[i][axis] + 1) i++
        result.push(address(first) + (first === sorted[i] ? '' : ':' + local(sorted[i])))
      }
      return result
    }
    const compact = (items: Address[]) => {
      const vertical = spans(items, 'row'), horizontal = spans(items, 'col')
      return vertical.length <= horizontal.length ? vertical : horizontal
    }
    // Present prerequisites before consumers, even when only Tax was requested.
    const calculations = new Set<string>()
    for (const { cell } of cells) {
      const calculation = this.calculated.get(key(cell))
      if (calculation) calculations.add(calculation.label)
    }
    const references = compact(externalInputs)
    const inputs = new Set<string>(), lookups = new Set<string>(), textKeys = new Set<string>()
    const rangeOrder: string[] = []
    const largeSubtotals = new Map<string, { range: string; included: number; total: number }>()
    const subtotalGroups = new Map<string, string[]>()
    const summaries = new Set<string>(), subtotals = new Set<string>()
    const rounding = new Map<string, Set<Address>>()
    const aggregates = new Set<string>(), products = new Set<string>()
    let hasTextLookup = false, hasIndex = false
    const xlookups: { cell: string; fallback?: number }[] = []
    const functions = new Map<string, { module: number; name: string }>()
    for (const { cell, ops } of cells) for (const op of ops) {
      if (op.kind === 'range') {
        const first = address(op.first)
        const label = local(op.first) === local(op.last) ? first : first + ':' + local(op.last)
        inputs.add(label)
        rangeOrder.push(label)
        if (op.visibleRows !== undefined) {
          const width = op.last.col - op.first.col + 1
          const total = (op.last.row - op.first.row + 1) * width
          if (total > chainLimits.rangeCells)
            largeSubtotals.set(label, { range: label, included: op.visibleRows * width, total })
        }
      }
      if (op.kind === 'lookupText') {
        hasTextLookup = true
        if (op.cell) textKeys.add(address(op.cell))
      }
      if (op.kind === 'match' || op.kind === 'vlookup') lookups.add(op.kind.toUpperCase())
      if (op.kind === 'subtotal') {
        subtotals.add(subtotalKind(op.code)!.toUpperCase())
        // Direct range arguments emit consecutive packs in this formula.
        // Unlike the address inventory, this list must retain repetitions.
        if (op.argc && op.argc > 1) {
          const fields = rangeOrder.slice(-op.argc)
          subtotalGroups.set(JSON.stringify(fields), fields)
        }
      }
      if (op.kind === 'summary') summaries.add(op.fn.toUpperCase())
      if (op.kind === 'rounding') {
        const fn = op.fn.toUpperCase()
        if (!rounding.has(fn)) rounding.set(fn, new Set())
        rounding.get(fn)!.add(cell)
      }
      if (op.kind === 'sumproduct') products.add(address(cell))
      if (op.kind === 'index') hasIndex = true
      if (op.kind === 'xlookup') xlookups.push({ cell: address(cell), fallback: op.fallback })
      if (op.kind === 'aggregate') aggregates.add(op.fn.toUpperCase())
      if (op.kind === 'call') functions.set(op.name.toUpperCase(), { module: op.module, name: op.name })
    }
    const tableCells = cells.filter(c => c.template !== undefined).length
    // A column of line items and a horizontal dashboard compact in
    // different directions. Choose the shorter exact list on each sheet.
    const tableSpans = (items: Address[]) => {
      const bySheet = new Map<number, Address[]>()
      for (const item of items) {
        if (!bySheet.has(item.sheet)) bySheet.set(item.sheet, [])
        bySheet.get(item.sheet)!.push(item)
      }
      return [...bySheet.values()].flatMap(compact)
    }
    const binary = { '*': ChainOp.Multiply, '/': ChainOp.Divide, neg: ChainOp.Negate }
    return {
      largeSubtotals: [...largeSubtotals.values()],
      tableCells, subtotalGroups: [...subtotalGroups.values()], calculations: [...calculations], dependent, edited: compact(edited), subtotalInputs: compact(subtotalInputs),
      allRows: tableSource && { name: tableSource.name, sheet: tableSource.first.sheet,
        total: tableSource.last.row - tableSource.first.row, operations: [...subtotals] },
      filtered: active && { sheet: active.sheet, operations: [...subtotals], visible: active.bottom - active.top - active.hidden.length,
        total: active.bottom - active.top },
      outputs: outputs?.map(index => address(cells[index].cell)),
      addresses: cells.map(({ cell }) => address(cell)),
      updateSpans: tableCells ? tableSpans(cells.map(c => c.cell)) : undefined,
      summaries: [...summaries],
      rounding: [...rounding].map(([fn, cells]) => ({ fn, cells: tableCells ? tableSpans([...cells]) : [...cells].map(address) })),
      inputs: [...inputs], references, products: [...products], aggregates: [...aggregates], lookups: [...lookups], hasIndex, xlookups, hasTextLookup, textKeys: [...textKeys],
      tableInputs: tableInputs.map(({ name, column, first, last }) =>
        name + '[' + column + '] (' + address(first) + (first.row === last.row ? '' : ':' + local(last)) + ')'),
      functions: [...functions.values()],
      encode(w: Wire) {
        if (tableCells) w.write(TABLE_BATCH)
        w.write(cells.length)
        if (outputs) {
          w.write(outputs.length)
          for (const index of outputs) w.write(index)
        }
        for (const [index, { ops, template }] of cells.entries()) {
          if (template !== undefined) {
            w.write(0)
            w.write(template)
            if (template !== index) {
              // The worker reuses the operators and reads fresh operands.
              for (const op of ops) {
                if (op.kind === 'number') w.scalar(op.value)
                if (op.kind === 'ref') w.write(op.index)
              }
              continue
            }
          }
          w.write(ops.length)
          for (const op of ops) {
            switch (op.kind) {
              case 'number': w.write(ChainOp.Number); w.scalar(op.value); break
              case 'lookupText': w.write(ChainOp.LookupText); w.string(op.value, 255); break
              case 'ref': w.write(ChainOp.Ref); w.write(op.index); break
              case 'range':
                w.write(ChainOp.Range)
                w.write(op.visibleRows ?? (op.last.row - op.first.row + 1))
                w.write(op.last.col - op.first.col + 1)
                break
              case 'match': w.write(ChainOp.Match); break
              case 'vlookup': w.write(ChainOp.VLookup); w.write(op.column); break
              case 'ignored': w.write(ChainOp.Ignored); break
              case 'subtotal':
                w.write(op.argc ? ChainOp.SubtotalRanges : ChainOp.Subtotal)
                w.write(op.code)
                if (op.argc) w.write(op.argc)
                break
              case 'summary': w.write(ChainOp.Summary); w.write(summaryKinds.indexOf(op.fn)); w.write(op.argc); break
              case 'rounding': w.write(ChainOp.Rounding); w.write(roundingKinds.indexOf(op.fn)); break
              case 'sumproduct': w.write(ChainOp.SumProduct); w.write(op.argc); break
              case 'index': w.write(ChainOp.Index); w.write(op.argc); break
              case 'xlookup': w.write(ChainOp.XLookup); w.scalar(op.fallback ?? null); break
              case 'aggregate':
                w.write(ChainOp.Aggregate)
                w.write(aggregateKinds.indexOf(op.fn))
                w.write(op.argc)
                break
              case 'call':
                w.write(ChainOp.Call)
                w.write(op.module)
                w.string(op.name, 255)
                w.write(op.argc)
                break
              case '+': w.write(op.final ? ChainOp.FinalAdd : ChainOp.Add); break
              case '-': w.write(op.final ? ChainOp.FinalSubtract : ChainOp.Subtract); break
              default: w.write(binary[op.kind])
            }
          }
        }
      },
      // The worker cannot designate a write target. Only the numeric
      // vector matching this exact review can update this overlay.
      accept: (w: Wire) => {
        requireValid(w.uint() === cells.length)
        const next = new Map(overlay)
        for (const { cell } of cells) {
          const value = w.value()
          requireValid(typeof value === 'number' && this.hasFormula(cell))
          next.set(key(cell), { ...cell, value })
        }
        w.done()
        this.combine(next)
        if (active) this.filters.set(next, active)
        return { overlay: next, messages: [] as string[] }
      },
    }
  }

  // The workbook with the overlay applied, one map per sheet. Accepting and
  // encoding share these limits and date checks so an accepted overlay can always be sent.
  private combine(overlay: Overlay, extraBytes = 0) {
    const sheets = this.doc.sheets.map(() => new Map<string, Change>())
    for (const [sheet, ws] of this.doc.sheets.entries()) {
      for (const row of ws.rows) for (const { row: r, col, value } of row.cells) {
        const change = { sheet, row: r, col, value }
        sheets[sheet].set(key(change), change)
      }
    }
    for (const [id, change] of overlay) {
      requireValid(!this.headers.has(id))
      this.checkDate(id, change.value)
      sheets[change.sheet].set(id, change)
    }
    // Optional sections use ASCII, so each code unit occupies one byte.
    let bytes = 8 + extraBytes, count = 0
    const tables = this.currentTables(overlay)
    if (tables.length) bytes += 8
    for (const { name, columns } of tables) {
      bytes += 24 + name.length
      for (const title of columns) bytes += 4 + title.length
    }
    if (this.ranges.length) bytes += 4
    for (const { name } of this.ranges) bytes += 24 + name.length
    for (const [index, cells] of sheets.entries()) {
      bytes += 8 + size(this.doc.sheets[index].name)
      count += cells.size
      for (const { value } of cells.values()) bytes += 20 + size(value)
    }
    budget(count <= 10000 && bytes <= 2097152)
    return { sheets, tables }
  }

  encode(w: Wire, overlay: Overlay, active: number, pick?: GridPick) {
    requireValid(this.doc.sheets[active] && !this.filter(overlay))
    if (pick) requireValid(validPick(pick))
    const { sheets, tables } = this.combine(overlay, pick ? 24 : 0)
    w.write(sheets.length)
    const fallback = this.doc.cellStyles?.[0]
    w.write(active | (pick ? GRID_PICK : 0) | (textFormat(fallback) ? DEFAULT_FORMATTED_TEXT : 0) | (currencyFormat(fallback) ? DEFAULT_CURRENCY : 0) |
      (general(fallback) ? 0 : DEFAULT_NUMBER_FORMAT))
    if (pick) for (const coord of pick) w.write(coord)
    for (const [index, cells] of sheets.entries()) {
      w.string(this.doc.sheets[index].name, 128)
      w.write(cells.size + this.rowPolicy(index, tables))
      for (const [id, change] of cells) {
        const source = this.cells.get(id)
        // A confirmed formula result supersedes a missing or erroneous cache.
        // The cell remains read-only even though a subsequent Sub can read it.
        const formula = source?.formula !== undefined
        // Calculated columns require a separately confirmed review. Do not hand stale calculated values to a procedure.
        const unavailable = this.calculated.has(id) ||
          (!overlay.has(id) && (source?.valueIsError || (formula && source.value == null)))
        const state = unavailable ? 2 : formula || this.headers.has(id) ? 1 : 0
        w.write(change.row + 1)
        w.write(change.col + 1)
        // Admitted dates have no text decoration (at most a plain ;@).
        const style = this.styleOf(id, change)
        const format = this.dates.has(id) ? DATE_CELL :
          (textFormat(style) ? FORMATTED_TEXT : 0) | (currencyFormat(style) ? CURRENCY_CELL : 0)
        const written = !state && overlay.has(id) && typeof change.value === 'string' && !change.movedText
        const unsafe = source?.styleIndex || !general(style)
        w.write(state | format | (written ? WRITTEN_TEXT : 0) | (unsafe ? SORT_UNSAFE : 0) | (general(style) ? 0 : NUMBER_FORMAT))
        w.scalar(state === 2 ? null : change.value)
      }
    }
    if (tables.length) {
      w.write(TABLES)
      w.write(tables.length)
      for (const { name, first, last, columns } of tables) {
        w.write(first.sheet)
        w.string(name, 64)
        w.write(first.row + 1)
        w.write(first.col + 1)
        w.write(last.row + 1)
        w.write(last.col + 1)
        for (const title of columns) w.string(title, 64)
      }
    }
    if (this.ranges.length) {
      w.write(this.ranges.length)
      for (const { name, first, last } of this.ranges) {
        w.write(first.sheet)
        w.string(name, 64)
        w.write(first.row + 1)
        w.write(first.col + 1)
        w.write(last.row + 1)
        w.write(last.col + 1)
      }
    }
  }

  // The saved style, or the default for a new cell, with the currency
  // format an earlier run gave the cell.
  private styleOf(id: string, change: Change | undefined): XlsxCell['style'] {
    const style = this.cells.get(id)?.style ?? this.doc.cellStyles?.[0]
    return change?.currency ? { ...style, numFmtId: 7, formatCode: writtenCurrencyFormat(this.doc.semantics?.locale ?? this.doc.sheets[0]?.semantics?.locale) } : style
  }

  // Stage everything privately until every record, including the last byte,
  // is validated. Never fold untrusted output into the parsed workbook.
  accept(w: Wire, overlay: Overlay, target?: Address) {
    requireValid(!this.filter(overlay))
    const messages: string[] = []
    for (let field = w.uint(); field; field = w.uint()) {
      requireValid(!target && field === 1 && messages.length < 8)
      messages.push(w.text(1024))
    }
    const result = w.value(), n = w.uint()
    const staged = new Map<string, Change>()
    if (target) {
      requireValid(result !== null && n === 0 && this.formula(target, overlay))
      staged.set(key(target), { ...target, value: result })
    } else {
      requireValid(result === null && n <= 1000)
      const origins = new Set<string>()
      for (let i = 0; i < n; i++) {
        const prefix = w.uint(), currency = prefix === CURRENCY_FORMAT
        const first = currency ? w.uint() : prefix
        const from = first === MOVED_TEXT ? w.uint() : undefined
        const sheet = from === undefined ? first : w.uint()
        const patch: Change = { sheet, row: w.uint(), col: w.uint(), value: w.value() }
        const id = key(patch), cell = this.cells.get(id)
        requireValid(this.doc.sheets[patch.sheet] && isValidCoordinate(patch.row, patch.col) &&
          !staged.has(id) && cell?.formula === undefined && !cell?.valueIsError)
        // Only a General cell takes the format, and it keeps it afterwards.
        const prior = overlay.get(id)
        if (currency) requireValid(from === undefined && !this.dates.has(id) && general(this.styleOf(id, prior)))
        if (currency || prior?.currency) patch.currency = true
        if (from !== undefined) {
          // Check the pre-run snapshot, never another patch. Sorting can
          // move each saved string once in the final same-column permutation.
          const origin = key({ sheet, row: from, col: patch.col })
          const moved = overlay.get(origin)
          requireValid(!origins.has(origin) && typeof patch.value === 'string' &&
            (moved ? moved.movedText && moved.value === patch.value : this.cells.get(origin)?.value === patch.value))
          origins.add(origin)
          patch.movedText = true
        }
        staged.set(id, patch)
      }
      // This also enforces the normal destination protections on every source.
      for (const origin of origins) requireValid(staged.has(origin))
    }
    // Only a separately reviewed formula calculation can reuse this visibility.
    // The saved workbook stays unchanged and further VBA runs are disabled.
    let filter
    if (w.remaining) {
      requireValid(!target && w.uint() === 1)
      const sheet = w.uint(), top = w.uint(), left = w.uint(), bottom = w.uint(), right = w.uint(), count = w.uint()
      requireValid(this.doc.sheets[sheet] &&
        isValidCoordinate(top, left) && isValidCoordinate(bottom, right) && top < bottom && left <= right &&
        filterFits(bottom - top, right - left + 1, true) && count <= bottom - top)
      const hidden: number[] = []
      for (let i = 0; i < count; i++) {
        const row = w.uint()
        requireValid(row > (hidden[i - 1] ?? top) && row <= bottom)
        hidden.push(row)
      }
      filter = { sheet, top, left, bottom, right, hidden: Object.freeze(hidden) }
    }
    w.done()
    const next = new Map(overlay)
    for (const [id, change] of staged) next.set(id, change)
    const { tables } = this.combine(next)
    if (filter) {
      // Check the post-write table set so an edge edit cannot authorize a
      // filter using stale dimensions from before the procedure ran.
      const { sheet, top, left, bottom, right } = filter
      const policy = this.rowPolicy(sheet, tables)
      requireValid(policy === 0 ? filterFits(bottom - top, right - left + 1, false) : (policy === TABLE_ROWS_ONLY && tables.some(({ first, last }) =>
        first.sheet === sheet && first.row === top && first.col === left && last.row === bottom && last.col === right)))
      this.filters.set(next, { ...filter, before: next })
    }
    return { overlay: next, messages }
  }

  view(overlay: Overlay): XlsxDocument {
    const filter = this.filter(overlay)
    if (!overlay.size && !filter) return this.doc
    const sheets = this.doc.sheets.map(ws => ({ ...ws, rows: ws.rows.map(r => ({ ...r, cells: [...r.cells] })) }))
    const rows = sheets.map(ws => new Map<number, XlsxRow>(ws.rows.map(r => [r.index, r])))
    for (const patch of overlay.values()) {
      const { sheet, row, col, value } = patch
      let dest = rows[sheet].get(row)
      if (!dest) {
        dest = { index: row, cells: [] }
        rows[sheet].set(row, dest)
        sheets[sheet].rows.push(dest)
      }
      const index = dest.cells.findIndex(c => c.col === col)
      const old = dest.cells[index] ?? { row, col, ref: columnToLetters(col) + String(row + 1), styleIndex: 0, style: this.doc.cellStyles?.[0] }
      // A new cell and a new style object. The saved cell and its style,
      // which other cells share, are left as parsed.
      const cell = { ...old, value, hasCachedValue: true, valueIsError: false, ...(patch.currency ? { style: this.styleOf(key(patch), patch) } : {}) }
      if (index < 0) dest.cells.push(cell)
      else dest.cells[index] = cell
    }
    if (filter) for (const index of filter.hidden) {
      const row = rows[filter.sheet].get(index)
      if (row) row.hidden = true
      else sheets[filter.sheet].rows.push({ index, hidden: true, cells: [] })
    }
    for (const sheet of sheets) {
      sheet.rows.sort((a, b) => a.index - b.index)
      for (const row of sheet.rows) row.cells.sort((a, b) => a.col - b.col)
    }
    return { ...this.doc, sheets }
  }
}
