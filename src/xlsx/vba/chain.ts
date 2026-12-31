import { worksheetLiteral } from '../../core/worksheetMath'
import type { CalculatedColumn } from './calculatedColumn'
import type { Address } from './overlay'
import {
  aggregateKinds,
  aggregateMaxArgs,
  aggregateRange,
  aggregateValueRange,
  chainLimits,
  filterLimits,
  fitsSummaryRange,
  rowLimits,
  isLookupText,
  isRangeName,
  isTableColumn,
  isTableName,
  MAX_PRODUCT_RANGES,
  MAX_SUMMARY_RANGES,
  MAX_SUBTOTAL_RANGES,
  parseCriterion,
  roundingKinds,
  summaryKinds,
  subtotalKind,
  validAggregateArity,
  type AggregateKind,
  type RoundingKind,
  type SummaryKind,
  type Value,
} from '../../worker/vba/wire'
import { isValidCoordinate, lettersToColumn } from '../view/coordinates'

export type Op =
  | { kind: 'number'; value: number }
  | { kind: 'ignored' }
  | { kind: 'lookupText'; value: string; cell?: Address }
  | { kind: 'ref'; index: number }
  | { kind: 'range'; first: Address; last: Address; visibleRows?: number }
  | { kind: 'match' }
  | { kind: 'vlookup'; column: number }
  | { kind: 'index'; argc: 2 | 3 }
  | { kind: 'xlookup'; fallback?: number }
  | { kind: 'subtotal'; code: number; argc?: number }
  | { kind: 'sumproduct'; argc: number }
  | { kind: 'summary'; fn: SummaryKind; argc: number }
  | { kind: 'aggregate'; fn: AggregateKind; argc: number }
  | { kind: 'rounding'; fn: RoundingKind }
  | { kind: 'call'; name: string; module: number; argc: number }
  // final: the last operation of its whole formula, outside any parentheses.
  // Excel treats a near-zero result differently there than anywhere else.
  | { kind: '+' | '-'; final?: true }
  | { kind: '*' | '/' | 'neg' }

export interface TableInput {
  name: string
  column: string
  first: Address
  last: Address
}

interface PlannedCell {
  cell: Address
  ops: Op[]
  // Index of the first instance of this verified column, including itself.
  template?: number
}

// A batch identifies the requested outputs separately from prerequisites.
export interface Chain {
  outputs?: number[]
  cells: PlannedCell[]
  subtotalInputs?: Address[]
  externalInputs?: Address[]
  tableInputs?: TableInput[]
}

export type CellInfo = { column?: CalculatedColumn; formula?: string; value: Value; error?: boolean; date?: boolean; writtenText?: boolean; edited?: boolean }
export type NamedRange = { first: Address; last: Address }

const MAX_DEPTH = 32
const MAX_FORMULA_CHARS = 8192
const MAX_SCAN_CHARS = 65_536
const MAX_SHEET_NAME_CHARS = 31

const A1_RE = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/
const IDENT_START_RE = /[A-Za-z_]/
const IDENT_CONT_RE = /[A-Za-z0-9_.]/
// Excel saves these newer functions with a prefix. Refuse any other prefixed name.
const PREFIXED_FUNCTION_RE = /^_xlfn\.(minifs|maxifs|xlookup)$/
const NONZERO_DIGIT_RE = /[1-9]/
const FORBIDDEN_SHEET_CHARS_RE = /[\[\]:*?\/\\]/
const AMBIGUOUS_UNQUOTED_SHEET_RE = /^(?:true|false|r|c|[a-z]{1,3}[0-9]+|r[0-9]*c[0-9]*)$/i

// Both formula paths pass unsigned decimal tokens after checking syntax.
// Check the original magnitude before dropping digits. A nonzero literal
// can also underflow *after* truncation at the binary64 subnormal boundary.
export function formulaMagnitude(raw: string): number | undefined {
  const value = Number(raw)
  if (!Number.isFinite(value) || value > Number.MAX_SAFE_INTEGER) return
  const parsed = worksheetLiteral(raw)
  if (parsed === 0 && NONZERO_DIGIT_RE.test(raw)) return
  return parsed
}

function isUnquotedSheetToken(token: string): boolean {
  return token.length > 0 &&
    IDENT_START_RE.test(token[0]!) &&
    !token.includes('$') &&
    !AMBIGUOUS_UNQUOTED_SHEET_RE.test(token)
}

function unsupported(reason: string): never {
  throw new Error(`MacroUnsupportedError (${reason})`)
}

function limit(reason: string): never {
  throw new Error(`MacroLimitError (${reason})`)
}

function cellKey(cell: Address): string {
  return `${cell.sheet}/${cell.row}/${cell.col}`
}

function parseA1OnSheet(token: string, sheet: number): Address | undefined {
  const match = A1_RE.exec(token)
  if (!match) return undefined
  let col: number
  try {
    col = lettersToColumn(match[1]!)
  } catch {
    return undefined
  }
  const row = Number(match[2]!) - 1
  if (!isValidCoordinate(row, col)) return undefined
  return { sheet, row, col }
}

// Restrict user-entered output lists to the current sheet. Bound the
// expansion before enumerating even a single row of a large rectangle.
export function batchTargets(sheet: number, text: string): Address[] {
  if (text.length > 2048) limit('output list')
  const targets: Address[] = []
  for (const part of text.split(',')) {
    const ends = part.trim().split(':')
    const first = parseA1OnSheet(ends[0]!, sheet)
    const last = ends.length === 1 ? first : parseA1OnSheet(ends[1]!, sheet)
    if (!first || !last || ends.length > 2 || first.row > last.row || first.col > last.col)
      unsupported('output addresses')
    if ((last.row - first.row + 1) * (last.col - first.col + 1) > chainLimits.cells - targets.length)
      limit('formula cells')
    for (let row = first.row; row <= last.row; row++)
      for (let col = first.col; col <= last.col; col++) targets.push({ sheet, row, col })
  }
  if (targets.length < 2) unsupported('select at least two outputs')
  return targets
}

function isDigit(ch: string): boolean {
  return ch >= '0' && ch <= '9'
}

function isSpace(ch: string): boolean {
  return ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n'
}

/**
 * Plan a bounded topological DAG of numeric formula precedents
 * (including pure VBA UDF calls and optional same-workbook cross-sheet inputs)
 * for one target or a reviewed batch on one sheet.
 * Does not evaluate any formula or invoke any macro.
 */
export function planChain(
  target: Address,
  read: (cell: Address) => CellInfo | undefined,
  resolve: (name: string) => number | undefined,
  range?: (name: string, sheet: number) => NamedRange | undefined,
  isRange?: (module: number, name: string, index: number) => boolean,
  resolveSheet?: (name: string) => number | undefined,
  table?: (name: string, column: string) => NamedRange | undefined,
  dependent = false,
  additional: readonly Address[] = [],
  filter?: { sheet: number; top: number; bottom: number; left: number; right: number; hidden: readonly number[]; allRows?: boolean },
): Chain {
  if (!Number.isSafeInteger(target.sheet) || Object.is(target.sheet, -0) || target.sheet < 0 ||
      !isValidCoordinate(target.row, target.col)) {
    unsupported('target coordinate')
  }

  if (filter && !dependent) unsupported('filtered sheet')
  if (filter?.allRows && (!additional.length || filter.hidden.length)) unsupported('table batch')
  const hidden = new Set(filter?.hidden)
  const cells: PlannedCell[] = []
  const externalInputs: Address[] = []
  const externalInputKeys = new Set<string>()
  const tableInputs: TableInput[] = []
  const tableInputKeys = new Set<string>()
  const plannedIndex = new Map<string, number>()
  // Count a shared precedent's entire path at each use. Otherwise selecting
  // the shallow output first can make a deeper one appear within bounds.
  const nestedDepth: number[] = []
  let peak = 0
  function checkDepth(depth: number) {
    if (depth > MAX_DEPTH) limit('recursion depth')
    peak = Math.max(peak, depth)
  }
  // Track edited leaves on the formula that actually consumed them. A
  // cached read by another output must still count for both formulas.
  const directlyEdited = new Set<Op[]>()
  const affected: boolean[] = []
  // Without a filter every output must depend on a changed numeric field
  // through a calculated column, in addition to depending on a subtotal.
  const usesTableEdit: boolean[] = []
  const subtotalInputs = new Set<number>()
  // One filter per plan. A calculated field always spans its whole body.
  // Reuse only numeric result references, never a subtotal or cached value.
  const visibleColumns = new Map<number, Extract<Op, { kind: 'ref' }>[]>()
  let visibleRows: number[] | undefined
  const visiting = new Set<string>()
  const readCache = new Map<string, CellInfo | undefined>()
  // The snapshot supplies a stable identity only for validated same-row
  // definitions. Capture field positions separately from numeric constants.
  type Slot = { col: number; depth: number }
  const templates = new Map<CalculatedColumn, { index: number; fields: Map<number, Slot> }>()
  const compiling = new Map<Op[], { base: number; fields: Map<number, Slot> }>()
  let rowCells = 0, rowOps = 0, rowRounds = 0
  let discoveredFormulas = 0
  let totalOps = 0, subtotalRefs = 0
  let totalCalls = 0
  let udfCalls = 0
  let scannedChars = 0

  function readCell(cell: Address): CellInfo | undefined {
    // Only SUBTOTAL can span a hidden row. It emits an ignored marker
    // before reaching this function, so the hidden value is never read.
    // A dashboard may share row numbers with the filtered source. Limit
    // the plan to these two tabs and apply visibility only on the source.
    if (filter && (cell.sheet === filter.sheet ? hidden.has(cell.row) : cell.sheet !== target.sheet))
      unsupported('filtered input')
    const k = cellKey(cell)
    if (readCache.has(k)) return readCache.get(k)
    const info = read(cell)
    readCache.set(k, info)
    return info
  }

  function pushOp(ops: Op[], op: Op): void {
    if (compiling.has(ops)) {
      if (++rowOps > rowLimits.ops) limit('table operations')
      if (op.kind === 'rounding' && ++rowRounds > rowLimits.rounds) limit('table rounds')
    } else if (++totalOps > chainLimits.ops + subtotalRefs) limit('total ops')
    ops.push(op)
  }

  function resolveSheetIndex(title: string): number {
    if (!resolveSheet) unsupported('external reference')
    if (!title || title.length > MAX_SHEET_NAME_CHARS || FORBIDDEN_SHEET_CHARS_RE.test(title)) {
      unsupported('external reference')
    }
    const resolved = resolveSheet(title)
    if (
      resolved === undefined ||
      !Number.isSafeInteger(resolved) ||
      Object.is(resolved, -0) ||
      resolved < 0
    ) {
      unsupported('sheet reference')
    }
    return resolved
  }

  function resolveNamedRange(token: string, sheet: number): NamedRange | undefined {
    if (!range || !isRangeName(token)) return undefined
    const resolved = range(token, sheet)
    if (resolved === undefined) return undefined
    if (!resolved || typeof resolved !== 'object' || !resolved.first || !resolved.last) {
      unsupported('named range')
    }
    const { first, last } = resolved
    if (!Object.is(first.sheet, sheet) || !Object.is(last.sheet, sheet)) unsupported('named range sheet')
    const r0 = first.row, c0 = first.col, r1 = last.row, c1 = last.col
    if (!isValidCoordinate(r0, c0) || !isValidCoordinate(r1, c1) || r0 > r1 || c0 > c1) {
      unsupported('named range coordinate')
    }
    return {
      first: { sheet, row: r0, col: c0 },
      last: { sheet, row: r1, col: c1 },
    }
  }

  function resolveTableColumn(tableName: string, columnName: string): NamedRange {
    if (!table || !isTableName(tableName) || !isTableColumn(columnName)) {
      unsupported('table reference')
    }
    const resolved = table(tableName, columnName)
    if (!resolved || typeof resolved !== 'object' || !resolved.first || !resolved.last) {
      unsupported('table reference')
    }
    const { first, last } = resolved
    const firstSheet = first.sheet
    const lastSheet = last.sheet
    if (
      !Number.isSafeInteger(firstSheet) ||
      Object.is(firstSheet, -0) ||
      firstSheet < 0 ||
      !Object.is(firstSheet, lastSheet)
    ) {
      unsupported('table sheet')
    }
    const r0 = first.row, c0 = first.col, r1 = last.row, c1 = last.col
    if (!isValidCoordinate(r0, c0) || !isValidCoordinate(r1, c1) || r0 > r1 || c0 !== c1) {
      unsupported('table coordinate')
    }
    return {
      first: { sheet: firstSheet, row: r0, col: c0 },
      last: { sheet: firstSheet, row: r1, col: c1 },
    }
  }

  type KeyUse = 'scalar' | 'lookupKey' | 'criterion'
  function emitCellRef(
    cell: Address,
    ops: Op[],
    depth: number,
    containingSheet: number,
    use: KeyUse | 'numericRange' | 'textRange' | 'summaryRange' | 'countaRange' = 'scalar',
  ): void {
    const k = cellKey(cell)
    if (visiting.has(k)) unsupported('formula cycle')

    const info = readCell(cell)
    if (use === 'textRange' && info?.formula !== undefined) unsupported('lookup text')
    if (info?.date && use !== 'scalar' && use !== 'lookupKey') unsupported('date cell')

    const existing = plannedIndex.get(k)
    if (existing !== undefined) {
      checkDepth(depth + 1 + nestedDepth[existing])
      pushOp(ops, { kind: 'ref', index: existing })
      return
    }
    const summary = use === 'summaryRange' || use === 'countaRange'
    if (!info && !summary) unsupported('missing input')
    // Formula precedents ignore stale cached errors because they are recomputed.
    if (info?.formula !== undefined) {
      const index = planFormulaCell(cell, info.formula, depth + 1)
      pushOp(ops, { kind: 'ref', index })
      return
    }
    if (info?.error) unsupported('error input')
    if (info?.edited) directlyEdited.add(ops)
    if (summary && info?.writtenText) unsupported('summary text')
    const value = info ? info.value : null
    const label = typeof value === 'string' || typeof value === 'boolean'
    const ignored = summary && (value === null || (use === 'summaryRange' && label))
    if (value === null && !ignored) unsupported('blank input')
    const key = use === 'lookupKey' || use === 'criterion'
    if (ignored) {
      // Position only. The contents never leave the planner.
      pushOp(ops, { kind: 'ignored' })
    } else if (use === 'countaRange') {
      // Send presence only. Formula inputs above must still be evaluated.
      if (!label && !Number.isFinite(value)) unsupported('non-numeric input')
      pushOp(ops, { kind: 'number', value: 1 })
    } else if (use === 'textRange' || (key && typeof value === 'string')) {
      if (info?.date) unsupported('date cell')
      if (typeof value !== 'string' || !isLookupText(value)) unsupported('lookup text')
      // Range addresses are disclosed by the enclosing Range operation.
      pushOp(ops, key
        ? { kind: 'lookupText', value, cell: { ...cell } }
        : { kind: 'lookupText', value })
    } else {
      if (typeof value !== 'number' || !Number.isFinite(value)) unsupported('non-numeric input')
      pushOp(ops, { kind: 'number', value })
    }
    // A remote formula can also read local leaves on that remote sheet.
    if ((cell.sheet !== containingSheet || cell.sheet !== target.sheet) && !externalInputKeys.has(k)) {
      externalInputKeys.add(k)
      externalInputs.push({ sheet: cell.sheet, row: cell.row, col: cell.col })
    }
  }

  function planFormulaCell(cell: Address, rawFormula: string, depth: number): number {
    checkDepth(depth)
    const k = cellKey(cell)
    const existing = plannedIndex.get(k)
    if (existing !== undefined) return existing
    if (visiting.has(k)) unsupported('formula cycle')
    const column = filter && additional.length ? readCell(cell)?.column : undefined
    const template = column && templates.get(column)
    if (column) {
      if (++rowCells > rowLimits.cells) limit('table cells')
    } else if (++discoveredFormulas > chainLimits.cells) limit('formula cells')

    if (rawFormula.length > MAX_FORMULA_CHARS) limit('formula length')
    scannedChars += rawFormula.length
    if (scannedChars > MAX_SCAN_CHARS) limit('scan budget')

    const src = rawFormula.startsWith('=') ? rawFormula.slice(1) : rawFormula
    const ops: Op[] = []
    const parentPeak = peak
    peak = depth
    visiting.add(k)
    const fields = column && (template?.fields ?? new Map<number, Slot>())
    if (fields) compiling.set(ops, { base: depth, fields })
    try {
      if (template) {
        checkDepth(depth + nestedDepth[template.index])
        const original = cells[template.index].ops
        for (let i = 0; i < original.length; i++) {
          const field = template.fields.get(i)
          if (!field) pushOp(ops, original[i])
          else {
            // Re-read the current row, including edits and dependencies.
            // A field must keep its literal-input or formula-reference role.
            emitCellRef({ ...cell, col: field.col }, ops, depth + field.depth, cell.sheet)
            if (ops[i].kind !== original[i].kind) unsupported('table operand')
          }
        }
      } else parseExpressionSource(src, cell.sheet, ops, depth)
    } finally {
      compiling.delete(ops)
      visiting.delete(k)
    }

    nestedDepth.push(peak - depth)
    peak = Math.max(peak, parentPeak)
    const index = cells.length
    const planned: PlannedCell = { cell: { sheet: cell.sheet, row: cell.row, col: cell.col }, ops }
    if (column && fields) {
      if (!template) templates.set(column, { index, fields })
      planned.template = template?.index ?? index
    }
    cells.push(planned)
    plannedIndex.set(k, index)
    if (filter || additional.length) {
      if (filter?.allRows) usesTableEdit.push((!!column && directlyEdited.has(ops)) ||
        ops.some(op => op.kind === 'ref' && usesTableEdit[op.index]))
      const direct = filter ? ops.some(op => op.kind === 'subtotal') : directlyEdited.has(ops)
      affected.push(direct || ops.some(op => op.kind === 'ref' && affected[op.index]))
    }
    return index
  }

  function parseExpressionSource(src: string, sheet: number, ops: Op[], baseDepth: number): void {
    let pos = 0
    const len = src.length

    function skipSpaces(): void {
      while (pos < len && isSpace(src[pos]!)) pos++
    }

    function peek(): string {
      skipSpaces()
      return pos < len ? src[pos]! : ''
    }

    // A plain cell can supply text as a key or criterion. Nested expressions
    // and arithmetic keep the ordinary numeric grammar.
    function parseAdditive(depth: number, use: KeyUse = 'scalar', wholeFormula = false): void {
      checkDepth(depth)
      parseMultiplicative(depth, use)
      while (true) {
        const ch = peek()
        if (ch === '+' || ch === '-') {
          pos++
          parseMultiplicative(depth)
          pushOp(ops, wholeFormula && peek() === '' ? { kind: ch, final: true } : { kind: ch })
        } else {
          break
        }
      }
    }

    function parseMultiplicative(depth: number, use: KeyUse = 'scalar'): void {
      parseUnary(depth, use)
      while (true) {
        const ch = peek()
        if (ch === '*' || ch === '/') {
          pos++
          parseUnary(depth)
          pushOp(ops, { kind: ch })
        } else {
          break
        }
      }
    }

    function parseUnary(depth: number, use: KeyUse = 'scalar'): void {
      checkDepth(depth)
      const ch = peek()
      if (ch === '-') {
        pos++
        parseUnary(depth + 1)
        pushOp(ops, { kind: 'neg' })
        return
      }
      if (ch === '+') unsupported('unary plus')
      parsePrimary(depth, use)
    }

    function parseNumber(): number {
      const start = pos
      let seenDigit = false
      while (pos < len && isDigit(src[pos]!)) {
        seenDigit = true
        pos++
      }
      if (pos < len && src[pos] === '.') {
        pos++
        let fracDigits = 0
        while (pos < len && isDigit(src[pos]!)) {
          fracDigits++
          pos++
        }
        if (fracDigits === 0) unsupported('numeric literal')
        seenDigit = true
      }
      if (!seenDigit) unsupported('numeric literal')
      // Reject exponents (1e5), trailing dots (1.2.3), row ranges (1:1), or numeric sheet prefixes (2026!A1).
      if (pos < len) {
        const next = src[pos]!
        if (next === '!') unsupported('external reference')
        if (next === '.' || next === ':' || IDENT_START_RE.test(next)) {
          unsupported('numeric literal')
        }
      }
      return formulaMagnitude(src.slice(start, pos)) ?? unsupported('numeric precision')
    }

    function parseImmediateToken(): string {
      const start = pos
      while (pos < len) {
        const c = src[pos]!
        if (c === '$' || IDENT_CONT_RE.test(c)) pos++
        else break
      }
      return src.slice(start, pos)
    }

    function parseRefToken(): string {
      skipSpaces()
      return parseImmediateToken()
    }

    function parseQuotedSheetTitle(): string {
      // Opening "'" is at src[pos].
      pos++
      let title = ''
      while (pos < len) {
        const c = src[pos]!
        if (c === "'") {
          if (pos + 1 < len && src[pos + 1] === "'") {
            title += "'"
            pos += 2
            if (title.length > MAX_SHEET_NAME_CHARS) unsupported('external reference')
            continue
          }
          pos++
          if (!title) unsupported('external reference')
          return title
        }
        title += c
        pos++
        if (title.length > MAX_SHEET_NAME_CHARS) unsupported('external reference')
      }
      unsupported('external reference')
    }

    function parseTableColumn(): string {
      // Opening '[' is at src[pos].
      pos++
      const start = pos
      while (pos < len) {
        const c = src[pos]!
        if (c === ']') {
          const column = src.slice(start, pos)
          pos++
          if (!isTableColumn(column)) unsupported('table reference')
          return column
        }
        if (c === '[' || pos - start >= 64) unsupported('table reference')
        pos++
      }
      unsupported('table reference')
    }

    function parseRectRef(context: 'SUM' | 'range'): {
      targetSheet: number
      r0: number
      r1: number
      c0: number
      c1: number
    } {
      const ch = peek()
      if (ch === '[' || ch === ']') unsupported('external reference')
      if (ch === '' || ch === ',' || ch === ')') unsupported(`${context} argument`)

      let targetSheet = sheet
      let qualified = false
      let firstToken: string

      if (ch === "'") {
        const title = parseQuotedSheetTitle()
        if (pos >= len || src[pos] !== '!') unsupported('external reference')
        pos++
        targetSheet = resolveSheetIndex(title)
        qualified = true
        firstToken = parseImmediateToken()
        if (!firstToken) unsupported('external reference')
        if (peek() === '!') unsupported('external reference')
      } else {
        firstToken = parseRefToken()
        if (!firstToken) unsupported(`${context} argument`)
        if (pos < len && src[pos] === '!') {
          if (!isUnquotedSheetToken(firstToken)) {
            unsupported('external reference')
          }
          pos++
          targetSheet = resolveSheetIndex(firstToken)
          qualified = true
          firstToken = parseImmediateToken()
          if (!firstToken) unsupported('external reference')
          if (peek() === '!') unsupported('external reference')
        } else if (pos < len && src[pos] === '[') {
          const column = parseTableColumn()
          const sep = peek()
          if (sep === ':') unsupported(context === 'SUM' ? 'SUM range' : 'range reference')
          if (sep !== ',' && sep !== ')') unsupported(`${context} argument`)
          const resolved = resolveTableColumn(firstToken, column)
          const tableKey = `${resolved.first.sheet}/${resolved.first.row}/${resolved.first.col}/${resolved.last.row}/${resolved.last.col}/${firstToken.toLowerCase()}/${column.toLowerCase()}`
          if (!tableInputKeys.has(tableKey)) {
            tableInputKeys.add(tableKey)
            tableInputs.push({
              name: firstToken,
              column,
              first: { ...resolved.first },
              last: { ...resolved.last },
            })
          }
          return {
            targetSheet: resolved.first.sheet,
            r0: resolved.first.row,
            r1: resolved.last.row,
            c0: resolved.first.col,
            c1: resolved.last.col,
          }
        } else if (peek() === '!') {
          unsupported('external reference')
        }
      }

      const firstAddr = parseA1OnSheet(firstToken, targetSheet)
      if (firstAddr) {
        let r0 = firstAddr.row
        let r1 = firstAddr.row
        let c0 = firstAddr.col
        let c1 = firstAddr.col

        if (peek() === ':') {
          pos++
          const nextCh = peek()
          if (nextCh === "'" || nextCh === '[' || nextCh === ']') unsupported('external reference')
          const secondToken = parseRefToken()
          if (!secondToken) unsupported(context === 'SUM' ? 'SUM range' : 'range reference')
          if (peek() === '!') unsupported('external reference')
          const secondAddr = parseA1OnSheet(secondToken, targetSheet)
          if (!secondAddr) unsupported(context === 'SUM' ? 'SUM range' : 'range reference')
          r0 = Math.min(firstAddr.row, secondAddr.row)
          r1 = Math.max(firstAddr.row, secondAddr.row)
          c0 = Math.min(firstAddr.col, secondAddr.col)
          c1 = Math.max(firstAddr.col, secondAddr.col)
        }

        const sep = peek()
        if (sep !== ',' && sep !== ')') unsupported(`${context} argument`)
        return { targetSheet, r0, r1, c0, c1 }
      }

      if (qualified) unsupported('sheet reference')

      const afterFirst = peek()
      if (afterFirst === ':') unsupported(context === 'SUM' ? 'SUM range' : 'range reference')
      if (afterFirst === '[' || afterFirst === ']') unsupported('external reference')
      if (afterFirst !== ',' && afterFirst !== ')') unsupported(`${context} argument`)
      const named = resolveNamedRange(firstToken, sheet)
      if (!named) unsupported(`${context} reference`)
      return {
        targetSheet: sheet,
        r0: named.first.row,
        r1: named.last.row,
        c0: named.first.col,
        c1: named.last.col,
      }
    }

    function parseQuotedLookupString(): string {
      // Opening '"' is at src[pos].
      pos++
      let value = ''
      while (pos < len) {
        const c = src[pos]!
        if (c === '"') {
          if (pos + 1 < len && src[pos + 1] === '"') {
            value += '"'
            pos += 2
            if (value.length > 255) unsupported('lookup text')
            continue
          }
          pos++
          if (!isLookupText(value)) unsupported('lookup text')
          return value
        }
        value += c
        pos++
        if (value.length > 255) unsupported('lookup text')
      }
      unsupported('lookup text')
    }

    function parseLookupKey(depth: number, use: KeyUse = 'lookupKey'): 'number' | 'text' {
      const ch = peek()
      if (ch === '"') {
        const value = parseQuotedLookupString()
        pushOp(ops, { kind: 'lookupText', value })
        return 'text'
      }

      const start = ops.length
      parseAdditive(depth, use)
      return ops.length === start + 1 && ops[start].kind === 'lookupText' ? 'text' : 'number'
    }

    function parseRangeArg(
      depth: number,
      vector?: 'MATCH' | 'XLOOKUP',
      mode?: 'all' | 'firstCol' | 'auto' | 'summary',
      expectedShape?: { height: number; width: number },
      owner: string = vector ?? 'aggregate',
    ): { height: number; width: number; kind: 'number' | 'text' } {
      const { targetSheet, r0, r1, c0, c1 } = parseRectRef('range')
      const height = r1 - r0 + 1
      const width = c1 - c0 + 1
      if (vector && height > 1 && width > 1) unsupported(`${vector} vector`)
      if (mode === 'firstCol' && width < 2) unsupported('VLOOKUP column')
      if (expectedShape && (height !== expectedShape.height || width !== expectedShape.width)) {
        unsupported(`${owner} dimensions`)
      }
      const area = height * width
      if (area > chainLimits.rangeCells) limit('range cells')
      if (totalOps + area + 1 > chainLimits.ops + subtotalRefs) limit('total ops')

      let resolvedMode = mode
      if (mode === 'auto') {
        const firstCell = { sheet: targetSheet, row: r0, col: c0 }
        const firstInfo = readCell(firstCell)
        const isPlainText = !visiting.has(cellKey(firstCell)) &&
          firstInfo !== undefined &&
          firstInfo.formula === undefined &&
          !firstInfo.error &&
          typeof firstInfo.value === 'string'
        resolvedMode = isPlainText ? 'all' : undefined
      }

      for (let r = r0; r <= r1; r++) {
        for (let c = c0; c <= c1; c++) {
          const text = resolvedMode === 'all' || (resolvedMode === 'firstCol' && c === c0)
          emitCellRef({ sheet: targetSheet, row: r, col: c }, ops, depth, sheet,
            text ? 'textRange' : resolvedMode === 'summary' ? 'summaryRange' : 'numericRange')
        }
      }
      pushOp(ops, {
        kind: 'range',
        first: { sheet: targetSheet, row: r0, col: c0 },
        last: { sheet: targetSheet, row: r1, col: c1 },
      })
      return { height, width, kind: resolvedMode === 'all' ? 'text' : 'number' }
    }

    function parseSubtotal(depth: number) {
      if (!filter) unsupported('subtotal filter')
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      skipSpaces()
      const start = pos
      while (pos < len && isDigit(src[pos]!)) pos++
      const raw = src.slice(start, pos), code = Number(raw)
      const fn = subtotalKind(code)
      if (String(code) !== raw || !fn || peek() !== ',') unsupported('subtotal code')
      pos++
      const rects: ReturnType<typeof parseRectRef>[] = []
      let widest = 0
      for (;;) {
        if (rects.length >= MAX_SUBTOTAL_RANGES) unsupported('subtotal arguments')
        const rect = parseRectRef('range')
        const { targetSheet, r0, r1, c0, c1 } = rect
        if (targetSheet !== filter.sheet || c0 < filter.left || c1 > filter.right ||
            r0 !== filter.top + 1 || r1 !== filter.bottom) unsupported('subtotal range')
        const height = r1 - r0 + 1, width = c1 - c0 + 1
        // Bound the original extent before allocating rows or examining any
        // values. Only a filtered batch can compact a larger rectangle.
        if (height * width > chainLimits.rangeCells && (!additional.length ||
            height > filterLimits.tableRows || (height + 1) * width > filterLimits.tableCells)) limit('range cells')
        widest = Math.max(widest, width)
        rects.push(rect)
        if (peek() === ')') break
        if (peek() !== ',') unsupported('subtotal arguments')
        pos++
      }
      pos++
      const argc = rects.length
      // All arguments must retain the same height. Only compact batches
      // made entirely of verified calculated fields. Full coordinates stay
      // in review. Even the widest packed field must fit the worker limit.
      const height = filter.bottom - filter.top
      visibleRows ??= Array.from({ length: height }, (_, i) => filter.top + 1 + i).filter(r => !hidden.has(r))
      const visible = visibleRows
      if (!fitsSummaryRange(visible.length, widest, !!additional.length)) limit('range cells')
      const compact = additional.length && visible.length && rects.every(({ targetSheet, c0, c1 }) => {
        for (let col = c0; col <= c1; col++) {
          if (!visibleColumns.has(col) && !readCell({sheet: targetSheet, row: visible[0], col})?.column) return false
        }
        return true
      })
      if (filter.allRows && !compact) unsupported('calculated subtotal')
      const packed = compact ? visible.length : height
      if (!fitsSummaryRange(packed, widest, !!compact)) limit('range cells')
      for (const { targetSheet, r0, r1, c0, c1 } of rects) {
        const size = packed * (c1 - c0 + 1)
        // Only compact SUBTOTAL inputs are guaranteed to be references
        // to verified table formulas. Check each one below before reuse.
        if (compact) subtotalRefs = Math.min(rowLimits.subtotalRefs, subtotalRefs + size)
        if (totalOps + size + 2 > chainLimits.ops + subtotalRefs) limit('total ops')
        // Preserve row-major order and repetitions, even across overlaps.
        for (let i = 0; i < packed; i++) {
          const row = compact ? visible[i] : r0 + i
          for (let col = c0; col <= c1; col++) {
            if (!compact && hidden.has(row)) {
              pushOp(ops, { kind: 'ignored' })
              continue
            }
            const shared = compact && visibleColumns.get(col)?.[i]
            if (shared) {
              checkDepth(depth + 1 + nestedDepth[shared.index])
              pushOp(ops, shared)
              continue
            }
            emitCellRef({ sheet: targetSheet, row, col }, ops, depth, sheet, fn === 'counta' ? 'countaRange' : 'summaryRange')
            const input = ops[ops.length - 1]
            if (input.kind === 'ref') {
              if (affected[input.index]) unsupported('subtotal input')
              subtotalInputs.add(input.index)
            }
            if (compact) {
              if (input.kind !== 'ref' || cells[input.index].template === undefined) unsupported('table operand')
              if (!visibleColumns.has(col)) visibleColumns.set(col, [])
              visibleColumns.get(col)!.push(input)
            }
          }
        }
        pushOp(ops, { kind: 'range', first: { sheet: targetSheet, row: r0, col: c0 },
          last: { sheet: targetSheet, row: r1, col: c1 }, ...(packed < height || size > chainLimits.rangeCells ? { visibleRows: packed } : {}) })
      }
      pushOp(ops, widest > 1 || argc > 1 ? { kind: 'subtotal', code, argc } : { kind: 'subtotal', code })
    }

    function parseAggregate(kind: AggregateKind, depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      if (peek() === ')') unsupported('aggregate arguments')

      const maxArgs = aggregateMaxArgs(kind)
      // Where the values are when no optional argument is left out.
      const valueIndex = aggregateValueRange(kind, maxArgs)
      let argc = 0
      let firstKind: 'number' | 'text' | undefined
      let expectedShape: { height: number; width: number } | undefined
      let lastCriteriaKind: 'number' | 'text' | undefined

      while (true) {
        const argIndex = argc
        if (++argc > maxArgs) unsupported('aggregate arguments')
        const ch = peek()
        if (ch === ',' || ch === ')' || ch === '') unsupported('missing argument')

        if (aggregateRange(kind, argIndex)) {
          const isValueRange = argIndex === valueIndex
          const res = parseRangeArg(depth, undefined, isValueRange ? undefined : 'auto', expectedShape)
          expectedShape ??= res
          firstKind ??= res.kind
          if (!isValueRange) lastCriteriaKind = res.kind
        } else {
          const start = ops.length
          let critKind = parseLookupKey(depth, 'criterion')
          if (critKind === 'text') {
            const op = ops[start]
            if (op.kind !== 'lookupText') unsupported('aggregate criterion')
            const parsed = parseCriterion(op.value)
            if (!parsed) unsupported('aggregate criterion')
            critKind = typeof parsed.value === 'string' ? 'text' : 'number'
          }
          if (critKind !== lastCriteriaKind) unsupported('aggregate type')
        }

        const sep = peek()
        if (sep === ',') {
          pos++
          if (peek() === ')') unsupported('missing argument')
          continue
        }
        if (sep === ')') break
        unsupported('aggregate arguments')
      }
      pos++ // consume ')'
      if (!validAggregateArity(kind, argc)) unsupported('aggregate arguments')
      // Without its last argument, SUMIF or AVERAGEIF uses the criteria range.
      if (aggregateValueRange(kind, argc) === 0 && firstKind !== 'number') unsupported('aggregate type')
      pushOp(ops, { kind: 'aggregate', fn: kind, argc })
    }

    function parseMatch(depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      const ch = peek()
      if (ch === '' || ch === ',' || ch === ')') unsupported('missing argument')
      const keyKind = parseLookupKey(depth)
      if (peek() !== ',') unsupported('MATCH arguments')
      pos++
      parseRangeArg(depth, 'MATCH', keyKind === 'text' ? 'all' : undefined)
      if (peek() !== ',') unsupported('MATCH arguments')
      pos++
      skipSpaces()
      if (pos >= len || src[pos] !== '0') unsupported('MATCH mode')
      pos++
      if (peek() !== ')') unsupported('MATCH mode')
      pos++
      pushOp(ops, { kind: 'match' })
    }

    function parseVlookup(depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      const ch = peek()
      if (ch === '' || ch === ',' || ch === ')') unsupported('missing argument')
      const keyKind = parseLookupKey(depth)
      if (peek() !== ',') unsupported('VLOOKUP arguments')
      pos++
      const { width } = parseRangeArg(depth, undefined, keyKind === 'text' ? 'firstCol' : undefined)
      if (peek() !== ',') unsupported('VLOOKUP arguments')
      pos++
      skipSpaces()
      const colStart = pos
      if (pos >= len || src[pos]! < '1' || src[pos]! > '9') unsupported('VLOOKUP column')
      while (pos < len && isDigit(src[pos]!)) {
        pos++
        if (pos - colStart > 4) unsupported('VLOOKUP column')
      }
      if (pos < len && !isSpace(src[pos]!) && src[pos] !== ',') unsupported('VLOOKUP column')
      const column = Number(src.slice(colStart, pos))
      const minColumn = keyKind === 'text' ? 2 : 1
      if (!Number.isSafeInteger(column) || column < minColumn || column > width) unsupported('VLOOKUP column')
      if (peek() !== ',') unsupported('VLOOKUP arguments')
      pos++
      skipSpaces()
      if (pos < len && src[pos] === '0') {
        pos++
      } else {
        const modeStart = pos
        while (pos < len && /[A-Za-z]/.test(src[pos]!)) {
          pos++
          if (pos - modeStart > 5) unsupported('VLOOKUP mode')
        }
        if (src.slice(modeStart, pos).toUpperCase() !== 'FALSE') unsupported('VLOOKUP mode')
      }
      if (peek() !== ')') unsupported('VLOOKUP mode')
      pos++
      pushOp(ops, { kind: 'vlookup', column })
    }

    // The worker checks the positions, because they can depend on other results.
    function parseIndex(depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      const { width } = parseRangeArg(depth)
      let argc = 1
      while (peek() === ',') {
        if (++argc > 3) unsupported('INDEX arguments')
        pos++
        const ch = peek()
        if (ch === '' || ch === ',' || ch === ')') unsupported('missing argument')
        parseAdditive(depth)
      }
      if (peek() !== ')') unsupported('INDEX arguments')
      pos++
      if (argc !== 2 && argc !== 3) unsupported('INDEX arguments')
      if (argc === 2 && width !== 1) unsupported('INDEX column')
      pushOp(ops, { kind: 'index', argc })
    }

    function parseXlookupFallback(): number {
      const sign = peek()
      if (sign === '-' || sign === '+') pos++
      const ch = peek()
      if (!isDigit(ch) && ch !== '.') unsupported('XLOOKUP fallback')
      const value = parseNumber()
      const after = peek()
      if (after !== ',' && after !== ')') unsupported('XLOOKUP fallback')
      return sign === '-' && value !== 0 ? -value : value
    }

    function parseXlookup(depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      const ch = peek()
      if (ch === '' || ch === ',' || ch === ')') unsupported('missing argument')
      const keyKind = parseLookupKey(depth)
      if (peek() !== ',') unsupported('XLOOKUP arguments')
      pos++
      const shape = parseRangeArg(depth, 'XLOOKUP', keyKind === 'text' ? 'all' : undefined)
      if (peek() !== ',') unsupported('XLOOKUP arguments')
      pos++
      parseRangeArg(depth, 'XLOOKUP', undefined, shape)

      const op: Op = { kind: 'xlookup' }
      if (peek() === ',') {
        pos++
        op.fallback = parseXlookupFallback()
        // Only an exact match, searched from the first cell, is supported.
        for (const [literal, reason] of [['0', 'XLOOKUP mode'], ['1', 'XLOOKUP search']] as const) {
          if (peek() !== ',') break
          pos++
          if (peek() !== literal) unsupported(reason)
          pos++
          const after = peek()
          if (after !== ')' && (after !== ',' || literal === '1')) unsupported(reason)
        }
      }
      if (peek() !== ')') unsupported('XLOOKUP arguments')
      pos++
      pushOp(ops, op)
    }

    // One or more plain ranges. SUMPRODUCT needs them all to have one shape.
    function parseRangeList(fn: 'sumproduct' | SummaryKind, depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      const owner = fn.toUpperCase()
      if (peek() === ')') unsupported(`${owner} arguments`)
      const max = fn === 'sumproduct' ? MAX_PRODUCT_RANGES : MAX_SUMMARY_RANGES
      let argc = 0
      let shape: { height: number; width: number } | undefined
      while (true) {
        if (++argc > max) unsupported(`${owner} arguments`)
        const ch = peek()
        if (ch === '' || ch === ',' || ch === ')') unsupported('missing argument')
        if (fn === 'sumproduct') {
          const range = parseRangeArg(depth, undefined, undefined, shape, owner)
          shape ??= range
        } else {
          parseRangeArg(depth, undefined, 'summary')
        }
        // parseRangeArg stops only at ',' or ')'.
        if (src[pos++] === ')') break
      }
      pushOp(ops, fn === 'sumproduct' ? { kind: fn, argc } : { kind: 'summary', fn, argc })
    }

    // The worker checks the digits, because they can depend on other results.
    function parseRounding(fn: RoundingKind, depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (!compiling.has(ops) && ++totalCalls > chainLimits.calls) limit('UDF calls')
      for (const end of [',', ')']) {
        const ch = peek()
        if (ch === '' || ch === ',' || ch === ')') unsupported('missing argument')
        parseAdditive(depth)
        if (peek() !== end) unsupported(`${fn.toUpperCase()} arguments`)
        pos++
      }
      pushOp(ops, { kind: 'rounding', fn })
    }

    function parseSum(depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      if (peek() === ')') unsupported('empty SUM')
      let argCount = 0
      let termCount = 0
      while (true) {
        if (++argCount > chainLimits.args) limit('call arguments')
        const { targetSheet, r0, r1, c0, c1 } = parseRectRef('SUM')

        const area = (r1 - r0 + 1) * (c1 - c0 + 1)
        const neededOps = termCount === 0 ? 2 * area - 1 : 2 * area
        if (totalOps + neededOps > chainLimits.ops + subtotalRefs) limit('total ops')

        for (let r = r0; r <= r1; r++) {
          for (let c = c0; c <= c1; c++) {
            emitCellRef({ sheet: targetSheet, row: r, col: c }, ops, depth, sheet)
            if (termCount > 0) pushOp(ops, { kind: '+' })
            termCount++
          }
        }

        const sep = peek()
        if (sep === ',') {
          pos++
          if (peek() === ')') unsupported('SUM argument')
          continue
        }
        pos++ // consume ')'
        return
      }
    }

    function parseCall(name: string, depth: number): void {
      // '(' already consumed.
      checkDepth(depth)
      const upper = name.toUpperCase()
      if (upper === 'SUBTOTAL') return parseSubtotal(depth)
      if (upper === 'SUM') {
        parseSum(depth)
        return
      }
      if (upper === 'MATCH') {
        parseMatch(depth)
        return
      }
      if (upper === 'VLOOKUP') {
        parseVlookup(depth)
        return
      }
      if (upper === 'SUMPRODUCT') {
        parseRangeList('sumproduct', depth)
        return
      }
      if (upper === 'INDEX') {
        parseIndex(depth)
        return
      }
      const lower = name.toLowerCase()
      const rounding = roundingKinds.find(fn => fn === lower)
      if (rounding) {
        parseRounding(rounding, depth)
        return
      }
      const summary = summaryKinds.find(fn => fn === lower)
      if (summary) {
        parseRangeList(summary, depth)
        return
      }
      const plain = PREFIXED_FUNCTION_RE.exec(lower)?.[1] ?? lower
      if (plain === 'xlookup') {
        parseXlookup(depth)
        return
      }
      const aggregate = aggregateKinds.find(fn => fn === plain)
      if (aggregate) {
        parseAggregate(aggregate, depth)
        return
      }
      if (lower.startsWith('_xlfn.')) unsupported('function')

      const mod = resolve(name)
      if (mod === undefined || !Number.isInteger(mod) || mod < 0) {
        unsupported('function')
      }
      if (++totalCalls > chainLimits.calls) limit('UDF calls')
      udfCalls++

      let argc = 0
      if (peek() !== ')') {
        while (true) {
          const argIndex = argc
          if (++argc > chainLimits.args) limit('call arguments')
          const ch = peek()
          if (ch === ',' || ch === ')' || ch === '') unsupported('missing argument')
          if (isRange?.(mod, name, argIndex)) {
            parseRangeArg(depth)
          } else {
            parseAdditive(depth)
          }
          const sep = peek()
          if (sep === ',') {
            pos++
            if (peek() === ')') unsupported('missing argument')
            continue
          }
          if (sep === ')') break
          unsupported('call syntax')
        }
      }
      pos++ // consume ')'
      pushOp(ops, { kind: 'call', name, module: mod, argc })
    }

    function emitQualifiedCell(title: string, depth: number, use: KeyUse): void {
      const targetSheet = resolveSheetIndex(title)
      const cellToken = parseImmediateToken()
      if (!cellToken) unsupported('external reference')
      const after = peek()
      if (after === '!' || after === '[' || after === ']') unsupported('external reference')
      if (after === '(') unsupported('call syntax')
      if (after === ':') unsupported('range outside SUM')
      const addr = parseA1OnSheet(cellToken, targetSheet)
      if (!addr) unsupported('sheet reference')
      emitCellRef(addr, ops, depth, sheet, after === ',' || after === ')' ? use : 'scalar')
    }

    function parsePrimary(depth: number, use: KeyUse): void {
      const ch = peek()
      if (!ch) unsupported('formula syntax')

      if (ch === '(') {
        pos++
        if (peek() === ')') unsupported('empty parentheses')
        parseAdditive(depth + 1)
        if (peek() !== ')') unsupported('unclosed parenthesis')
        pos++
        return
      }

      if (isDigit(ch) || ch === '.') {
        pushOp(ops, { kind: 'number', value: parseNumber() })
        return
      }

      if (ch === '[' || ch === ']') {
        unsupported('external reference')
      }

      if (ch === "'") {
        const title = parseQuotedSheetTitle()
        if (pos >= len || src[pos] !== '!') unsupported('external reference')
        pos++
        emitQualifiedCell(title, depth, use)
        return
      }

      if (ch === '$' || IDENT_START_RE.test(ch)) {
        const token = parseImmediateToken()

        // Direct function call: no '$' in function name and '(' immediately follows.
        if (!token.includes('$') && pos < len && src[pos] === '(') {
          pos++
          parseCall(token, depth + 1)
          return
        }

        if (pos < len && src[pos] === '!') {
          if (!isUnquotedSheetToken(token)) unsupported('external reference')
          pos++
          emitQualifiedCell(token, depth, use)
          return
        }

        const after = peek()
        if (after === '!') unsupported('external reference')
        if (after === '[') unsupported('external reference')
        if (after === '(') unsupported('call syntax')

        if (after === ':') unsupported('range outside SUM')
        const addr = parseA1OnSheet(token, sheet)
        if (addr) {
          const capture = compiling.get(ops)
          if (capture) capture.fields.set(ops.length, { col: addr.col, depth: depth - capture.base })
          return emitCellRef(addr, ops, depth, sheet, after === ',' || after === ')' ? use : 'scalar')
        }
        const named = resolveNamedRange(token, sheet)
        if (!named) unsupported('identifier')
        if (named.first.row !== named.last.row || named.first.col !== named.last.col) {
          unsupported('named range outside SUM')
        }
        emitCellRef(named.first, ops, depth, sheet, after === ',' || after === ')' ? use : 'scalar')
        return
      }

      unsupported('formula syntax')
    }

    skipSpaces()
    if (pos >= len) unsupported('empty formula')
    parseAdditive(baseDepth, 'scalar', true)
    skipSpaces()
    if (pos < len) {
      const ch = src[pos]!
      if (ch === '!' || ch === '[' || ch === ']' || ch === "'") unsupported('external reference')
      unsupported('formula syntax')
    }
  }

  if (additional.length && !dependent) unsupported('batch mode')
  if (additional.length >= chainLimits.cells) limit('formula cells')
  const outputs = new Set<number>()
  for (const output of [target, ...additional]) {
    if (!Object.is(output.sheet, target.sheet) || !isValidCoordinate(output.row, output.col))
      unsupported('target coordinate')
    const info = readCell(output)
    if (info?.formula === undefined) unsupported('target formula')
    const index = planFormulaCell(output, info.formula, 1)
    if (outputs.has(index)) unsupported('duplicate output')
    if (filter?.allRows && !usesTableEdit[index]) unsupported('no edited input')
    if (filter && !affected[index]) unsupported('no filtered subtotal')
    if (additional.length && !affected[index]) unsupported('no edited input')
    outputs.add(index)
  }

  if (dependent && udfCalls) unsupported('dependent function')
  if (!dependent && udfCalls < 1) {
    unsupported('no UDF in chain')
  }

  const result: Chain = { cells }
  if (additional.length) result.outputs = [...outputs].sort((a, b) => a - b)
  if (subtotalInputs.size) result.subtotalInputs = [...subtotalInputs].map(index => cells[index].cell)
  if (externalInputs.length) result.externalInputs = externalInputs
  if (tableInputs.length) result.tableInputs = tableInputs
  return result
}
