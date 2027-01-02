/**
 * Puts the fresh result of a Python cell into the parsed workbook, and
 * recalculates the formulas that read it. Nothing here runs code: the values
 * come from a runner, through the caller, and are treated as any other cell
 * value from then on.
 *
 * A result that is a grid spills from its cell, as in Excel: down and to the
 * right, over empty cells only. If a cell in the way holds something else,
 * the Python cell shows `#SPILL!` and nothing is written beside it. What the
 * file saved as this cell's earlier spill is cleared first, so a smaller
 * fresh result does not leave old values around it.
 */
import type { XlsxCell, XlsxDocument, XlsxRow, XlsxSheet } from './types'
import { parseRef } from './parse'
import { parsePythonFormula } from './python'
import { noteWorkbookCellsChanged, recomputeDependents, type ChangedSheetRect } from './formula/workbook'
import { workbookValuePolicy } from './formula/value-policy'
import { columnToLetters } from './view/coordinates'

export type PythonValue = number | string | boolean | null | { error: string }
/** What a cell can be given. A picture or an object is not placed here: the cell keeps what the file saved. */
export type PythonPlacement =
  | { type: 'scalar'; value: PythonValue }
  | { type: 'grid'; rows: number; cols: number; values: PythonValue[][] }
  | { type: 'error'; error: string }

export interface PythonPlaced {
  /** False: the cell is not in the workbook, or is not a Python cell. Nothing was changed. */
  placed: boolean
  /** The grid did not fit, and the cell shows `#SPILL!`. */
  blocked?: true
  /** Cells were added to or taken from a sheet, here or by the recalculation: a caller's index of that sheet is stale. */
  reshaped: number[]
  /** Every sheet, by index, with a cell this changed: the cell's own, and those of the formulas recalculated. */
  changed: number[]
  /** Formulas recalculated because they read the cells this changed. */
  recomputed: number
}

const MAX_ROW = 1_048_576, MAX_COL = 16_384
type Rect = ChangedSheetRect['rect']

function rowOf(sheet: XlsxSheet, index: number, create: boolean): XlsxRow | undefined {
  // Rows are kept in order; a sheet read from a file is almost always dense, so look where the row would be first.
  const rows = sheet.rows
  let lo = 0, hi = rows.length
  while (lo < hi) { const mid = (lo + hi) >>> 1; if (rows[mid].index < index) lo = mid + 1; else hi = mid }
  if (lo < rows.length && rows[lo].index === index) return rows[lo]
  // A file may list its rows out of order: fall back to a scan before adding a second row with the same index.
  const found = rows.find(row => row.index === index)
  if (found || !create) return found
  const row: XlsxRow = { index, cells: [] }
  rows.splice(lo, 0, row)
  return row
}

/**
 * The rows `first` to `first + count - 1`, made where the sheet has none. One pass over the sheet's rows, however
 * many are made: a tall spill must not cost a search of the sheet per row. New rows go in order into a sheet whose
 * rows are in order, and at the end of one whose rows are not.
 */
function rowsFor(sheet: XlsxSheet, first: number, count: number): { rows: XlsxRow[]; added: boolean } {
  const all = sheet.rows, last = first + count - 1
  const have = new Map<number, XlsxRow>()
  let ordered = true
  for (let i = 0; i < all.length; i++) {
    const line = all[i]
    if (i > 0 && all[i - 1].index >= line.index) ordered = false
    if (line.index >= first && line.index <= last && !have.has(line.index)) have.set(line.index, line)
  }
  const rows: XlsxRow[] = [], made: XlsxRow[] = []
  for (let index = first; index <= last; index++) {
    let line = have.get(index)
    if (!line) { line = { index, cells: [] }; made.push(line) }
    rows.push(line)
  }
  if (made.length === 0) return { rows, added: false }
  if (!ordered) { for (const line of made) all.push(line); return { rows, added: true } }
  const merged: XlsxRow[] = []
  let a = 0, b = 0
  while (a < all.length || b < made.length) merged.push(b >= made.length || (a < all.length && all[a].index < made[b].index) ? all[a++] : made[b++])
  all.length = 0
  for (const line of merged) all.push(line)
  return { rows, added: true }
}

function cellOf(row: XlsxRow | undefined, col: number): XlsxCell | undefined {
  return row?.cells.find(cell => cell.col === col)
}

function write(cell: XlsxCell, value: PythonValue): void {
  if (value !== null && typeof value === 'object') { cell.value = value.error; cell.valueIsError = true }
  else { cell.value = value; if (cell.valueIsError !== undefined) cell.valueIsError = false }
  cell.hasCachedValue = true
}

/** The saved spill of a cell: the rectangle its `arrayRef` names, when the cell is its top left corner. */
function savedSpill(cell: XlsxCell): Rect | undefined {
  if (!cell.arrayRef) return undefined
  const [from, to = from] = cell.arrayRef.split(':')
  let a: [number, number], b: [number, number]
  try { a = parseRef(from); b = parseRef(to) } catch { return undefined }
  if (![...a, ...b].every(Number.isInteger) || a[0] !== cell.row || a[1] !== cell.col || b[0] < a[0] || b[1] < a[1]) return undefined
  return { minRow: a[0], minCol: a[1], maxRow: b[0], maxCol: b[1] }
}

const holdsSomething = (cell: XlsxCell | undefined) => cell !== undefined && (cell.formula !== undefined || cell.sharedFormula !== undefined || (cell.value !== null && cell.value !== ''))
const inside = (rect: Rect | undefined, row: number, col: number) => rect !== undefined && row >= rect.minRow && row <= rect.maxRow && col >= rect.minCol && col <= rect.maxCol

/**
 * Gives the Python cell at `ref` of sheet `sheetIndex` its fresh result. The workbook must have been read with its
 * formulas evaluated: under the saved-values policy nothing can be recalculated, and the call throws.
 */
export function placePythonResult(doc: XlsxDocument, sheetIndex: number, ref: string, fresh: PythonPlacement): PythonPlaced {
  if (workbookValuePolicy(doc) === 'cached') throw new RangeError('This workbook shows saved values only; a fresh Python result cannot be placed in it')
  const sheet = doc.sheets[sheetIndex]
  const none: PythonPlaced = { placed: false, reshaped: [], changed: [], recomputed: 0 }
  if (!sheet) return none
  let at: [number, number]
  try { at = parseRef(ref) } catch { return none }
  const [row, col] = at
  const anchor = cellOf(rowOf(sheet, row, false), col)
  // `parseRef` reads what it can of any text: only the cell that is named exactly is this cell.
  if (!anchor || anchor.ref !== ref || anchor.formula === undefined || !parsePythonFormula(anchor.formula)) return none

  const before = savedSpill(anchor)
  let reshaped = false, blocked = false
  let grid = fresh.type === 'grid' ? fresh : undefined
  // One value is one cell, whatever shape it came in.
  if (grid && grid.rows === 1 && grid.cols === 1) { fresh = { type: 'scalar', value: grid.values[0]?.[0] ?? null }; grid = undefined }

  if (grid) {
    const fits = grid.rows >= 1 && grid.cols >= 1 && row + grid.rows <= MAX_ROW && col + grid.cols <= MAX_COL && grid.values.length === grid.rows && grid.values.every(line => line.length === grid!.cols)
    const after: Rect = { minRow: row, minCol: col, maxRow: row + grid.rows - 1, maxCol: col + grid.cols - 1 }
    // In the way: a cell of the new rectangle that holds something and was not this cell's own earlier spill, or a merged area.
    const inTheWay = () => {
      if (sheet.mergeRanges?.some(m => m.minRow <= after.maxRow && m.maxRow >= after.minRow && m.minCol <= after.maxCol && m.maxCol >= after.minCol)) return true
      for (const line of sheet.rows) {
        if (line.index < after.minRow || line.index > after.maxRow) continue
        for (const cell of line.cells) if (cell !== anchor && cell.col >= after.minCol && cell.col <= after.maxCol && holdsSomething(cell) && !(inside(before, cell.row, cell.col) && cell.formula === undefined && cell.sharedFormula === undefined)) return true
      }
      return false
    }
    if (!fits || inTheWay()) blocked = true
    else {
      clearSpill(sheet, anchor, before, after)
      const lines = rowsFor(sheet, row, grid.rows)
      if (lines.added) reshaped = true
      for (let r = 0; r < grid.rows; r++) {
        const line = lines.rows[r]
        // The row's cells are looked up once, and the cells the spill makes are put among them in one pass: a wide
        // spill over a row that already has cells must not cost a search of the row per cell.
        const have = new Map<number, XlsxCell>()
        let ordered = true
        for (let i = 0; i < line.cells.length; i++) {
          const cell = line.cells[i]
          if (i > 0 && line.cells[i - 1].col >= cell.col) ordered = false
          if (!have.has(cell.col)) have.set(cell.col, cell)
        }
        const made: XlsxCell[] = []
        for (let c = 0; c < grid.cols; c++) {
          let cell = r === 0 && c === 0 ? anchor : have.get(col + c)
          if (!cell) {
            cell = { ref: `${columnToLetters(col + c)}${row + r + 1}`, row: row + r, col: col + c, value: null, styleIndex: 0 }
            made.push(cell)
          }
          write(cell, grid.values[r][c])
        }
        if (made.length === 0) continue
        reshaped = true
        if (line.cells.length === 0 || !ordered) { for (const cell of made) line.cells.push(cell); continue }
        const merged: XlsxCell[] = []
        let i = 0, j = 0
        while (i < line.cells.length || j < made.length) merged.push(j >= made.length || (i < line.cells.length && line.cells[i].col < made[j].col) ? line.cells[i++] : made[j++])
        line.cells = merged
      }
      anchor.arrayRef = `${anchor.ref}:${columnToLetters(after.maxCol)}${after.maxRow + 1}`
      anchor.dynamicArray = true
    }
  }
  if (!grid || blocked) {
    clearSpill(sheet, anchor, before, undefined)
    delete anchor.arrayRef
    write(anchor, blocked ? { error: '#SPILL!' } : fresh.type === 'error' ? { error: fresh.error } : fresh.type === 'scalar' ? fresh.value : null)
  }

  // A picture the file saved for this cell showed its old result: it goes with it. (A fresh picture is not placed
  // here at all, so a cell that still returns one keeps what the file saved.)
  const picture = `python/${anchor.ref}`
  if (sheet.drawings?.some(drawing => drawing.source?.treePath === picture)) sheet.drawings = sheet.drawings.filter(drawing => drawing.source?.treePath !== picture)
  if (sheet.drawingAnchors?.records.some(record => record.id === picture)) sheet.drawingAnchors.records = sheet.drawingAnchors.records.filter(record => record.id !== picture)

  noteWorkbookCellsChanged(doc)
  const changed: Rect = {
    minRow: row, minCol: col,
    maxRow: Math.max(row, before?.maxRow ?? row, grid && !blocked ? row + grid.rows - 1 : row),
    maxCol: Math.max(col, before?.maxCol ?? col, grid && !blocked ? col + grid.cols - 1 : col),
  }
  const out = recomputeDependents(doc, [{ sheetId: sheetIndex, rect: changed }])
  const sheets = new Set<number>(out.spillSheets ?? [])
  if (reshaped) sheets.add(sheetIndex)
  return { placed: true, ...(blocked ? { blocked: true as const } : {}), reshaped: [...sheets], changed: [...new Set([sheetIndex, ...out.sheets, ...(out.spillSheets ?? [])])], recomputed: out.recomputed }
}

/** Empties what the file saved as the cell's spill, outside the rectangle the fresh result fills. The cells stay, with their styles. */
function clearSpill(sheet: XlsxSheet, anchor: XlsxCell, before: Rect | undefined, keep: Rect | undefined): void {
  if (!before) return
  for (const line of sheet.rows) {
    if (line.index < before.minRow || line.index > before.maxRow) continue
    for (const cell of line.cells) {
      if (cell === anchor || cell.col < before.minCol || cell.col > before.maxCol || cell.formula !== undefined || cell.sharedFormula !== undefined || inside(keep, cell.row, cell.col)) continue
      cell.value = null
      delete cell.hasCachedValue
      delete cell.valueIsError
    }
  }
}
