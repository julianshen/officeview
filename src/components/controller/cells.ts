/**
 * Reads a rectangle of a resident sheet model as the person sees it: visible, non-empty cells in row-major order,
 * each with its displayed text (the cell style under the sheet's table/pivot region layer, as the painter applies it),
 * and the formula cells whose value is unavailable.
 * Lazy: only controllers import it.
 */
import { cellDisplayText, regionStyledCell } from '../../xlsx/render'
import { regionStylesFor } from '../../xlsx/tableStyleLoader'
import type { XlsxCell, XlsxSheet } from '../../xlsx/types'
import { formatA1, parseA1Range, type SourceRect } from '../../xlsx/view/coordinates'
import type { ViewerCells } from './types'

/** The most non-empty cells one `cells` call returns; beyond it the result is `truncated`. */
export const CELLS_MAX = 5000

/** The rectangle of an A1 cell or range reference, or undefined when it is not one. */
export const rangeOf = (range: string): SourceRect | undefined => parseA1Range(range.trim())

export const rangeText = (r: SourceRect): string => {
  const from = formatA1({ row: r.r0, col: r.c0 })
  return r.r0 === r.r1 && r.c0 === r.c1 ? from : `${from}:${formatA1({ row: r.r1, col: r.c1 })}`
}

export function readCells(sheet: XlsxSheet, r: SourceRect): ViewerCells {
  // A row index is hidden only when every record for it is, as the painter collapses it.
  const hiddenRows = new Map<number, boolean>()
  for (const row of sheet.rows) hiddenRows.set(row.index, (hiddenRows.get(row.index) ?? true) && row.hidden === true)
  const hiddenCols = sheet.cols.filter((c) => c.hidden)
  const colHidden = (col: number) => hiddenCols.some((c) => col >= c.min && col <= c.max)
  const inside: XlsxCell[] = []
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      if (cell.row < r.r0 || cell.row > r.r1 || cell.col < r.c0 || cell.col > r.c1) continue
      if (hiddenRows.get(cell.row) || colHidden(cell.col)) continue
      inside.push(cell)
    }
  }
  inside.sort((a, b) => a.row - b.row || a.col - b.col)
  const layer = regionStylesFor(sheet)
  const cells: ViewerCells['cells'] = []
  // Formula cells with no saved or computed value: listed, never read as empty. They count toward CELLS_MAX.
  const unavailable: string[] = []
  let truncated = false
  for (const cell of inside) {
    const missing = cell.formula !== undefined && cell.value === null && cell.hasCachedValue === false
    const text = missing ? '' : cellDisplayText(sheet, regionStyledCell(layer, cell))
    if (!missing && !text) continue
    if (cells.length + unavailable.length === CELLS_MAX) { truncated = true; break }
    const ref = formatA1({ row: cell.row, col: cell.col })
    if (missing) unavailable.push(ref)
    else cells.push({ ref, text })
  }
  return { sheet: sheet.name, range: rangeText(r), cells, ...(unavailable.length ? { unavailable } : {}), truncated }
}
