import { expect, test } from 'bun:test'
import { cfExplicitBounds } from '../../src/xlsx/cfLoader'
import { DEFAULT_COLUMN_METRICS, columnWidthPx } from '../../src/xlsx/columnWidth'
import { computeMetrics, type GridMetrics, type StaticExportLimit } from '../../src/xlsx/render'
import { regionStylesFor } from '../../src/xlsx/tableStyleLoader'
import type { RegionStyleLayer } from '../../src/xlsx/tableStyles/regionLayer'
import type { XlsxCell, XlsxDrawing, XlsxMergeRange, XlsxRow, XlsxSheet } from '../../src/xlsx/types'
import type { WorkerDiagnostic } from '../../src/xlsx/view/contracts'
import { isValidCoordinate } from '../../src/xlsx/view/coordinates'
import { drawingExtent } from '../../src/xlsx/view/sheetCells'

// Large-open-speed C2: `computeMetrics` must return exactly what it did before it walked the rows fewer times.
// `frozenComputeMetrics` and its private helpers are `src/xlsx/render.ts` and `cellSourceRow` at 300527d6
// (the Task 2 head), verbatim except for the `frozen` prefix.
const DEFAULT_ROW_PX = 20
const MAX_GRID_COLS = 4096
const MAX_GRID_ROWS = 16384
const MAX_DECLARED_COL_SLACK = 64
const MAX_RASTER_SIDE = 16384
const MAX_RASTER_BYTES = 64 * 1024 * 1024
const MAX_DRAWING_SIDE = MAX_RASTER_SIDE
const MAX_DRAWING_AREA = MAX_RASTER_BYTES / 4

const EXPLICIT_REF = /^[A-Z]+\d+$/
function frozenCellSourceRow(row: XlsxRow, cell: XlsxCell): number {
  return EXPLICIT_REF.test(cell.ref) ? cell.row : row.index
}
function frozenValidMerge(r: XlsxMergeRange): boolean {
  return isValidCoordinate(r.minRow, r.minCol) && isValidCoordinate(r.maxRow, r.maxCol) && r.minRow <= r.maxRow && r.minCol <= r.maxCol
}
function frozenGridCoverageLimits(sheet: XlsxSheet, rows: number, cols: number): StaticExportLimit[] {
  let maxRow = -1, maxCol = -1
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const source = frozenCellSourceRow(row, cell)
      if (!Number.isSafeInteger(source) || source < 0) continue
      maxRow = Math.max(maxRow, source)
      if (Number.isSafeInteger(cell.col) && cell.col >= 0) maxCol = Math.max(maxCol, cell.col)
    }
  }
  for (const r of sheet.mergeRanges ?? []) {
    if (frozenValidMerge(r)) { maxRow = Math.max(maxRow, r.maxRow); maxCol = Math.max(maxCol, r.maxCol) }
  }
  for (const rect of regionStylesFor(sheet)?.rects ?? []) {
    maxRow = Math.max(maxRow, Math.min(rows - 1, rect.maxRow))
    maxCol = Math.max(maxCol, Math.min(cols - 1, rect.maxCol))
  }
  for (const [row, columns] of sheet.resolvedSparklines ?? []) {
    for (const col of columns.keys()) {
      if (!isValidCoordinate(row, col)) continue
      maxRow = Math.max(maxRow, row); maxCol = Math.max(maxCol, col)
    }
  }
  const limits: StaticExportLimit[] = []
  if (maxRow + 1 > rows) limits.push({ code: 'large-export-limit', resource: 'rows', requested: maxRow + 1, limit: rows, message: `Row ${maxRow + 1} is beyond the ${rows}-row static grid; render a bounded viewport instead` })
  if (maxCol + 1 > cols) limits.push({ code: 'large-export-limit', resource: 'cols', requested: maxCol + 1, limit: cols, message: `Column ${maxCol + 1} is beyond the ${cols}-column static grid; render a bounded viewport instead` })
  return limits
}
function frozenRasterLimits(width: number, height: number): StaticExportLimit[] {
  const w = Math.ceil(width), h = Math.ceil(height)
  const limits: StaticExportLimit[] = []
  const side = Math.max(w, h)
  if (side > MAX_RASTER_SIDE) limits.push({ code: 'large-export-limit', resource: 'pixels', requested: side, limit: MAX_RASTER_SIDE, message: `A ${w}x${h}px sheet image exceeds the ${MAX_RASTER_SIDE}px static raster side; render a bounded viewport instead` })
  if (w * h * 4 > MAX_RASTER_BYTES) limits.push({ code: 'large-export-limit', resource: 'raster-bytes', requested: w * h * 4, limit: MAX_RASTER_BYTES, message: `A ${w}x${h}px sheet image needs ${w * h * 4} bytes, over the ${MAX_RASTER_BYTES}-byte static raster budget` })
  return limits
}
function frozenTransformedDrawingBounds(nodes: XlsxDrawing[]): { right: number; bottom: number } {
  const extent = drawingExtent(nodes)
  return { right: Math.max(0, extent.right), bottom: Math.max(0, extent.bottom) }
}
function frozenCfExpansion(sheet: XlsxSheet, maxRow: number, maxCol: number) {
  let row = 0, col = 0
  for (const r of sheet.rows) { row = Math.max(row, r.index); for (const c of r.cells) { row = Math.max(row, frozenCellSourceRow(r, c)); col = Math.max(col, c.col) } }
  for (const m of sheet.mergeRanges ?? []) if (frozenValidMerge(m)) { row = Math.max(row, m.maxRow); col = Math.max(col, m.maxCol) }
  for (const r of regionStylesFor(sheet)?.rects ?? []) { row = Math.max(row, Math.min(MAX_GRID_ROWS - 1, r.maxRow)); col = Math.max(col, Math.min(MAX_GRID_COLS - 1, r.maxCol)) }
  const declared = sheet.cols.reduce((n, c) => Math.max(n, c.max), col)
  if (declared <= col + MAX_DECLARED_COL_SLACK) col = declared
  for (const [r, cs] of sheet.resolvedSparklines ?? []) { row = Math.max(row, r); for (const c of cs.keys()) col = Math.max(col, c) }
  return { rows: maxRow > row, cols: maxCol > col }
}
function frozenCfRasterLimits(sheet: XlsxSheet, row: number, col: number, width: number, height: number): StaticExportLimit[] {
  const expanded = frozenCfExpansion(sheet, row, col)
  return frozenRasterLimits(width, height).filter(limit => limit.resource === 'raster-bytes'
    ? expanded.rows || expanded.cols
    : (expanded.rows && height > MAX_RASTER_SIDE) || (expanded.cols && width > MAX_RASTER_SIDE))
}
function frozenComputeMetrics(sheet: XlsxSheet): GridMetrics {
  const merges = (sheet.mergeRanges ?? []).filter(frozenValidMerge)
  let dataMaxCol = 0
  for (const row of sheet.rows) for (const c of row.cells) dataMaxCol = Math.max(dataMaxCol, c.col)
  for (const r of merges) dataMaxCol = Math.max(dataMaxCol, r.maxCol)
  const styleRegions = regionStylesFor(sheet)?.rects ?? []
  for (const rect of styleRegions) dataMaxCol = Math.max(dataMaxCol, Math.min(MAX_GRID_COLS - 1, rect.maxCol))
  for (const [row, columns] of sheet.resolvedSparklines ?? []) {
    for (const col of columns.keys()) if (isValidCoordinate(row, col)) dataMaxCol = Math.max(dataMaxCol, col)
  }
  const cfBounds = cfExplicitBounds(sheet)
  let maxCol = dataMaxCol
  if (cfBounds && sheet.rows.length === 0) {
    maxCol = Math.max(maxCol, cfBounds.c1)
  }
  const drawing = !!sheet.drawings?.length
  const declaredMax = sheet.cols.reduce((m, c) => drawing && !Number.isSafeInteger(c.max) ? m : Math.max(m, c.max), maxCol)
  const gridMax = declaredMax > maxCol + MAX_DECLARED_COL_SLACK ? maxCol : declaredMax
  const nCols = Math.min(Math.max(gridMax + 1, (drawing ? (sheet.drawingMarkers?.maxCol ?? 0) + 1 : 1), 1), MAX_GRID_COLS)
  const columns = sheet.columnMetrics ?? DEFAULT_COLUMN_METRICS
  const colWidthsPx = new Array<number>(nCols).fill(columns.defaultWidthPx)
  for (const spec of sheet.cols) {
    if (spec.widthChars !== undefined || spec.hidden) {
      const w = spec.hidden ? 0 : drawing && (spec.widthChars === undefined || !Number.isFinite(spec.widthChars) || spec.widthChars < 0) ? columns.defaultWidthPx : columnWidthPx(spec.widthChars!, columns.maxDigitWidthPx)
      for (let c = Math.max(0, spec.min); c <= spec.max && c < nCols; c++) colWidthsPx[c] = w
    }
  }
  const diagnostics: WorkerDiagnostic[] = []
  let dataMaxRow = 0, inconsistent = 0
  for (const row of sheet.rows) if (!drawing || Number.isSafeInteger(row.index) && row.index >= 0) dataMaxRow = Math.max(row.index, dataMaxRow)
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const source = frozenCellSourceRow(row, cell)
      if (source === row.index || !Number.isSafeInteger(source) || source < 0) continue
      inconsistent++
      dataMaxRow = Math.max(dataMaxRow, source)
    }
  }
  if (inconsistent) diagnostics.push({ code: 'inconsistent-row-coordinate', message: `${inconsistent} cell(s) carry a reference outside their row record; placed by the cell reference` })
  for (const r of merges) dataMaxRow = Math.max(dataMaxRow, r.maxRow)
  for (const rect of styleRegions) dataMaxRow = Math.max(dataMaxRow, Math.min(MAX_GRID_ROWS - 1, rect.maxRow))
  for (const [row, columns] of sheet.resolvedSparklines ?? []) {
    for (const col of columns.keys()) {
      if (isValidCoordinate(row, col)) { dataMaxRow = Math.max(dataMaxRow, row); break }
    }
  }
  let maxRow = dataMaxRow
  if (cfBounds && sheet.rows.length === 0) {
    maxRow = Math.max(maxRow, cfBounds.r1)
  }
  const nRows = Math.min(Math.max(maxRow + 1, drawing ? (sheet.drawingMarkers?.maxRow ?? 0) + 1 : 1), MAX_GRID_ROWS)
  const rowHeightsPx = new Array<number>(nRows).fill(DEFAULT_ROW_PX)
  const rowHidden = new Map<number, boolean>()
  for (const row of sheet.rows) rowHidden.set(row.index, (rowHidden.get(row.index) ?? true) && row.hidden === true)
  const conflicting = new Set(sheet.rows.filter(row => row.hidden === true && rowHidden.get(row.index) === false).map(row => row.index))
  if (conflicting.size) diagnostics.push({ code: 'conflicting-row-metadata', message: `${conflicting.size} row index(es) carry both hidden and visible records; kept visible` })
  for (const row of sheet.rows) {
    if (row.index >= 0 && row.index < nRows) {
      if (rowHidden.get(row.index)) rowHeightsPx[row.index] = 0
      else if (row.heightPt !== undefined) rowHeightsPx[row.index] = drawing && (!Number.isFinite(row.heightPt) || row.heightPt < 0) ? DEFAULT_ROW_PX : Math.round(row.heightPt * (96 / 72))
    }
  }
  const gridWidth = colWidthsPx.reduce((a, b) => a + b, 0), gridHeight = rowHeightsPx.reduce((a, b) => a + b, 0)
  const extras = (raster: StaticExportLimit[]) => {
    const exportLimits = [...frozenGridCoverageLimits(sheet, nRows, nCols), ...raster]
    return {
      ...(exportLimits.length ? { exportLimits } : {}),
      ...(diagnostics.length ? { diagnostics } : {}),
    }
  }
  const clippedStyleRegions = styleRegions.filter(rect => rect.maxRow >= MAX_GRID_ROWS || rect.maxCol >= MAX_GRID_COLS)
  if (clippedStyleRegions.length) diagnostics.push({
    code: 'table-style-region-clipped',
    message: `${clippedStyleRegions.length} resolved table style region(s) extend beyond the static grid and were clipped to ${MAX_GRID_ROWS} rows by ${MAX_GRID_COLS} columns`,
  })
  if (!drawing) return { colWidthsPx, rowHeightsPx, widthPx: gridWidth, heightPx: gridHeight, ...extras(cfBounds ? frozenCfRasterLimits(sheet, maxRow, maxCol, gridWidth, gridHeight) : []) }
  const visual = frozenTransformedDrawingBounds(sheet.drawings!)
  const requested = { right: Math.max(gridWidth, visual.right), bottom: Math.max(gridHeight, visual.bottom) }
  let width = Math.max(1, Math.min(MAX_DRAWING_SIDE, Math.ceil(requested.right)))
  let height = Math.max(1, Math.min(MAX_DRAWING_SIDE, Math.ceil(requested.bottom)))
  if (width * height > MAX_DRAWING_AREA) height = Math.max(1, Math.floor(MAX_DRAWING_AREA / width))
  return {
    colWidthsPx,
    rowHeightsPx,
    widthPx: width,
    heightPx: height,
    requestedDrawingBounds: requested,
    retainedDrawingBounds: { right: width, bottom: height },
    ...extras(frozenRasterLimits(requested.right, requested.bottom)),
  }
}

const COLS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'
const colName = (col: number): string => {
  let s = '', n = col + 1
  while (n > 0) { const m = (n - 1) % 26; s = COLS[m] + s; n = Math.floor((n - 1) / 26) }
  return s
}
const cell = (row: number, col: number, ref = `${colName(col)}${row + 1}`): XlsxCell => ({ ref, row, col, value: row * 100 + col, styleIndex: 0 })
const row = (index: number, cols: number[], extra: Partial<XlsxRow> = {}): XlsxRow => ({ index, cells: cols.map((c) => cell(index, c)), ...extra })
const sheetOf = (extra: Partial<XlsxSheet>): XlsxSheet => ({ name: 'S', rows: [], cols: [], merges: [], mergeRanges: [], ...extra })
const cf = (firstRow: number, lastRow: number, firstCol: number, lastCol: number) =>
  ({ rules: [{ ranges: [{ firstRow, lastRow, firstCol, lastCol }] }], diagnostics: [] }) as unknown as XlsxSheet['conditionalFormatting']
const regions = (rects: { minRow: number; maxRow: number; minCol: number; maxCol: number }[]): Partial<XlsxSheet> =>
  ({ regionStyles: { rects, retainedBytes: 0 } as unknown as RegionStyleLayer, regionStylesResolved: true })
const sparklines = (entries: [number, number[]][]): XlsxSheet['resolvedSparklines'] =>
  new Map(entries.map(([r, cs]) => [r, new Map(cs.map((c) => [c, {}]))])) as unknown as XlsxSheet['resolvedSparklines']
const picture = (xEmu: number, yEmu: number, widthEmu: number, heightEmu: number) =>
  ({ kind: 'picture', xEmu, yEmu, widthEmu, heightEmu }) as unknown as XlsxDrawing

const diagCodes = (m: GridMetrics) => (m.diagnostics ?? []).map((d) => d.code)
const limitResources = (m: GridMetrics) => (m.exportLimits ?? []).map((l) => l.resource)

interface Case { name: string; sheet: () => XlsxSheet; check: (m: GridMetrics) => void }
const cases: Case[] = [
  {
    name: 'duplicate row records for one index, one hidden and one visible',
    sheet: () => sheetOf({ rows: [row(0, [0]), row(2, [0, 1], { hidden: true }), row(2, [2], { heightPt: 30 }), row(4, [0])] }),
    check: (m) => { expect(diagCodes(m)).toEqual(['conflicting-row-metadata']); expect(m.rowHeightsPx[2]).toBe(40) },
  },
  {
    name: 'all duplicates hidden',
    sheet: () => sheetOf({ rows: [row(1, [0], { hidden: true, heightPt: 30 }), row(1, [1], { hidden: true }), row(3, [0])] }),
    check: (m) => { expect(m.diagnostics).toBeUndefined(); expect(m.rowHeightsPx[1]).toBe(0) },
  },
  {
    name: 'hidden rows without duplicates',
    sheet: () => sheetOf({ rows: [row(0, [0]), row(1, [0], { hidden: true }), row(5, [1], { hidden: true, heightPt: 12 })] }),
    check: (m) => { expect(m.rowHeightsPx[1]).toBe(0); expect(m.rowHeightsPx[5]).toBe(0); expect(m.rowHeightsPx.length).toBe(6) },
  },
  {
    name: 'duplicates with different heights, none hidden',
    sheet: () => sheetOf({ rows: [row(2, [0], { heightPt: 30 }), row(2, [1], { heightPt: 45 }), row(2, [2])] }),
    check: (m) => { expect(m.diagnostics).toBeUndefined(); expect(m.rowHeightsPx[2]).toBe(60) },
  },
  {
    name: 'a cell whose ref names another row',
    sheet: () => sheetOf({ rows: [row(0, [0]), { index: 0, cells: [cell(20, 3)] }, { index: 4, cells: [cell(4, 0), cell(-1, 1, 'B0x')] }] }),
    check: (m) => { expect(diagCodes(m)).toEqual(['inconsistent-row-coordinate']); expect(m.rowHeightsPx.length).toBe(21) },
  },
  {
    name: 'a cell row unlike its record under a non-explicit ref',
    sheet: () => sheetOf({ rows: [{ index: 3, cells: [cell(40, 2, '$C$41'), cell(50, 1, 'R51C2')] }] }),
    check: (m) => { expect(m.diagnostics).toBeUndefined(); expect(m.rowHeightsPx.length).toBe(4) },
  },
  {
    name: 'a cell past the static grid',
    sheet: () => sheetOf({ rows: [row(0, [0]), { index: 0, cells: [cell(20000, 5000)] }] }),
    check: (m) => { expect(limitResources(m)).toEqual(['rows', 'cols']); expect(diagCodes(m)).toEqual(['inconsistent-row-coordinate']) },
  },
  {
    name: "a drawing sheet with a cols max of Infinity and a row index of -1",
    sheet: () => sheetOf({
      rows: [row(-1, [0]), row(3, [1], { heightPt: -5 }), row(6, [0], { heightPt: Number.NaN })],
      cols: [{ min: 0, max: Infinity, widthChars: 12 }, { min: 2, max: 2, widthChars: -1 }],
      drawings: [picture(0, 0, 9525 * 2000, 9525 * 1500)],
      drawingMarkers: { maxCol: 4, maxRow: 9 },
    }),
    check: (m) => { expect(m.rowHeightsPx.length).toBe(10); expect(m.requestedDrawingBounds).toEqual({ right: 2000, bottom: 1500 }) },
  },
  {
    name: 'zero rows with CF bounds',
    sheet: () => sheetOf({ conditionalFormatting: cf(4, 9000, 1, 300) }),
    check: (m) => { expect(m.rowHeightsPx.length).toBe(9001); expect(m.colWidthsPx.length).toBe(301); expect(limitResources(m)).toContain('raster-bytes') },
  },
  {
    name: 'CF bounds over populated rows',
    sheet: () => sheetOf({ rows: [row(0, [0, 1]), row(9, [2])], conditionalFormatting: cf(0, 50, 0, 10) }),
    check: (m) => { expect(m.rowHeightsPx.length).toBe(10); expect(m.exportLimits).toBeUndefined() },
  },
  {
    name: 'merges past the data',
    sheet: () => sheetOf({ rows: [row(0, [0])], mergeRanges: [{ minRow: 2, maxRow: 30, minCol: 1, maxCol: 12 }, { minRow: 5, maxRow: 4, minCol: 0, maxCol: 90 }] }),
    check: (m) => { expect(m.rowHeightsPx.length).toBe(31); expect(m.colWidthsPx.length).toBe(13) },
  },
  {
    name: 'style regions and sparklines past the data',
    sheet: () => sheetOf({
      rows: [row(0, [0])],
      ...regions([{ minRow: 0, maxRow: 40, minCol: 0, maxCol: 7 }, { minRow: 0, maxRow: 20000, minCol: 0, maxCol: 2 }]),
      resolvedSparklines: sparklines([[60, [9]], [70, [-1, 3]], [-2, [50]]]),
    }),
    check: (m) => { expect(diagCodes(m)).toEqual(['table-style-region-clipped']); expect(m.rowHeightsPx.length).toBe(16384); expect(m.colWidthsPx.length).toBe(10) },
  },
  {
    name: 'a declared column range much wider than the used range',
    sheet: () => sheetOf({ rows: [row(0, [0, 2]), row(9, [1])], cols: [{ min: 0, max: 1024, widthChars: 9 }, { min: 1, max: 1, hidden: true }] }),
    check: (m) => { expect(m.colWidthsPx.length).toBe(3); expect(m.colWidthsPx[1]).toBe(0) },
  },
  {
    name: 'a declared column range modestly wider than the used range',
    sheet: () => sheetOf({ rows: [row(0, [0])], cols: [{ min: 0, max: 40, widthChars: 9 }] }),
    check: (m) => { expect(m.colWidthsPx.length).toBe(41) },
  },
]

test('computeMetrics matches the frozen copy on hand-built edge sheets', () => {
  for (const c of cases) {
    const want = frozenComputeMetrics(c.sheet())
    c.check(want)
    expect({ name: c.name, metrics: computeMetrics(c.sheet()) }).toEqual({ name: c.name, metrics: want })
  }
})
