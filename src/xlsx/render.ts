import { cfExplicitBounds } from './cfLoader'
/**
 * XLSX rendering: paint sheets as a grid onto a canvas 2D context.
 * Layout mimics Excel defaults: default col width 8.43 chars (~64px), row
 * height 15pt (20px). Cell geometry is fixed; no reflow needed.
 */
import type { XlsxCell, XlsxCellStyle, XlsxDrawing, XlsxMergeRange, XlsxRow, XlsxSheet } from './types'
import type { PptxTextBody } from '../pptx/types'
import { layoutTextBody, type MeasureText, type TextLayout } from '../drawing/text-layout'
import { resolveColor } from '../core/color'
import { paintWatermark, type ResolvedWatermark, type WatermarkOptions } from '../core/watermark'
import { paintScene } from '../drawing/scene-paint'
import { resolveMathAlternate } from '../drawing/math-alternates'
import type { MathContextLike } from '../core/math-types'
import { paintDrawingContent } from '../drawing/content-paint'
import type { ContentPaintAssets } from '../drawing/content'
import { createTextBodyMeasurer, paintTextBody } from '../drawing/text-paint'
import { graphemes, PAINT_DECORATION, RECORD_GROUP, RECORD_TEXT, type TextRecordingContext } from '../core/text-recording'
import { isFormulaError, isEvaluationError } from './formula/evaluator'
import { formatCommon, numericSectionIsText, type FormatAllocation } from './formula/format'
import { BUILTIN_DATE_FORMATS, formatBuiltinDate } from './builtinDate'
import { BUILTIN_EXTENDED_FORMATS, NO_SECTION, formatColor, formatExtended, negativeDateOverflow } from './cellFormat'
import { regionOf, US_REGION } from './region'
import type { ResolvedSemantics } from './formula/types'
import type { WorkerDiagnostic } from './view/contracts'
import { MAX_COLS, isValidCoordinate } from './view/coordinates'
import { NO_OVERFLOW, alignmentOverflows, rowOverflowFromCells, textOverflowAllowance, type OverflowAllowance, type RowOverflowInput } from './view/textOverflow'
export { textOverflowAllowance, rowOverflowFromCells, cellBlocksOverflow, type OverflowAllowance, type RowOverflowInput } from './view/textOverflow'
import { RectangleIndex } from './view/structure'
import { DEFAULT_COLUMN_METRICS, columnWidthPx } from './columnWidth'
import { cellSourceRow, drawingExtent } from './view/sheetCells'
import type { CellBodyLayout, CellTextDecoration } from './view/textLayout'
import { cellFace, cellFaceAvailable, cellFontFamily as cellFaceFamily, cellFontString, isCalibriFace, shapedCellText } from './cellFont'
import { attachedShaper, withAttachedShaper } from '../core/shaping/attach'
import type { TextShaper } from '../core/shaping/types'
import { paintSparklinesIn } from './sparklineLoader'
import { paintControlIn, paintPivotButtonsIn } from './pivotLoader'
import { intersectInterval, mayHaveRegionGrid, regionGrid, subtractIntervals } from './regionGrid'
import { isTableStyleEngineLoaded, regionStylesFor } from './tableStyleLoader'
import type { RegionStyleLayer } from './tableStyles/regionLayer'

export interface GridMetrics {
  colWidthsPx: number[]
  rowHeightsPx: number[]
  widthPx: number
  heightPx: number
  requestedDrawingBounds?: { right: number; bottom: number }
  retainedDrawingBounds?: { right: number; bottom: number }
  /** Typed static-raster refusals: populated cells outside the retained grid
   * (spec §11.5). Present only when the static bitmap cannot hold the sheet. */
  exportLimits?: readonly StaticExportLimit[]
  /** Metadata resolved conservatively (for example conflicting duplicate rows). */
  diagnostics?: readonly WorkerDiagnostic[]
}

/** One explicit static-output budget that a request exceeded (spec §11.5). */
export interface StaticExportLimit { code: 'large-export-limit'; resource: 'rows' | 'cols' | 'pixels' | 'raster-bytes' | 'pages'; requested: number; limit: number; message: string }
/** Raised before painting when a static raster/print request exceeds an explicit
 * budget. Static output never aliases or silently drops logical coordinates. */
export class StaticExportLimitError extends RangeError {
  readonly code = 'large-export-limit'
  constructor(readonly limits: readonly StaticExportLimit[]) {
    super(limits.map(limit => limit.message).join('; '))
    this.name = 'StaticExportLimitError'
  }
}

const DEFAULT_ROW_PX = 20
/** Hard caps so a pathological sheet can never allocate an impossible canvas. */
const MAX_GRID_COLS = 4096
const MAX_GRID_ROWS = 16384
/** Map an OOXML alignment textRotation to canvas paint behavior. Values 1-90 are
 * counterclockwise degrees; 91-180 encode clockwise 1-90 (180 is 90 degrees
 * clockwise, not a half turn); 255 stacks glyphs with RTL column progression.
 * Absent, 0 and invalid values stay undefined (horizontal). */
export function cellTextRotation(rotation: number | undefined): { radians: number } | { stacked: true } | undefined {
  if (rotation === undefined || rotation === 0) return undefined
  if (rotation === 255) return { stacked: true }
  if (!Number.isInteger(rotation) || rotation < 1 || rotation > 180) return undefined
  return { radians: rotation <= 90 ? (-rotation * Math.PI) / 180 : ((rotation - 90) * Math.PI) / 180 }
}

/**
 * Cell text names Calibri (the renderer does not resolve per-cell faces). A bare
 * "Calibri" falls back to a context-dependent default when it is missing:
 * Chrome's DOM canvas and workers pick a wide sans (~132px for a 16-character
 * date at 11pt), its main-thread OffscreenCanvas and WebKit pick Times
 * (~105px), so the static, interactive, print and worker views measured and
 * wrapped differently and only some showed ####. One explicit stack: the
 * metric-compatible Carlito, then common sans faces with the same metrics in
 * every context, then the generic.
 */
const cellFontFamily = (family: string): string => cellFaceFamily(family)
/** Calibri (= Carlito) advance widths for U+0020..U+007E in 1/2048 em, regular
 * and bold: Excel's own layout metrics for its default face, so '#' overflow
 * follows what Excel shows even where the fallback face is wider. */
const CALIBRI_ADVANCE = [463, 667, 821, 1020, 1038, 1464, 1397, 452, 621, 621, 1020, 1020, 511, 627, 517, 791, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 548, 548, 1020, 1020, 1020, 949, 1831, 1185, 1114, 1092, 1260, 1000, 941, 1292, 1276, 516, 653, 1064, 861, 1751, 1322, 1356, 1058, 1378, 1112, 941, 998, 1314, 1162, 1822, 1063, 998, 959, 628, 791, 628, 1020, 1020, 596, 981, 1076, 866, 1076, 1019, 625, 964, 1076, 470, 490, 931, 470, 1636, 1076, 1080, 1076, 1076, 714, 801, 686, 1076, 925, 1464, 887, 927, 809, 644, 943, 644, 1020]
const CALIBRI_BOLD_ADVANCE = [463, 667, 898, 1020, 1038, 1493, 1443, 478, 638, 638, 1020, 1020, 528, 627, 547, 880, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 1038, 565, 565, 1020, 1020, 1020, 949, 1840, 1241, 1148, 1084, 1291, 999, 940, 1305, 1292, 546, 678, 1120, 866, 1790, 1349, 1385, 1090, 1405, 1153, 968, 1014, 1337, 1211, 1856, 1128, 1064, 979, 665, 880, 665, 1020, 1020, 615, 1011, 1099, 857, 1099, 1031, 648, 971, 1099, 503, 523, 983, 503, 1666, 1099, 1101, 1099, 1099, 728, 817, 710, 1099, 969, 1526, 941, 970, 814, 704, 973, 704, 1020]
/** Width of `text` in Excel's Calibri at `sizePt`, or undefined outside ASCII. */
function calibriWidth(text: string, sizePt: number, bold: boolean | undefined): number | undefined {
  const table = bold ? CALIBRI_BOLD_ADVANCE : CALIBRI_ADVANCE
  let units = 0
  for (let i = 0; i < text.length; i++) {
    const advance = table[text.charCodeAt(i) - 32]
    if (advance === undefined) return undefined
    units += advance
  }
  return units / 2048 * sizePt * 96 / 72
}

/** Measured glyph bands also cover the canonical recording band, so fitting
 * cell text has the same physical and selectable bounds on every Canvas host. */
function cellTextMeasurer(ctx: CanvasRenderingContext2D, shaper?: TextShaper): MeasureText {
  const native = createTextBodyMeasurer(ctx, cellFontResolver(shaper))
  const measure: MeasureText = (text, style) => {
    const m = native(text, style), size = (style.fontSizePt ?? 10) * 96 / 72
    const ascent = Math.max(m.ascent ?? 0, size * .85), descent = Math.max(m.descent ?? 0, size * .25)
    return { width: m.width, ascent, descent, normalHeight: Math.max(m.normalHeight ?? 0, ascent + descent) }
  }
  // With a shaper: which text it sets, so the layout keeps that apart from text left to the canvas.
  if (native.shapes) measure.shapes = native.shapes
  return measure
}
/** The cell font resolver carrying `shaper` (one per shaper), so laid-out cell text is measured and drawn by it. */
const shapedResolvers = new WeakMap<TextShaper, (family: string) => string>()
function cellFontResolver(shaper: TextShaper | undefined): (family: string) => string {
  if (!shaper) return cellFontFamily
  let resolve = shapedResolvers.get(shaper)
  if (!resolve) shapedResolvers.set(shaper, resolve = withAttachedShaper(cellFontFamily, shaper))
  return resolve
}
function rotatedLayout(layout: TextLayout, radians: number): TextLayout {
  const a = Math.cos(radians), b = Math.sin(radians)
  return { ...layout, lines: layout.lines.map(line => ({ ...line, segments: line.segments.map(segment => {
    const t = segment.transform ?? { a: 1, b: 0, c: 0, d: 1, e: segment.x, f: line.baseline }
    return { ...segment, transform: { a: a * t.a - b * t.b, b: b * t.a + a * t.b,
      c: a * t.c - b * t.d, d: b * t.c + a * t.d, e: a * t.e - b * t.f, f: b * t.e + a * t.f } }
  }) })) }
}
function textLayoutBounds(layout: TextLayout, measure: MeasureText): { x: number; y: number; width: number; height: number } {
  const points: Array<{ x: number; y: number }> = []
  for (const line of layout.lines) for (const segment of line.segments) {
    if (segment.text === '\n') continue
    const t = segment.transform ?? { a: 1, b: 0, c: 0, d: 1, e: segment.x, f: line.baseline }
    const m = measure('Mg', segment.style), ascent = m.ascent ?? 0, descent = m.descent ?? 0
    for (const [x, y] of [[0, -ascent], [segment.width, -ascent], [segment.width, descent], [0, descent]])
      points.push({ x: t.a * x + t.c * y + t.e, y: t.b * x + t.d * y + t.f })
  }
  if (!points.length) return { x: 0, y: 0, width: 0, height: 0 }
  const x = Math.min(...points.map(p => p.x)), y = Math.min(...points.map(p => p.y))
  return { x, y, width: Math.max(...points.map(p => p.x)) - x, height: Math.max(...points.map(p => p.y)) - y }
}
function alignedLayout(layout: TextLayout, bounds: ReturnType<typeof textLayoutBounds>, box: { x: number; y: number; w: number; h: number }, horizontal: string, vertical: string): TextLayout {
  // Preserve font size. If a block fits, relax only nominal padding where the
  // em-cell capacity fits but its measured glyph band uses the last fraction.
  const px = Math.min(PADDING_L, Math.max(0, (box.w - bounds.width) / 2))
  const py = Math.min(PADDING_L, Math.max(0, (box.h - bounds.height) / 2))
  const x = horizontal === 'right' ? box.x + box.w - px - bounds.width : horizontal === 'center' ? box.x + (box.w - bounds.width) / 2 : box.x + px
  const y = vertical === 'bottom' ? box.y + box.h - py - bounds.height : vertical === 'center' || vertical === 'middle' ? box.y + (box.h - bounds.height) / 2 : box.y + py
  const dx = x - bounds.x, dy = y - bounds.y
  return { ...layout, lines: layout.lines.map(line => ({ ...line, segments: line.segments.map(segment => ({ ...segment,
    transform: segment.transform ? { ...segment.transform, e: segment.transform.e + dx, f: segment.transform.f + dy } : { a: 1, b: 0, c: 0, d: 1, e: segment.x + dx, f: line.baseline + dy } })) })) }
}
/** The indent layoutCellText applies to a cell `w` wide: alignment@indent narrows the box
 * on the aligned side for left, right and distributed text, never for rotated or stacked
 * text, and leaves at least one pixel of interior. layoutCellBody fits, shrinks and
 * '#'-fills numbers against the same narrowed width (PR #55 r4). */
function textIndent(style: XlsxCellStyle | undefined, numeric: boolean, center: boolean, w: number, indentPx: number): number {
  if (!(indentPx > 0)) return 0
  const mapped = cellTextRotation(style?.textRotation)
  if (mapped && ('stacked' in mapped || ('radians' in mapped && mapped.radians))) return 0
  const horizontal = style?.horizontal === undefined || style.horizontal === 'general' ? numeric ? 'right' : center ? 'center' : 'left' : style.horizontal
  return horizontal === 'left' || horizontal === 'right' || horizontal === 'distributed' ? Math.min(indentPx, Math.max(0, w - PADDING_L - PADDING_R - 1)) : 0
}
/** Wrapped text chooses a measured local multiline box that fits its rotated
 * cell interior. No-wrap or physically oversized text keeps authored font size
 * and clips to the cell; source remains complete, with clip-aware indexing.
 * Layout and paint are separate so the viewer can cache the layout (computed
 * in a box at the origin) and replay it; the static path runs both back to back
 * at absolute coordinates, exactly as before. */
function layoutCellText(ctx: CanvasRenderingContext2D, text: string, style: XlsxCellStyle | undefined, numeric: boolean, x: number, y: number, w: number, h: number, color: string, center = false, overflow?: OverflowAllowance, indentPx = 0, shaper?: TextShaper): Extract<NonNullable<CellBodyLayout['text']>, { kind: 'layout' }> {
  const mapped = cellTextRotation(style?.textRotation), stacked = mapped && 'stacked' in mapped
  const radians = mapped && 'radians' in mapped ? mapped.radians : 0
  const defaultHorizontal = numeric ? 'right' : center ? 'center' : 'left'
  const horizontal = style?.horizontal === undefined || style.horizontal === 'general' ? defaultHorizontal : style.horizontal
  const vertical = style?.vertical ?? 'center'
  const wrap = style?.wrapText ?? !!stacked
  // The name the cell's font string carries, so the shaper is asked for the same face on the plain and laid-out paths.
  const fontFamily = cellFace(style?.fontName) || 'Calibri'
  // alignment@indent (left, right, distributed) narrows the box the text is
  // fitted and aligned in, from the aligned side; the clip stays the cell.
  const indent = textIndent(style, numeric, center, w, indentPx)
  const box = { x: horizontal === 'right' ? x : x + indent, y, w: w - indent, h }
  const body: PptxTextBody = { direction: stacked ? 'wordArtVertRtl' : 'horz', anchor: 't', wrap,
    insetLeftEmu: 0, insetRightEmu: 0, insetTopEmu: 0, insetBottomEmu: 0,
    paragraphs: [{ runs: [{ text, fontSizePt: style?.fontSizePt ?? 10, fontFamily, bold: style?.bold, italic: style?.italic, color }], align: 'left', level: 0,
      defaultProperties: { fontSizePt: style?.fontSizePt ?? 10, fontFamily, bold: style?.bold, italic: style?.italic, color }, wrapWhitespace: true,
      ...(stacked ? {} : { wordLineSpacing: { rule: 'auto', value: 240 } }) }] }
  ctx.save()
  try {
    const measure = cellTextMeasurer(ctx, shaper)
    let layout: TextLayout
    if (stacked) {
      const run = body.paragraphs[0].runs[0]
      const metrics = measure('Mg', run)
      const pitch = Math.max((run.fontSizePt ?? 10) * 96 / 72, metrics.normalHeight ?? 0, ...graphemes(text).map(g => measure(g.text, run).width))
      body.paragraphs[0].lineSpacing = { kind: 'points', value: pitch * 72 / 96 }
      layout = layoutTextBody(body, w, h, measure)
    } else {
      const cosine = Math.abs(Math.cos(radians)), sine = Math.abs(Math.sin(radians))
      const innerW = Math.max(1, box.w - PADDING_L - PADDING_R), innerH = Math.max(1, h - 2 * PADDING_L)
      const maxFlow = Math.min(cosine > 1e-10 ? innerW / cosine : Infinity, sine > 1e-10 ? innerH / sine : Infinity)
      const advance = measure(text, body.paragraphs[0].runs[0]).width
      const metrics = measure('Mg', body.paragraphs[0].runs[0])
      const bandHeight = (metrics.ascent ?? 0) + (metrics.descent ?? 0), lineHeight = metrics.normalHeight ?? bandHeight
      const maxLocalHeight = Math.min(sine > 1e-10 ? innerW / sine : Infinity, cosine > 1e-10 ? innerH / cosine : Infinity)
      const count = Math.max(1, Math.min(graphemes(text).length, 1 + Math.floor(Math.max(0, maxLocalHeight - bandHeight) / Math.max(1, lineHeight))))
      // Finite candidates derived from source length/advance, not a giant flow
      // cap or calibrated font-size adjustment. Select the largest fitting box.
      const widths = wrap ? [...new Set([maxFlow, ...Array.from({ length: count }, (_, i) => {
        const localHeight = i * lineHeight + bandHeight
        return Math.min(cosine > 1e-10 ? (innerW - sine * localHeight) / cosine : maxFlow,
          sine > 1e-10 ? (innerH - cosine * localHeight) / sine : maxFlow)
      }), ...Array.from({ length: count }, (_, i) => Math.min(maxFlow, advance / (i + 1)))])].filter(width => width > 0).sort((a, b) => b - a) : [Math.max(1, advance)]
      // The widest candidate is the fallback when none fits (laid out once).
      let chosen: TextLayout | undefined
      for (const width of widths) {
        const candidate = rotatedLayout(layoutTextBody(body, width, h, measure), radians)
        chosen ??= candidate
        const bounds = textLayoutBounds(candidate, measure)
        if (bounds.width <= innerW + 1e-8 && bounds.height <= innerH + 1e-8) { chosen = candidate; break }
        // Unrotated, the candidates only narrow (widest first) and a narrower
        // box only wraps into more lines: once one is too tall, none fits.
        // Without this, text taller than its cell laid out once per candidate.
        if (!radians && bounds.height > innerH + 1e-8) break
      }
      layout = chosen ?? rotatedLayout(layoutTextBody(body, widths[0], h, measure), radians)
    }
    const bounds = textLayoutBounds(layout, measure)
    const placed = alignedLayout(layout, bounds, box, horizontal, vertical)
    // One unwrapped, unrotated line may run into empty neighbours (S13); the
    // clip widens by the room it needs, up to the allowance.
    let clipX0 = x, clipX1 = x + w
    if (overflow && !wrap && !stacked && !radians && alignmentOverflows(style?.horizontal)) {
      const placedBounds = textLayoutBounds(placed, measure)
      const band = overflowBand(x, w, placedBounds.x, placedBounds.width, overflow) ?? { x0: Math.min(x, placedBounds.x), x1: Math.max(x + w, placedBounds.x + placedBounds.width) }
      clipX0 = band.x0
      clipX1 = band.x1
    }
    // Coordinates in the placed layout are box-local to (x, y) and already include
    // the final merged bounds. Paint and recording replay this exact geometry.
    return { kind: 'layout', text, font: '', color, body, layout: placed, clip: { x: clipX0, y, width: clipX1 - clipX0, height: h },
      ...(stacked ? { stacked: true } : radians ? { rotation: radians } : {}), wrap, lines: placed.lines.length }
  } finally { ctx.restore() }
}
function paintCellText(ctx: CanvasRenderingContext2D, text: Extract<NonNullable<CellBodyLayout['text']>, { kind: 'layout' }>, shaper?: TextShaper): void {
  ctx.save()
  try {
    paintTextBody(text.body, ctx, 0, 0, text.clip.width, text.clip.height, cellFontResolver(shaper), undefined, { layout: text.layout, clip: text.clip })
  } finally { ctx.restore() }
}
/** How much wider than the used range a <col> declaration may be and still
 * count as real formatting rather than noise. */
const MAX_DECLARED_COL_SLACK = 64
/** The legacy drawing-path raster clamp: 16,384 px per axis and 16,777,216 px
 * (64 MiB RGBA). A request beyond it used to be cropped silently and is now a typed
 * refusal. Drawing-free sheets were never clamped by pixels: within the legacy grid
 * caps they keep rendering in full (spec §11.5 preserves admitted static output). */
const MAX_RASTER_SIDE = 16384
const MAX_RASTER_BYTES = 64 * 1024 * 1024
const MAX_DRAWING_SIDE = MAX_RASTER_SIDE
const MAX_DRAWING_AREA = MAX_RASTER_BYTES / 4
/** A full-sheet print run beyond this many pages needs an explicit bounded range. */
const MAX_PRINT_PAGES = 10_000
/** Explicit static (full-sheet bitmap/print) budgets. The interactive viewer is not
 * bound by them: it paints a bounded viewport over the full logical axes. */
export const STATIC_SHEET_BUDGET = Object.freeze({
  maxGridRows: MAX_GRID_ROWS,
  maxGridCols: MAX_GRID_COLS,
  maxDrawingSidePx: MAX_DRAWING_SIDE,
  maxDrawingAreaPx: MAX_DRAWING_AREA,
  maxPrintPages: MAX_PRINT_PAGES,
})

function validMerge(r: XlsxMergeRange): boolean {
  return isValidCoordinate(r.minRow, r.minCol) && isValidCoordinate(r.maxRow, r.maxCol) && r.minRow <= r.maxRow && r.minCol <= r.maxCol
}

/** Populated cells and merge extents the retained static grid cannot place. Before
 * this check the renderer drew cells at `rowY[row] ?? 0` / `colX[col] ?? 0`, i.e.
 * over A1, and clipped merges to the bitmap edge. */
function gridCoverageLimits(sheet: XlsxSheet, rows: number, cols: number): StaticExportLimit[] {
  let maxRow = -1, maxCol = -1
  for (const row of sheet.rows) {
    for (const cell of row.cells) {
      const source = cellSourceRow(row, cell)
      if (!Number.isSafeInteger(source) || source < 0) continue
      maxRow = Math.max(maxRow, source)
      if (Number.isSafeInteger(cell.col) && cell.col >= 0) maxCol = Math.max(maxCol, cell.col)
    }
  }
  return coverageLimits(sheet, rows, cols, maxRow, maxCol)
}
/** `gridCoverageLimits` from the cells' placed extent (`maxRow`/`maxCol`, -1 when none), already walked by the caller. */
function coverageLimits(sheet: XlsxSheet, rows: number, cols: number, maxRow: number, maxCol: number): StaticExportLimit[] {
  for (const r of sheet.mergeRanges ?? []) {
    if (validMerge(r)) { maxRow = Math.max(maxRow, r.maxRow); maxCol = Math.max(maxCol, r.maxCol) }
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

/** Pixel/byte admission for one full-sheet drawing-bearing raster: exactly the
 * requests the legacy clamp would have truncated. */
function rasterLimits(width: number, height: number): StaticExportLimit[] {
  const w = Math.ceil(width), h = Math.ceil(height)
  const limits: StaticExportLimit[] = []
  const side = Math.max(w, h)
  if (side > MAX_RASTER_SIDE) limits.push({ code: 'large-export-limit', resource: 'pixels', requested: side, limit: MAX_RASTER_SIDE, message: `A ${w}x${h}px sheet image exceeds the ${MAX_RASTER_SIDE}px static raster side; render a bounded viewport instead` })
  if (w * h * 4 > MAX_RASTER_BYTES) limits.push({ code: 'large-export-limit', resource: 'raster-bytes', requested: w * h * 4, limit: MAX_RASTER_BYTES, message: `A ${w}x${h}px sheet image needs ${w * h * 4} bytes, over the ${MAX_RASTER_BYTES}-byte static raster budget` })
  return limits
}
/** Raster limits of a full-sheet request; only a clamped drawing bitmap can truncate. */
function requestedRasterLimits(m: GridMetrics): StaticExportLimit[] {
  return m.requestedDrawingBounds ? rasterLimits(m.requestedDrawingBounds.right, m.requestedDrawingBounds.bottom) : []
}

function transformedDrawingBounds(nodes: XlsxDrawing[]): { right: number; bottom: number } {
  const extent = drawingExtent(nodes)
  return { right: Math.max(0, extent.right), bottom: Math.max(0, extent.bottom) }
}

/** CF may constrain a new raster extent, never an unchanged legacy grid. */
function cfExpansion(sheet: XlsxSheet, maxRow: number, maxCol: number) {
  let row = 0, col = 0
  for (const r of sheet.rows) { row = Math.max(row, r.index); for (const c of r.cells) { row = Math.max(row, cellSourceRow(r, c)); col = Math.max(col, c.col) } }
  for (const m of sheet.mergeRanges ?? []) if (validMerge(m)) { row = Math.max(row, m.maxRow); col = Math.max(col, m.maxCol) }
  for (const r of regionStylesFor(sheet)?.rects ?? []) { row = Math.max(row, Math.min(MAX_GRID_ROWS - 1, r.maxRow)); col = Math.max(col, Math.min(MAX_GRID_COLS - 1, r.maxCol)) }
  const declared = sheet.cols.reduce((n, c) => Math.max(n, c.max), col)
  if (declared <= col + MAX_DECLARED_COL_SLACK) col = declared
  for (const [r, cs] of sheet.resolvedSparklines ?? []) { row = Math.max(row, r); for (const c of cs.keys()) col = Math.max(col, c) }
  return { rows: maxRow > row, cols: maxCol > col }
}

function cfRasterLimits(sheet: XlsxSheet, row: number, col: number, width: number, height: number): StaticExportLimit[] {
  const expanded = cfExpansion(sheet, row, col)
  return rasterLimits(width, height).filter(limit => limit.resource === 'raster-bytes'
    ? expanded.rows || expanded.cols
    : (expanded.rows && height > MAX_RASTER_SIDE) || (expanded.cols && width > MAX_RASTER_SIDE))
}

export function computeMetrics(sheet: XlsxSheet): GridMetrics {
  const merges = (sheet.mergeRanges ?? []).filter(validMerge)
  const drawing = !!sheet.drawings?.length
  // One walk of the rows and cells feeds the column extent, the row extent, the inconsistent-cell count, the grid
  // coverage extent and whether any row is hidden; each is a max or a count, so the order of the walk is immaterial.
  let dataMaxCol = 0, dataMaxRow = 0, inconsistent = 0, coveredRow = -1, coveredCol = -1, anyHidden = false
  for (const row of sheet.rows) {
    if (!drawing || Number.isSafeInteger(row.index) && row.index >= 0) dataMaxRow = Math.max(row.index, dataMaxRow)
    if (row.hidden === true) anyHidden = true
    for (const cell of row.cells) {
      dataMaxCol = Math.max(dataMaxCol, cell.col)
      // Both readings of a cell agree when it sits in its record's row, so only a stray cell needs its reference read.
      const source = cell.row === row.index ? row.index : cellSourceRow(row, cell)
      if (!Number.isSafeInteger(source) || source < 0) continue
      coveredRow = Math.max(coveredRow, source)
      if (Number.isSafeInteger(cell.col) && cell.col >= 0) coveredCol = Math.max(coveredCol, cell.col)
      // An explicit cell reference names its row even when the row record does not.
      if (source === row.index) continue
      inconsistent++
      dataMaxRow = Math.max(dataMaxRow, source)
    }
  }
  // Merged ranges are part of the painted grid even where only the anchor is populated.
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
  // Real spreadsheets declare column formatting far wider than the used range
  // (a sheet with data in A1:C10 may carry <col max="1025"/>). Sizing the grid
  // from such a declared range alone produced a 66,000px canvas and threw, so
  // trust the used range when the declared one is implausibly wider. A modestly
  // wider declaration is real formatting (a styled but empty column) and stays.
  const declaredMax = sheet.cols.reduce((m, c) => drawing && !Number.isSafeInteger(c.max) ? m : Math.max(m, c.max), maxCol)
  const gridMax = declaredMax > maxCol + MAX_DECLARED_COL_SLACK ? maxCol : declaredMax
  const nCols = Math.min(Math.max(gridMax + 1, (drawing ? (sheet.drawingMarkers?.maxCol ?? 0) + 1 : 1), 1), MAX_GRID_COLS)
  const columns = sheet.columnMetrics ?? DEFAULT_COLUMN_METRICS
  const colWidthsPx = new Array<number>(nCols).fill(columns.defaultWidthPx)
  for (const spec of sheet.cols) {
    // Authored-hidden columns collapse unconditionally (spec §5.3), not only on
    // drawing-bearing sheets.
    if (spec.widthChars !== undefined || spec.hidden) {
      const w = spec.hidden ? 0 : drawing && (spec.widthChars === undefined || !Number.isFinite(spec.widthChars) || spec.widthChars < 0) ? columns.defaultWidthPx : columnWidthPx(spec.widthChars!, columns.maxDigitWidthPx)
      for (let c = Math.max(0, spec.min); c <= spec.max && c < nCols; c++) colWidthsPx[c] = w
    }
  }
  const diagnostics: WorkerDiagnostic[] = []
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
  // Duplicate records for one index are invalid OOXML (rows without `r` currently
  // all parse at index 0). Collapse only when every record is hidden so a stray
  // hidden duplicate never hides visible data; conflicts are diagnosed. With no hidden record no index collapses
  // and none conflicts, so the per-index map is built only when some record is hidden.
  const rowHidden = anyHidden ? new Map<number, boolean>() : undefined
  if (rowHidden) {
    for (const row of sheet.rows) rowHidden.set(row.index, (rowHidden.get(row.index) ?? true) && row.hidden === true)
    const conflicting = new Set(sheet.rows.filter(row => row.hidden === true && rowHidden.get(row.index) === false).map(row => row.index))
    if (conflicting.size) diagnostics.push({ code: 'conflicting-row-metadata', message: `${conflicting.size} row index(es) carry both hidden and visible records; kept visible` })
  }
  for (const row of sheet.rows) {
    if (row.index >= 0 && row.index < nRows) {
      if (rowHidden?.get(row.index)) rowHeightsPx[row.index] = 0
      // Excel applies a stored ht with or without customHeight.
      else if (row.heightPt !== undefined) rowHeightsPx[row.index] = drawing && (!Number.isFinite(row.heightPt) || row.heightPt < 0) ? DEFAULT_ROW_PX : Math.round(row.heightPt * (96 / 72))
    }
  }
  const gridWidth = colWidthsPx.reduce((a, b) => a + b, 0), gridHeight = rowHeightsPx.reduce((a, b) => a + b, 0)
  const extras = (raster: StaticExportLimit[]) => {
    const exportLimits = [...coverageLimits(sheet, nRows, nCols, coveredRow, coveredCol), ...raster]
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
  if (!drawing) return { colWidthsPx, rowHeightsPx, widthPx: gridWidth, heightPx: gridHeight, ...extras(cfBounds ? cfRasterLimits(sheet, maxRow, maxCol, gridWidth, gridHeight) : []) }
  const visual = transformedDrawingBounds(sheet.drawings!)
  const requested = { right: Math.max(gridWidth, visual.right), bottom: Math.max(gridHeight, visual.bottom) }
  // The retained bitmap stays clamped (parse-time coverage reporting relies on
  // it), but a clamped request is refused, never painted as if complete.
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
    ...extras(rasterLimits(requested.right, requested.bottom)),
  }
}

/** OOXML paper size ids to portrait width/height in inches (Letter default).
 * A/B sizes are JIS (B4 257x364mm, B5 182x257mm); Folio/Quarto are US
 * 8.5x13in and 215x275mm. ECMA-376 names ids only, so dimensions follow
 * printer convention; ids beyond 15 fall back to Letter. */
export const PAPER_SIZES_IN: Record<number, [number, number]> = {
  1: [8.5, 11], 2: [8.5, 11], 3: [11, 17], 4: [17, 11], 5: [8.5, 14],
  6: [5.5, 8.5], 7: [7.25, 10.5], 8: [11.69, 16.54], 9: [8.27, 11.69],
  10: [8.27, 11.69], 11: [5.83, 8.27], 12: [10.12, 14.33], 13: [7.17, 10.12],
  14: [8.5, 13], 15: [8.47, 10.83],
}
export interface PrintMetrics {
  paperPx: { width: number; height: number }
  printable: { x: number; y: number; width: number; height: number }
  /** Effective content scale (explicit scale, possibly reduced by fit-to-page). */
  scale: number
  pagesWide: number
  pagesTall: number
  /** Full-run refusals (grid coverage or page quota). A caller printing every page
   * must honor them; a single bounded page is admitted on its own coverage. */
  exportLimits?: readonly StaticExportLimit[]
}
/**
 * Print geometry for one sheet: paper rect, printable rect inside the
 * margins, effective scale and page counts. Excel defaults (Letter, portrait,
 * 100%, 0.7/0.75in margins) apply wherever the sheet authors nothing.
 */
export function computePrintMetrics(sheet: XlsxSheet, grid: GridMetrics, dpi = 96): PrintMetrics {
  const setup = sheet.pageSetup
  const [pwIn, phIn] = PAPER_SIZES_IN[setup?.paperSizeId ?? 1] ?? PAPER_SIZES_IN[1]
  const landscape = setup?.orientation === 'landscape'
  const paperPx = {
    width: (landscape ? phIn : pwIn) * dpi,
    height: (landscape ? pwIn : phIn) * dpi,
  }
  const margins = sheet.pageMargins ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
  const printable = {
    x: margins.left * dpi,
    y: margins.top * dpi,
    width: Math.max(0, paperPx.width - (margins.left + margins.right) * dpi),
    height: Math.max(0, paperPx.height - (margins.top + margins.bottom) * dpi),
  }
  const base = Math.min(4, Math.max(0.1, (setup?.scale ?? 100) / 100))
  let scale = base
  if (setup?.fitToPage) {
    const fw = setup.fitToWidth ?? 0, fh = setup.fitToHeight ?? 0
    const sx = fw > 0 && grid.widthPx > 0 ? (printable.width * fw) / grid.widthPx : Infinity
    const sy = fh > 0 && grid.heightPx > 0 ? (printable.height * fh) / grid.heightPx : Infinity
    scale = Math.min(base, sx, sy)
    if (!Number.isFinite(scale) || scale <= 0) scale = base
  }
  const pagesWide = Math.max(1, Math.ceil((grid.widthPx * scale) / Math.max(1, printable.width)))
  const pagesTall = Math.max(1, Math.ceil((grid.heightPx * scale) / Math.max(1, printable.height)))
  const pages = pagesWide * pagesTall
  // A print run is many bounded pages, not one raster: only grid coverage and the
  // page quota apply. Individual pages are admitted by renderPrintPage.
  const exportLimits = [...(grid.exportLimits ?? []).filter(limit => limit.resource === 'rows' || limit.resource === 'cols'),
    ...(pages > MAX_PRINT_PAGES ? [{ code: 'large-export-limit' as const, resource: 'pages' as const, requested: pages, limit: MAX_PRINT_PAGES,
      message: `Printing ${pages} pages exceeds the ${MAX_PRINT_PAGES}-page static budget; print a bounded range instead` }] : [])]
  return { paperPx, printable, scale, pagesWide, pagesTall, ...(exportLimits.length ? { exportLimits } : {}) }
}
/**
 * Paint one print page: paper-white sheet, content scaled into the printable
 * area, clipped. Page (pageCol, pageRow) selects its sheet-coordinate window;
 * content beyond one page clips (multi-page paintables are a follow-up).
 */
export interface RenderSheetAssets {
  conditionalFormatting?: import('./cf/render').CfPaintBatch
  images?: ReadonlyArray<CanvasImageSource | undefined>
  resolveFont?: (family: string) => string
  imageFor?: ContentPaintAssets['imageFor']
  /** The receiving chart context this sheet's paints charge (spec 6.4). */
  chartContext?: ContentPaintAssets['chartContext']
  /** With it, an equation a drawing keeps beside its saved picture is drawn natively when it can be (else the picture stays). */
  math?: MathContextLike
}

export function renderPrintPage(
  sheet: XlsxSheet,
  ctx: CanvasRenderingContext2D,
  metrics: GridMetrics,
  print: PrintMetrics,
  pageCol = 0,
  pageRow = 0,
  watermark?: WatermarkOptions | ResolvedWatermark,
  prepared?: RenderSheetAssets,
): void {
  // One page is a bounded request: renderSheet refuses it only when its window
  // reaches coordinates the static grid cannot place (spec §11.5).
  if (!Number.isSafeInteger(pageCol) || !Number.isSafeInteger(pageRow) || pageCol < 0 || pageRow < 0
    || pageCol >= print.pagesWide || pageRow >= print.pagesTall) throw new RangeError('Print page is outside the page grid')
  const page = {
    x: (pageCol * print.printable.width) / print.scale,
    y: (pageRow * print.printable.height) / print.scale,
    width: print.printable.width / print.scale,
    height: print.printable.height / print.scale,
  }
  const limits = staticAdmission(sheet, metrics, page)
  if (limits.length) throw new StaticExportLimitError(limits)
  ctx.save()
  try {
    ctx.fillStyle = '#ffffff'
    ctx.fillRect(0, 0, print.paperPx.width, print.paperPx.height)
    // Watermark belongs to the paper, not the sheet: paint it here in paper
    // coordinates (under the cells) instead of forwarding it into sheet space,
    // where the viewport translation would anchor it to the sheet.
    if (watermark) paintWatermark(ctx, { widthPx: print.paperPx.width, heightPx: print.paperPx.height }, watermark)
    const { printable, scale } = print
    ctx.beginPath()
    ctx.rect(printable.x, printable.y, printable.width, printable.height)
    ctx.clip()
    ctx.translate(printable.x, printable.y)
    ctx.scale(scale, scale)
    renderSheet(sheet, ctx, metrics, undefined, prepared, page)
  } finally {
    ctx.restore()
  }
}

/** Default render semantics when a hand-built sheet carries none. */
const DEFAULT_RENDER_SEMANTICS: ResolvedSemantics = {
  dateSystem: '1900',
  unicode: { version: 2, source: 'standalone-default' },
  locale: 'en-US',
  timeZone: 'UTC',
  epochNowMs: 0,
}

/** One private fallback shared by the default numFmt path and the
 * unsupported-format fallback. `Math.round(value * 100) / 100` can overflow to
 * Infinity for a finite source, so when that intermediate is not finite we keep
 * the source magnitude (rawString) rather than emitting Infinity/NaN. */
function formatFiniteFallback(value: number): string {
  const rounded = Math.round(value * 100) / 100
  return Number.isFinite(rounded) ? String(rounded) : String(value)
}

/** Native General controls use at most eleven unsigned display characters.
 * Short exact decimals retain their zeros; longer small numbers and numbers
 * with twelve integer digits use scientific notation. Cell painting supplies
 * a physical width test so the display can lose precision without changing
 * the stored value. This finite profile does not implement locale General. */
function formatGeneral(value: number, fits: (text: string) => boolean = () => true, noFit?: () => void, allocation?: FormatAllocation, decimal = '.'): string {
  if (decimal === '.') return formatGeneralUS(value, fits, noFit, allocation)
  // General has one separator: the region's decimal mark, also in the width test.
  const local = (text: string) => text.replace('.', decimal)
  allocation?.allocate(64)
  return local(formatGeneralUS(value, text => fits(local(text)), noFit, allocation))
}
function formatGeneralUS(value: number, fits: (text: string) => boolean, noFit?: () => void, allocation?: FormatAllocation): string {
  if (!Number.isFinite(value)) { allocation?.allocate(18); return String(value) }
  if (value === 0) return '0'
  const negative = value < 0, absolute = Math.abs(value)
  const sign = negative ? '-' : ''
  allocation?.allocate(50) // finite Number shortest representation is at most 25 UTF-16 units
  const raw = String(absolute)
  // Expand only small exponents which could fit the plain-character budget.
  if (raw.includes('e') && absolute < 1 && absolute >= 1e-9) allocation?.allocate(8 * raw.length + 96)
  const plain = raw.includes('e') && absolute < 1 && absolute >= 1e-9
    ? '0.' + '0'.repeat(-Number(raw.split('e')[1]) - 1) + raw.split('e')[0].replace('.', '')
    : raw
  const scientific = (digits: number) => {
    allocation?.allocate(4 * (digits + 9) + 16)
    const [mantissa, exponent] = absolute.toExponential(digits).split('e')
    allocation?.allocate(4 * mantissa.length)
    const compact = mantissa.includes('.') ? mantissa.replace(/0+$/, '').replace(/\.$/, '') : mantissa
    const e = Number(exponent)
    allocation?.allocate(2 * (sign.length + compact.length + 7))
    return `${sign}${compact}E${e < 0 ? '-' : '+'}${String(Math.abs(e)).padStart(2, '0')}`
  }
  const useScientific = absolute >= 1e11 || (absolute < 1e-4 && (plain.includes('e') || plain.length > 11))
  if (!useScientific) {
    allocation?.allocate(4 * (sign.length + plain.length))
    if (plain.length <= 11 && fits(sign + plain)) return sign + plain
    const integerDigits = absolute >= 1 ? Math.floor(Math.log10(absolute)) + 1 : 1
    for (let decimals = Math.max(0, 10 - integerDigits); decimals >= 0; decimals--) {
      allocation?.allocate(2 * (integerDigits + decimals + 2))
      const fixed = absolute.toFixed(decimals)
      allocation?.allocate(4 * fixed.length)
      const compact = fixed.includes('.') ? fixed.replace(/0+$/, '').replace(/\.$/, '') : fixed
      // A nonzero value must not disappear through display rounding.
      allocation?.allocate(4 * (sign.length + compact.length))
      if (compact.length <= 11 && Number(compact) !== 0 && fits(sign + compact)) return sign + compact
    }
  }
  for (let decimals = 5; decimals >= 0; decimals--) {
    const text = scientific(decimals)
    if (text.length - sign.length <= 11 && fits(text)) return text
  }
  noFit?.()
  return '#'
}

/** Format a numeric value for common built-in number formats. */
export function formatValue(
  value: string | number | boolean | null,
  numFmtId: number,
  semantics?: ResolvedSemantics,
  allocation?: FormatAllocation,
): string {
  if (value === null) return ''
  if (typeof value === 'string') return value
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  const sem = semantics ?? DEFAULT_RENDER_SEMANTICS
  switch (numFmtId) {
    case 0: // General
      return formatGeneral(value, undefined, undefined, allocation, regionOf(sem.locale)?.decimal)
    case 2: // 0.00
      return formatText(value, '0.00', sem, allocation)
    case 9: // 0%
      return formatText(value, '0%', sem, allocation)
    case 10: // 0.00%
      return formatText(value, '0.00%', sem, allocation)
    case 3: // #,##0
      return formatText(value, '#,##0', sem, allocation)
    case 4: // #,##0.00
      return formatText(value, '#,##0.00', sem, allocation)
    default:
      // Built-in dates/times use the resolved locale and the shared serial
      // model, preserving the accepted exact en-US forms.
      if (numFmtId >= 14 && numFmtId <= 22) return builtinDateText(value, numFmtId, sem, allocation)
      {
        // Built-in currency and accounting ids take the region's format.
        const code = (regionOf(sem.locale) ?? US_REGION).builtin[numFmtId] ?? BUILTIN_EXTENDED_FORMATS[numFmtId]
        const text = code === undefined ? undefined : formatExtended(value, code, sem, n => formatGeneral(n, undefined, undefined, allocation, regionOf(sem.locale)?.decimal), allocation)
        if (typeof text === 'string') return text
      }
      allocation?.allocate(256) // bounded fallback Number strings
      return formatFiniteFallback(value)
  }
}

/** Unsupported locale tags keep a formatted en-US fallback and a diagnostic. */
function builtinDateText(value: number, id: number, semantics: ResolvedSemantics, allocation?: FormatAllocation, sheet?: XlsxSheet): string {
  let result = formatBuiltinDate(value, id, semantics, allocation)
  if (result.kind === 'unsupported') {
    if (sheet) noteFormatUnsupported(sheet, BUILTIN_DATE_FORMATS[id - 14], result.reason, allocation, true)
    result = formatBuiltinDate(value, id, { ...semantics, locale: 'en-US' }, allocation)
  }
  return result.kind === 'text' ? result.text : isEvaluationError(result) ? '' : formatFiniteFallback(value)
}
/** One shared formatter call; unsupported classes fall back to plain numbers. */
function formatText(value: number, format: string, semantics: ResolvedSemantics, allocation?: FormatAllocation): string {
  const result = formatCommon(value, format, semantics, allocation)
  if (result.kind === 'text') return result.text
  if (isEvaluationError(result)) return ''
  return formatFiniteFallback(value)
}


/**
 * Cell text for the shared renderer: an authored custom numFmt formatCode uses
 * the SAME finite common formatter as TEXT (numeric AND text/boolean values, so
 * the fourth text section applies). Unsupported authored classes fall back to
 * the built-in/default output and record a specific sheet diagnostic.
 */
function renderCellText(
  value: string | number | boolean | null,
  style: XlsxCellStyle | undefined,
  semantics: ResolvedSemantics | undefined,
  sheet: XlsxSheet,
  fitsGeneral?: (text: string) => boolean,
  generalNoFit?: () => void,
  allocation?: FormatAllocation,
): string {
  if (typeof value === 'number' && style && style.formatCode === undefined && style.numFmtId >= 14 && style.numFmtId <= 22) {
    const sem = semantics ?? DEFAULT_RENDER_SEMANTICS
    if (value < 0 && sem.dateSystem === '1900') generalNoFit?.()
    return builtinDateText(value, style.numFmtId, sem, allocation, sheet)
  }
  const decimal = regionOf(semantics?.locale)?.decimal
  const code = displayFormatCode(style, semantics)
  if (code !== undefined && value !== null) {
    if (typeof value === 'number' && negativeDateOverflow(value, code, semantics ?? DEFAULT_RENDER_SEMANTICS, allocation)) { generalNoFit?.(); return '#' }
    // Conditional codes choose sections by condition, not by sign: the finite
    // grammar's sign-based selection would pick the wrong section.
    const conditional = /\[\s*[<>=]/.test(code)
    const result = conditional ? { kind: 'unsupported' as const, reason: 'condition token' } : formatCommon(value, code, semantics ?? DEFAULT_RENDER_SEMANTICS, allocation)
    if (result.kind === 'text') return result.text
    if (!isEvaluationError(result)) {
      // Cells display colours, scientific, fractions and padding tokens that
      // the finite TEXT grammar diagnoses.
      const extended = formatExtended(value, code, semantics ?? DEFAULT_RENDER_SEMANTICS, n => formatGeneral(n, fitsGeneral, generalNoFit, allocation, decimal), allocation)
      // No conditional section admits the number: Excel fills the cell with '#'.
      if (extended === NO_SECTION) { generalNoFit?.(); return '#' }
      if (extended !== undefined) return extended
      if (style?.formatCode !== undefined) noteFormatUnsupported(sheet, code, result.reason, allocation)
    }
  }
  if (typeof value === 'number' && (style?.numFmtId ?? 0) === 0) return formatGeneral(value, fitsGeneral, generalNoFit, allocation, decimal)
  if (typeof value === 'string') allocation?.borrowed?.(value)
  return formatValue(value, style?.numFmtId ?? 0, semantics, allocation)
}

/** The authored format code, or the code of a built-in id the finite
 * default switch does not render (scientific, fractions, red negatives). */
function displayFormatCode(style: XlsxCellStyle | undefined, semantics?: ResolvedSemantics): string | undefined {
  return style?.formatCode ?? (style ? (regionOf(semantics?.locale) ?? US_REGION).builtin[style.numFmtId] ?? BUILTIN_EXTENDED_FORMATS[style.numFmtId] : undefined)
}

/** @internal The canonical display text of a cell (authored/built-in formats and
 * workbook semantics) without General width-fitting, shared by sheet-mode find
 * and accessible values with the painted text. */
export function cellDisplayText(sheet: XlsxSheet, cell: Pick<XlsxCell, 'value' | 'style'>, allocation?: FormatAllocation, widthDependent?: () => void): string {
  // `widthDependent` is told when the text could change with the cell width
  // (General fitting, or no admitting section's '#'); the text is unchanged.
  return renderCellText(cell.value, cell.style, sheet.semantics, sheet, widthDependent && (() => { widthDependent(); return true }), widthDependent, allocation)
}

/**
 * Record an unsupported authored-format diagnostic on the existing sheet
 * channel (same shape as doc.diagnostics), deduped across repeated paints.
 * No product warning UI is produced.
 */
function noteFormatUnsupported(sheet: XlsxSheet, format: string, reason: string, allocation?: FormatAllocation, builtinFallback = false): void {
  const holder = sheet as unknown as { diagnostics?: Array<{ kind: string; feature: string; message: string }> }
  if (!allocation) holder.diagnostics ??= []
  // A built-in date/time whose locale cannot be used is a fallback, not a
  // grammar failure: the format itself is fine.
  const lead = builtinFallback ? 'Built-in date/time format' : 'Format'
  const tail = builtinFallback ? ' is shown in en-US: ' : ' is outside the finite common-format grammar: '
  const units = lead.length + 3 + format.length + tail.length + reason.length
  // Two concatenation buffers and the new diagnostic/array slots are admitted
  // before constructing either. Persistent bytes transfer with publication.
  allocation?.allocate(4 * units + 128)
  const message = `${lead} '${format}'${tail}${reason}`
  if (holder.diagnostics?.some(d => d.feature === 'format-unsupported' && d.message === message)) {
    allocation?.release(4 * units + 128)
    return
  }
  const bytes = message.length * 2 + 72 + (holder.diagnostics ? 0 : 32)
  const diagnostic = { kind: 'unsupported-format', feature: 'format-unsupported', message }
  const commit = () => { holder.diagnostics ??= []; holder.diagnostics.push(diagnostic) }
  if (allocation?.retain) allocation.retain([sheet, diagnostic], bytes, commit, 'diagnostic')
  else commit()
  allocation?.release(4 * units + 128 - bytes)
}

function prefixSums(widths: number[]): number[] {
  const out = new Array<number>(widths.length + 1)
  out[0] = 0
  for (let i = 0; i < widths.length; i++) out[i + 1] = out[i] + widths[i]
  return out
}

/** Render a sheet grid. ctx state: 1 unit = 1 px, (0,0) top-left of sheet. */
export interface SheetViewport {
  /** Sheet-coordinate rectangle rendered at the output origin (canvas clips the rest). */
  x: number
  y: number
  width: number
  height: number
}
/** The cell as the static painter lays it out: its own style resolved through the
 * sheet's resident pivot/table region layer (print mode). Shared with the corpus
 * recording check so its expected spans use the bold, colour and indent painted. */
export function regionStyledCell(regionStyles: RegionStyleLayer | undefined, cell: XlsxCell): XlsxCell {
  const resolvedStyle = regionStyles?.styleAt(cell.row, cell.col, cell.style) ?? cell.style
  return resolvedStyle === cell.style ? cell : { ...cell, style: resolvedStyle }
}
export function renderSheet(
  sheet: XlsxSheet,
  ctx: CanvasRenderingContext2D,
  metrics?: GridMetrics,
  watermark?: WatermarkOptions | ResolvedWatermark,
  prepared?: RenderSheetAssets,
  viewport?: SheetViewport,
): void {
  const m = metrics ?? computeMetrics(sheet)
  // Sparkline snapping uses the caller's actual canvas scale. Deriving it here
  // avoids exposing another positional argument on the public renderSheet API.
  const transform = typeof ctx.getTransform === 'function' ? ctx.getTransform() ?? { a: 1, b: 0 } : { a: 1, b: 0 }
  const sparklineScale = Math.hypot(transform.a, transform.b) || 1
  const { colWidthsPx, rowHeightsPx } = m
  const limits = staticAdmission(sheet, m, viewport)
  if (limits.length) throw new StaticExportLimitError(limits)
  const colX = prefixSums(colWidthsPx)
  const rowY = prefixSums(rowHeightsPx)
  const gridWidth = colX[colWidthsPx.length]
  const gridHeight = rowY[rowHeightsPx.length]
  ctx.save()
  try {
  const ranges = sheet.mergeRanges ?? []
  // Viewport culling: paint only intersecting cells/boundaries, translated to
  // the output origin. Absent viewport paints the whole sheet exactly as
  // before (byte-identical: metrics extent, not just the cell grid, because
  // drawings may expand the bitmap beyond the cells). Per-frame text
  // measurement is cached by face+text.
  const vp = viewport ?? { x: 0, y: 0, width: m.widthPx, height: m.heightPx }
  // The sheet's shaper, when its paintables were made with `shaping`: cells are then measured and drawn by it.
  const shaper = attachedShaper(prepared?.resolveFont)
  const measured = textMeasurer(ctx, shaper)
  const regionStyles = prepared?.conditionalFormatting?.layer ?? regionStylesFor(sheet)
  if (!isTableStyleEngineLoaded() && (sheet.tables?.some(table => Boolean(table.styleInfo?.name)) || sheet.pivotTables?.length)) {
    const diagnostics = (sheet.diagnostics ??= [])
    if (!diagnostics.some(d => d.feature === 'table-style-engine-unavailable')) diagnostics.push({ kind: 'unsupported', feature: 'table-style-engine-unavailable', message: 'Table styles could not be loaded; table cells paint with their stored formatting only' })
  }
  if (viewport) ctx.translate(-vp.x, -vp.y)
  const intersects = (x: number, y: number, w: number, h: number): boolean =>
    x < vp.x + vp.width && x + w > vp.x && y < vp.y + vp.height && y + h > vp.y
  const merges = staticMergeIndex(ranges)

  ctx.fillStyle = '#ffffff'
  ctx.fillRect(vp.x, vp.y, vp.width, vp.height)
  // The watermark goes on straight after this fill — drawing it before would be
  // erased here — and under the cells, matching how the Word path does it.
  if (watermark) paintWatermark(ctx, { widthPx: m.widthPx, heightPx: m.heightPx }, watermark)

  const paintBorders: Array<() => void> = []
  // Row bottoms extended by merge ranges anchored in the row: a row whose own
  // box sits above the viewport still paints when its merged range reaches in.
  const rowBottom = new Map<number, number>()
  const edges = mergeEdges(sheet, m, colX, rowY)
  for (const r of ranges) {
    const bottom = edges.row(r.maxRow + 1)
    if (bottom > (rowBottom.get(r.minRow) ?? Number.NEGATIVE_INFINITY)) rowBottom.set(r.minRow, bottom)
  }
  const extent = { width: m.widthPx, height: m.heightPx }
  const laidOut: CellBodyLayout[] = []
  const cf = prepared?.conditionalFormatting, barScale = { zoom: sparklineScale, dpr: 1 }
  const barHosts = new Map<number, { x: number; y: number; width: number; height: number; fill?: string }>()
  let paintRows: readonly XlsxRow[] = sheet.rows
  // Styled empty table cells are real paint surfaces. Add them only where no
  // source cell exists, and only where this request paints (see syntheticRegionRows).
  if (regionStyles && !prepared?.conditionalFormatting) paintRows = syntheticRegionRows(sheet.rows, regionStyles, ranges, colX, rowY, edges, vp)
  // Blank surfaces stream one at a time. They do not require tile clips or
  // replaying watermark/drawings. Recreate their small layout for each paint phase.
  const blankLayouts = function* () {
    if (!prepared?.conditionalFormatting || !regionStyles) return
    for (const cell of cfBlankCells(sheet, regionStyles, colX, rowY, edges, vp)) {
      if (merges.covers(cell.row, cell.col)) continue
      const merge = merges.anchorAt(cell.row, cell.col), x = colX[cell.col], y = rowY[cell.row]
      const w = merge ? edges.col(merge.maxCol + 1) - x : colWidthsPx[cell.col]
      const h = merge ? edges.row(merge.maxRow + 1) - y : rowHeightsPx[cell.row]
      if (w <= 0 || h <= 0 || !intersects(x,y,w,h)) continue
      yield layoutCellBody(ctx, sheet, cell, x, y, w, h, measured, NO_OVERFLOW)
    }
  }
  for (const layout of blankLayouts()) paintCellLayout(ctx, layout, extent, 'fill', shaper)
  for (const row of paintRows) {
    // A malformed row may name many source rows. Partition once so occupancy
    // construction never rescans the container for each source row.
    const sourceCells = new Map<number, XlsxCell[]>()
    for (const cell of row.cells) {
      const source = cellSourceRow(row, cell)
      let cells = sourceCells.get(source)
      if (!cells) sourceCells.set(source, cells = [])
      cells.push(cell)
    }
    const rowOverflow = new Map<number, RowOverflowInput>()
    const overflowFor = (cell: XlsxCell, sourceRow: number): OverflowAllowance => {
      let input = rowOverflow.get(sourceRow)
      if (!input) rowOverflow.set(sourceRow, input = rowOverflowFromCells(sourceCells.get(sourceRow)!, merges.inRow(sourceRow), edges.col, MAX_COLS - 1))
      return textOverflowAllowance(input, cell.col)
    }
    for (const cell of row.cells) {
      // Only coordinates inside the grid have geometry; admission refused any
      // populated cell beyond it that this request needs, so nothing here falls
      // back to the origin. An explicit cell reference names its own row.
      const source = cellSourceRow(row, cell)
      if (!Number.isInteger(source) || source < 0 || source >= rowHeightsPx.length) continue
      if (!Number.isInteger(cell.col) || cell.col < 0 || cell.col >= colWidthsPx.length) continue
      const y = rowY[source]
      const h = rowHeightsPx[source]
      const bottom = Math.max(y + h, rowBottom.get(source) ?? Number.NEGATIVE_INFINITY)
      if (bottom <= vp.y || y >= vp.y + vp.height) continue
      if (merges.covers(cell.row, cell.col)) continue // inside a merge, not its anchor — nothing to paint
      const rng = merges.anchorAt(cell.row, cell.col)
      // geometry: anchor cells expand across their merge range
      const x = colX[cell.col]
      const w = rng ? edges.col(rng.maxCol + 1) - x : colWidthsPx[cell.col]
      const hh = rng ? edges.row(rng.maxRow + 1) - y : h
      // Collapsed (authored-hidden) rows/columns produce no fill or text (spec §5.3).
      if (!(w > 0 && hh > 0) || !intersects(x, y, w, hh)) continue
      // The region layer is consulted only for cells this request paints; it
      // changes the style alone, never the coordinates culled above.
      const styledCell = regionStyledCell(regionStyles, cell)
      // Fills go down now; text after every fill, so overflow into an empty
      // formatted neighbour stays visible (Excel draws it over the fill).
      // A bar's host carries the fill painted under it (its axis dash needs it) and decides S3-O text suppression.
      // The lazy batch lays a CF cell out on its one host (bar, icon, inset, hidden text: Ruling S4-L).
      const overflow = rng ? NO_OVERFLOW : overflowFor(styledCell, source)
      const cfCell = cf && cf.layoutCell(ctx, sheet, styledCell, x, y, w, hh, measured, overflow, barScale)
      if (cfCell) barHosts.set(cell.row * MAX_COLS + cell.col, cfCell.host)
      const layout = cfCell ? cfCell.layout : layoutCellBody(ctx, sheet, styledCell, x, y, w, hh, measured, overflow)
      paintCellLayout(ctx, layout, extent, 'fill', shaper)
      laidOut.push(layout)
    }
  }
  const cellBox = (row: number, col: number) => {
    if (row < 0 || row >= rowHeightsPx.length || col < 0 || col >= colWidthsPx.length) return undefined
    const merge = merges.anchorAt(row, col)
    const x = colX[col], y = rowY[row]
    const w = merge ? edges.col(merge.maxCol + 1) - x : colWidthsPx[col]
    const h = merge ? edges.row(merge.maxRow + 1) - y : rowHeightsPx[row]
    return intersects(x, y, w, h) ? { x, y, width: w, height: h } : undefined
  }
  const grid = { r0: 0, c0: 0, r1: rowHeightsPx.length - 1, c1: colWidthsPx.length - 1 }
  // Data bars paint over the fills and under the text (Task 22), through the lazy painter the batch carries.
  cf?.paintBars(ctx, (row, col) => cellBox(row, col) && barHosts.get(row * MAX_COLS + col), grid, barScale)
  // Icons over the bars, under the text (Task 29), on the same hosts.
  cf?.paintIcons(ctx, (row, col) => cellBox(row, col) && barHosts.get(row * MAX_COLS + col), grid, barScale)
  if (sheet.resolvedSparklines?.size) {
    const painted = paintSparklinesIn(ctx, sheet, cellBox, grid, { zoom: sparklineScale, dpr: 1 })
    if (!painted) {
      const diagnostics = (sheet.diagnostics ??= [])
      if (!diagnostics.some(d => d.feature === 'sparkline-painter-unavailable')) diagnostics.push({ kind: 'unsupported', feature: 'sparkline-painter-unavailable', message: 'The sparkline painter could not be loaded' })
    }
  }
  for (const layout of laidOut) {
    const border = paintCellLayout(ctx, layout, extent, 'content', shaper)
    if (border) paintBorders.push(border)
  }

  // grid lines, with merged interiors masked out. A vertical boundary at
  // column index c (left edge of column c) is hidden for the rows of a merge
  // when c is strictly inside the merge's column span; same for horizontal.
  ctx.strokeStyle = '#d0d0d0'
  ctx.lineWidth = 1
  ctx.beginPath()
  const firstCol = Math.max(0, colX.findIndex((x, i) => x + (colWidthsPx[i] ?? 0) > vp.x))
  const lastCol = colX.findIndex(x => x >= vp.x + vp.width)
  const c0 = firstCol < 0 ? 0 : firstCol, c1 = lastCol < 0 ? colWidthsPx.length : lastCol
  // Excel also hides a vertical gridline under text spilling across it.
  const spills = spillBands(laidOut)
  // Pivot interiors and filled styled-region cells hide theirs, or cover them with the fill (regionGrid.ts); a
  // sheet with no pivot and no styled table pays only the guard (spec §8).
  // The rule is asked only about cells beside the part of each line this request
  // can show (see staticRegionLines), never along the whole table.
  const region = regionStyles || mayHaveRegionGrid(sheet) ? staticRegionLines(sheet, colX, rowY, colWidthsPx.length, rowHeightsPx.length, vp, prepared?.conditionalFormatting?.layer) : undefined
  for (let c = c0; c <= c1; c++) {
    const x = colX[c]
    const open = withoutSpills(visibleSegments(c, ranges, rowY, gridHeight, true), x, spills)
    for (const [y1, y2] of region ? region.lines(open, c, true) : open) {
      if (y2 <= vp.y || y1 >= vp.y + vp.height) continue
      ctx.moveTo(x + 0.5, y1 + 0.5)
      ctx.lineTo(x + 0.5, y2 + 0.5)
    }
  }
  const firstRow = Math.max(0, rowY.findIndex((y, i) => y + (rowHeightsPx[i] ?? 0) > vp.y))
  const lastRow = rowY.findIndex(y => y >= vp.y + vp.height)
  const r0 = firstRow < 0 ? 0 : firstRow, r1 = lastRow < 0 ? rowHeightsPx.length : lastRow
  for (let r = r0; r <= r1; r++) {
    const y = rowY[r]
    const open = visibleSegments(r, ranges, colX, gridWidth, false)
    for (const [x1, x2] of region ? region.lines(open, r, false) : open) {
      if (x2 <= vp.x || x1 >= vp.x + vp.width) continue
      ctx.moveTo(x1 + 0.5, y + 0.5)
      ctx.lineTo(x2 + 0.5, y + 0.5)
    }
  }
  ctx.stroke()
  if (region) paintCoveredLines(ctx, region.covered)
  // Explicit formatting wins over both gridlines and neighboring cell fills.
  for (const paint of paintBorders) paint()
  for (const layout of blankLayouts()) paintCellLayout(ctx, layout, extent, 'content', shaper)?.()
  // Page mode and export draw the pivot buttons Excel prints (§7.10).
  if (sheet.pivotRegions?.length || sheet.pivotTables?.length) paintPivotButtonsIn(ctx, sheet, cellBox, grid, 'print')
  paintSheetDrawings(sheet, sheet.drawings ?? [], ctx, prepared)
  } finally { ctx.restore() }
}

/** Each iteration retains one row occupancy set and one blank record, never
 * an area-sized synthetic row/cell/layout collection. */
function* cfBlankCells(sheet: XlsxSheet, styles: RegionStyleLayer, colX: readonly number[], rowY: readonly number[], edges: {row(n: number): number; col(n: number): number}, vp: SheetViewport): Generator<XlsxCell> {
  let ordered = true, previous = -1
  for (const row of sheet.rows) { if (row.index < previous || row.cells.some(c => cellSourceRow(row,c) !== row.index)) ordered = false; previous = row.index }
  let cursor = 0
  let first = rowY.length, last = -1
  for (const rect of styles.rects) { first = Math.min(first, rect.minRow); last = Math.max(last, rect.maxRow) }
  for (let r = Math.max(0, first); r <= last && r + 1 < rowY.length; r++) {
    const rowVisible = rowY[r + 1] > vp.y && rowY[r] < vp.y + vp.height
    const anchorVisible = (c: number) => sheet.mergeRanges?.some(m => m.minRow === r && m.minCol === c && edges.row(m.maxRow+1)>vp.y && rowY[r]<vp.y+vp.height && edges.col(m.maxCol+1)>vp.x && colX[c]<vp.x+vp.width)
    if (!rowVisible && !sheet.mergeRanges?.some(m => m.minRow === r && edges.row(m.maxRow+1)>vp.y && rowY[r]<vp.y+vp.height)) continue
    const intervals: Array<[number, number]> = []
    for (const rect of styles.rects) if (r >= rect.minRow && r <= rect.maxRow) intervals.push([Math.max(0, rect.minCol), Math.min(colX.length - 2, rect.maxCol)])
    if (!intervals.length) continue
    intervals.sort((a,b)=>a[0]-b[0])
    const occupied = new Set<number>()
    if (ordered) {
      while (cursor < sheet.rows.length && sheet.rows[cursor].index < r) cursor++
      for (let i=cursor; i<sheet.rows.length && sheet.rows[i].index===r; i++) for (const c of sheet.rows[i].cells) occupied.add(c.col)
    } else for (const row of sheet.rows) for (const c of row.cells) if (cellSourceRow(row,c)===r) occupied.add(c.col)
    let end = -1
    for (const [from,to] of intervals) {
    const start = Math.max(from, end + 1); end = Math.max(end, to)
    for (let c=start;c<=to;c++) {
      if (occupied.has(c) || !((rowVisible && colX[c+1]>vp.x && colX[c]<vp.x+vp.width) || anchorVisible(c))) continue
      const style=styles.styleAt(r,c,undefined)
      if (!style || (!style.fillColor && !Object.keys(style.borders??{}).length)) continue
      syntheticCellWork.created++
      syntheticCellWork.live++; syntheticCellWork.peakLive=Math.max(syntheticCellWork.peakLive,syntheticCellWork.live)
      try { yield {ref:'',row:r,col:c,value:null,styleIndex:0,style} } finally { syntheticCellWork.live-- }
    } }
  }
}

/** @internal Work done by syntheticRegionRows, for allocation-bound tests only. */
export const syntheticCellWork = { created: 0, rowsCopied: 0, live: 0, peakLive: 0 }

/** The bands [starts[i], starts[i + 1]) of i in [0, n) that meet the open interval
 * (from, to), as an inclusive index range (first > last when none do). `starts`
 * holds n + 1 nondecreasing prefix sums. */
function bandWindow(starts: readonly number[], n: number, from: number, to: number): [number, number] {
  let lo = 0, hi = n
  while (lo < hi) { const mid = (lo + hi) >> 1; if (starts[mid + 1] > from) hi = mid; else lo = mid + 1 }
  const first = lo
  lo = 0; hi = n
  while (lo < hi) { const mid = (lo + hi) >> 1; if (starts[mid] < to) lo = mid + 1; else hi = mid }
  return [first, lo - 1]
}

/** Ascending over ([lo, hi] ∪ extra) ∩ [a, b]; `extra` is sorted and unique. */
function eachAscending(a: number, b: number, lo: number, hi: number, extra: readonly number[] | undefined, visit: (i: number) => void): void {
  const s = Math.max(a, lo), e = Math.min(b, hi)
  const n = extra?.length ?? 0
  let k = 0
  if (s <= e) {
    for (; k < n && extra![k] < s; k++) if (extra![k] >= a) visit(extra![k])
    for (let i = s; i <= e; i++) visit(i)
    while (k < n && extra![k] <= e) k++
  }
  for (; k < n && extra![k] <= b; k++) if (extra![k] >= a) visit(extra![k])
}

/**
 * The rows to paint with a synthetic cell for each empty styled region cell this
 * request can paint (PR #55 P1). The paint loop keeps a cell only when its own box,
 * widened to its merge when it anchors one, meets the viewport; so the cells needed
 * are the region's cells in the window rows × window columns, plus anchors outside
 * the window whose merged box reaches in. Nothing else is widened: a cell whose own
 * box misses the page is culled with its borders, and a synthetic cell holds no
 * value, so it never blocks a neighbour's text overflow. The traversal visits the
 * kept cells in the order a whole-region walk would (rows by rect, then ascending),
 * so paint order, and with it every pixel, is unchanged. Only rows that gain a cell
 * are copied; the rest are passed through.
 */
function syntheticRegionRows(
  rows: readonly XlsxRow[],
  regionStyles: RegionStyleLayer,
  ranges: readonly XlsxMergeRange[],
  colX: readonly number[],
  rowY: readonly number[],
  edges: { row(index: number): number; col(index: number): number },
  vp: SheetViewport,
): readonly XlsxRow[] {
  const nRows = rowY.length - 1, nCols = colX.length - 1
  const [wr0, wr1] = bandWindow(rowY, nRows, vp.y, vp.y + vp.height)
  const [wc0, wc1] = bandWindow(colX, nCols, vp.x, vp.x + vp.width)
  // Merge anchors outside the window whose merged box meets the viewport, by row.
  const anchorCols = new Map<number, number[]>()
  for (const r of ranges) {
    const row = r.minRow, col = r.minCol
    if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0 || row >= nRows || col >= nCols) continue
    if (row >= wr0 && row <= wr1 && col >= wc0 && col <= wc1) continue
    const x = colX[col], y = rowY[row]
    const w = edges.col(r.maxCol + 1) - x, h = edges.row(r.maxRow + 1) - y
    if (!(w > 0 && h > 0) || !(x < vp.x + vp.width && x + w > vp.x && y < vp.y + vp.height && y + h > vp.y)) continue
    let cols = anchorCols.get(row)
    if (!cols) anchorCols.set(row, cols = [])
    cols.push(col)
  }
  for (const [row, cols] of anchorCols) anchorCols.set(row, [...new Set(cols)].sort((a, b) => a - b))
  const anchorRows = [...anchorCols.keys()].sort((a, b) => a - b)
  const wanted = (source: number) => (source >= wr0 && source <= wr1) || anchorCols.has(source)

  const rowRecords = new Map<number, XlsxRow>()
  for (const row of rows) if (wanted(row.index) && !rowRecords.has(row.index)) rowRecords.set(row.index, row)
  const occupied = new Map<number, Set<number>>()
  for (const row of rows) for (const cell of row.cells) {
    const source = cellSourceRow(row, cell)
    if (!wanted(source)) continue
    let cols = occupied.get(source)
    if (!cols) occupied.set(source, cols = new Set())
    cols.add(cell.col)
  }
  const copies = new Map<XlsxRow, XlsxRow>()
  const writable = new Set<XlsxRow>()
  const appended: XlsxRow[] = []
  for (const rect of regionStyles.rects) {
    const r0 = Math.max(0, rect.minRow), r1 = Math.min(nRows - 1, rect.maxRow)
    const c0 = Math.max(0, rect.minCol), c1 = Math.min(nCols - 1, rect.maxCol)
    eachAscending(r0, r1, wr0, wr1, anchorRows, source => {
      // A new row is recorded on its first visit, as the whole-region walk did, so
      // appended rows keep their relative paint order.
      let row = rowRecords.get(source)
      if (!row) {
        row = { index: source, cells: [], hidden: false }
        rowRecords.set(source, row); appended.push(row); writable.add(row)
      }
      let cols = occupied.get(source)
      if (!cols) occupied.set(source, cols = new Set())
      const inRows = source >= wr0 && source <= wr1
      eachAscending(c0, c1, inRows ? wc0 : 1, inRows ? wc1 : 0, anchorCols.get(source), col => {
        if (cols!.has(col)) return
        const style = regionStyles.styleAt(source, col, undefined)
        if (!style || (!style.fillColor && !Object.keys(style.borders ?? {}).length)) return
        if (!writable.has(row!)) {
          const copy = { ...row!, cells: [...row!.cells] }
          copies.set(row!, copy); rowRecords.set(source, copy); writable.add(copy)
          syntheticCellWork.rowsCopied++
          row = copy
        }
        row!.cells.push({ ref: '', row: source, col, value: null, styleIndex: 0, style })
        syntheticCellWork.created++
        cols!.add(col)
      })
    })
  }
  if (!copies.size && !appended.length) return rows
  return (copies.size ? rows.map(row => copies.get(row) ?? row) : rows).concat(appended)
}

/** Static admission (spec §11.5, plan S2.3), always recomputed from the sheet and
 * the metrics actually used, never trusted from caller-supplied refusal metadata.
 * A full-sheet raster must cover every populated cell and merge and fit the
 * legacy drawing raster clamp. A bounded window is admitted unless it reaches past the grid on
 * an axis where data continues. Nothing uncovered is ever drawn over A1. */
function staticAdmission(sheet: XlsxSheet, m: GridMetrics, viewport?: SheetViewport): StaticExportLimit[] {
  const coverage = gridCoverageLimits(sheet, m.rowHeightsPx.length, m.colWidthsPx.length)
  if (!viewport) return [...coverage, ...requestedRasterLimits(m), ...(cfExplicitBounds(sheet) ? cfRasterLimits(sheet, m.rowHeightsPx.length - 1, m.colWidthsPx.length - 1, m.widthPx, m.heightPx) : [])]
  const sum = (sizes: number[]) => sizes.reduce((a, b) => a + b, 0)
  const gridWidth = sum(m.colWidthsPx), gridHeight = sum(m.rowHeightsPx)
  // Merges the grid truncates are laid out at their true extent (mergeEdges), so
  // only a window reaching past the grid where data or merges continue is refused.
  const limits = coverage.filter(limit => limit.resource === 'rows' ? viewport.y + viewport.height > gridHeight : viewport.x + viewport.width > gridWidth)
  return limits
}

/** Grid boundary positions for merge geometry. Inside the retained grid these are
 * the prefix sums; past it (a merge the static grid truncates) the extent follows
 * the same authored row/column rules, so an anchor lays out against its true
 * merged box instead of the bitmap edge. Invalid edges keep the bitmap clamp. */
/** @internal Exported for work-count tests; not part of the public API. */
export function mergeEdges(sheet: XlsxSheet, m: GridMetrics, colX: number[] = prefixSums(m.colWidthsPx), rowY: number[] = prefixSums(m.rowHeightsPx)) {
  let work = 0
  const columns = sheet.columnMetrics ?? DEFAULT_COLUMN_METRICS
  const nRows = m.rowHeightsPx.length, nCols = m.colWidthsPx.length
  let rowsBeyond: Map<number, number> | undefined, colsBeyond: Map<number, number> | undefined
  const beyondRows = () => {
    if (!rowsBeyond) {
      rowsBeyond = new Map()
      const hidden = new Map<number, boolean>()
      for (const row of sheet.rows) if (row.index >= nRows) hidden.set(row.index, (hidden.get(row.index) ?? true) && row.hidden === true)
      for (const row of sheet.rows) {
        if (!(row.index >= nRows) || !Number.isSafeInteger(row.index)) continue
        if (hidden.get(row.index)) rowsBeyond.set(row.index, 0)
        else if (row.heightPt !== undefined && Number.isFinite(row.heightPt) && row.heightPt >= 0) rowsBeyond.set(row.index, Math.round(row.heightPt * (96 / 72)))
      }
    }
    return rowsBeyond
  }
  const beyondCols = () => {
    if (!colsBeyond) {
      colsBeyond = new Map()
      for (const spec of sheet.cols) {
        if (!(spec.widthChars !== undefined || spec.hidden) || !Number.isSafeInteger(spec.min) || !Number.isSafeInteger(spec.max)) continue
        const w = spec.hidden ? 0 : !Number.isFinite(spec.widthChars) || spec.widthChars! < 0 ? columns.defaultWidthPx : columnWidthPx(spec.widthChars!, columns.maxDigitWidthPx)
        for (let c = Math.max(nCols, spec.min); c <= Math.min(spec.max, MAX_COLS - 1); c++) colsBeyond.set(c, w)
      }
    }
    return colsBeyond
  }
  // Each beyond-grid axis becomes sorted positions plus a prefix of size deltas,
  // built once; an edge is then a binary search (O(B + T log B) for T merges).
  const sorted = (beyond: Map<number, number>, size: number) => {
    const entries = [...beyond].sort((a, b) => a[0] - b[0])
    work += entries.length
    const at = Float64Array.from(entries, entry => entry[0])
    const delta = new Float64Array(entries.length + 1)
    entries.forEach(([, value], i) => { delta[i + 1] = delta[i] + value - size })
    return { at, delta }
  }
  let rowPrefix: ReturnType<typeof sorted> | undefined, colPrefix: ReturnType<typeof sorted> | undefined
  const edge = (index: number, prefix: number[], n: number, size: number, deltas: () => ReturnType<typeof sorted>, clamp: number): number => {
    if (index <= n) return prefix[index] ?? clamp
    if (!Number.isSafeInteger(index)) return clamp
    const { at, delta } = deltas()
    let low = 0, high = at.length
    while (low < high) {
      work++
      const mid = Math.floor((low + high) / 2)
      if (at[mid] < index) low = mid + 1
      else high = mid
    }
    return prefix[n] + (index - n) * size + delta[low]
  }
  return {
    row: (index: number) => edge(index, rowY, nRows, DEFAULT_ROW_PX, () => (rowPrefix ??= sorted(beyondRows(), DEFAULT_ROW_PX)), m.heightPx),
    col: (index: number) => edge(index, colX, nCols, columns.defaultWidthPx, () => (colPrefix ??= sorted(beyondCols(), columns.defaultWidthPx)), m.widthPx),
    /** Beyond-grid entries visited so far (test seam for the O(B + T log B) bound). */
    work: () => work,
  }
}

/** @internal Shared with the interactive viewport painter (xlsx/view/renderViewport). */
export interface MeasureCached {
  (font: string, text: string): number
  /** The shaper this measures with where it can; `layoutCellBody` lays the cell's text out with it too. */
  shaper?: TextShaper
}
/** @internal With `shaper`, text it can set is measured by it and the rest by the canvas, as each is then drawn. */
export function textMeasurer(ctx: CanvasRenderingContext2D, shaper?: TextShaper): MeasureCached {
  const measureCache = new Map<string, number>()
  const measured: MeasureCached = (font: string, text: string): number => {
    const key = `${font}\n${text}`
    let w = measureCache.get(key)
    if (w === undefined) {
      w = shapedCellText(shaper, font, text)?.width
      if (w === undefined) {
        ctx.font = font
        w = ctx.measureText(text).width
      }
      measureCache.set(key, w)
    }
    return w
  }
  if (shaper) measured.shaper = shaper
  return measured
}

/** Merge lookups without expanding every covered cell (a giant merge used to
 * allocate one map entry per covered cell). Decisions match the old maps:
 * any covering range that is not anchored here wins; the last range anchored
 * at a cell supplies its merged extent. */
function staticMergeIndex(ranges: readonly XlsxMergeRange[]) {
  const anchor = new Map<string, XlsxMergeRange>()
  const entries: Array<{ rect: { r0: number; r1: number; c0: number; c1: number }; value: XlsxMergeRange }> = []
  for (const r of ranges) {
    anchor.set(`${r.minRow}:${r.minCol}`, r)
    if (isValidCoordinate(r.minRow, r.minCol) && isValidCoordinate(r.maxRow, r.maxCol) && r.minRow <= r.maxRow && r.minCol <= r.maxCol) {
      entries.push({ rect: { r0: r.minRow, r1: r.maxRow, c0: r.minCol, c1: r.maxCol }, value: r })
    }
  }
  const index = RectangleIndex.build(entries)
  return {
    /** Ranges intersecting one row (text overflow blockers). */
    inRow: (row: number) => isValidCoordinate(row, 0) ? index.collect({ r0: row, r1: row, c0: 0, c1: MAX_COLS - 1 }) : [],
    anchorAt: (row: number, col: number) => anchor.get(`${row}:${col}`),
    covers: (row: number, col: number) => isValidCoordinate(row, col)
      && index.firstWhere({ r0: row, r1: row, c0: col, c1: col }, r => r.minRow !== row || r.minCol !== col) !== undefined,
  }
}

/** Host formatting and text layout of one cell in the box (x, y, w, hh): the
 * single source of a cell's display text and geometry for both paths. */
/** @internal */
export function layoutCellBody(
  ctx: CanvasRenderingContext2D,
  sheet: XlsxSheet,
  cell: XlsxCell,
  x: number, y: number, w: number, hh: number,
  measured: MeasureCached,
  /** Room the text may use past the box (textOverflowAllowance). Absent: plain
   * text is unbounded and laid-out text clips to the box, as before S13. */
  overflow?: OverflowAllowance,
  /** Width-independent display text already formatted (and admitted) by the caller. */
  preformatted?: string,
  /** Allocation observer for any formatting this layout still does. */
  allocation?: FormatAllocation,
  /** Ruling S3-O: lay the value out (formattedText stays) but draw no text, under a painted showValue="0" bar. */
  suppressText?: boolean,
): CellBodyLayout {
  const out: CellBodyLayout = { x, y, w, h: hh, formattedText: '' }
  if (cell.style?.fillColor) out.fill = spreadsheetColor(cell.style.fillColor)
  // text (right-align numbers, left-align strings; alignment spans the merge)
  const fontAt = (sizePt: number) => cellFontString(cell.style, sizePt)
  const baseSize = cell.style?.fontSizePt ?? 10
  const rotated = cellTextRotation(cell.style?.textRotation) !== undefined
  // OOXML often authors default alignment fields on every cell. Those
  // retain ordinary placement; real alignment/wrapping/rotation needs
  // the measured local layout (including explicit no-wrap for255).
  const explicit = (cell.style?.horizontal !== undefined && cell.style.horizontal !== 'general')
    || (cell.style?.vertical !== undefined && cell.style.vertical !== 'bottom')
    || cell.style?.wrapText === true || rotated
  const isCenter = cell.valueIsError ?? (cell.formula !== undefined && isFormulaError(cell.value))
  // One indent level is one maximum digit width (measured, Excel 16.114).
  const indentPx = cell.style?.indentPx ?? (cell.style?.indent ?? 0) * (sheet.columnMetrics?.maxDigitWidthPx ?? sheet.maxDigitWidthPx ?? DEFAULT_COLUMN_METRICS.maxDigitWidthPx)
  // The laid-out text sits in the indented box, so General fitting, '#' overflow and
  // shrink-to-fit measure against that same width (the non-indented rules, applied to it:
  // Excel's indented overflow is unmeasured).
  const indent = explicit ? textIndent(cell.style, typeof cell.value === 'number', isCenter, w, indentPx) : 0
  const inner = Math.max(0, w - PADDING_L - PADDING_R - indent)
  const shrinkable = cell.style?.shrinkToFit === true && cell.style.wrapText !== true && !rotated
  let font = fontAt(baseSize), fontSize = baseSize
  // Excel decides fit with its Calibri metrics; a wider fallback face must not
  // turn a value Excel shows into '#' (its paint is then fitted below).
  // Calibri metrics stand in for Excel's whenever the cell is not measured in its own
  // face: a Calibri or default cell, or an authored face this host lacks (it paints in
  // the fallback stack). An available authored face (Courier New, Arial…) is measured
  // in itself, so a value it cannot fit shows '#' even where Calibri would fit it.
  let lenient: boolean | undefined
  // Text the shaper sets is in the cell's own face too, whatever the canvas has: it is measured and drawn in it.
  // That is judged per text (a face may lack a glyph, and the canvas then draws that text), so it is not cached.
  const shaper = measured.shaper
  const excelFits = (text: string): boolean => (lenient ??= isCalibriFace(cell.style?.fontName) || !cellFaceAvailable(ctx, cell.style?.fontName))
    && (isCalibriFace(cell.style?.fontName) || !shapedCellText(shaper, font, text))
    && (calibriWidth(text, fontSize, cell.style?.bold) ?? Infinity) <= inner + EXCEL_FIT_TOLERANCE_PX
  // Shrink-to-fit keeps full General precision and scales the font instead.
  const fitsGeneral = !rotated && !shrinkable ? (text: string) => measured(font, text) <= inner : undefined
  let generalNoFit = false
  const formatted = preformatted ?? renderCellText(cell.value, cell.style, sheet.semantics, sheet, fitsGeneral, () => { generalNoFit = true }, allocation)
  let style = cell.style
  if (shrinkable && formatted !== '') {
    // Never larger than authored. Above the floor the text fits; at the floor a
    // number shows '#' and text is held to its own cell — it never spills.
    const size = shrunkFontSize(baseSize, inner, size => measured(fontAt(size), formatted))
    if (size < baseSize) {
      if (size >= MIN_SHRINK_FONT_PT) {
        font = fontAt(size); fontSize = size
        style = { ...cell.style!, fontSizePt: size }
      } else if (typeof cell.value !== 'number') {
        const floor = Math.min(baseSize, MIN_SHRINK_FONT_PT)
        font = fontAt(floor); fontSize = floor
        style = { ...cell.style!, fontSizePt: floor }
        overflow = NO_OVERFLOW
      }
    }
  }
  const text = numericOverflowText(cell, formatted, font, w - indent, measured, generalNoFit, excelFits, allocation)
  if (text === formatted && typeof cell.value === 'number' && !cell.valueIsError && !rotated && cell.style?.wrapText !== true && measured(font, text) > inner && excelFits(text)) {
    // Excel shows it in full; the fallback face is wider, so fit the paint to
    // the cell (as shrink-to-fit would) instead of spilling a number.
    const size = shrunkFontSize(fontSize, inner, size => measured(fontAt(size), text))
    if (size >= MIN_SHRINK_FONT_PT) {
      font = fontAt(size); fontSize = size
      style = { ...(style ?? { numFmtId: 0 }), fontSizePt: size }
    }
  }
  out.formattedText = text
  if (text !== '' && !suppressText) {
    // A colour section ([Red], [Color n]) overrides the font colour.
    const code = displayFormatCode(cell.style, sheet.semantics)
    const color = (code !== undefined && cell.value !== null ? formatColor(cell.value, code, allocation) : undefined) ?? (style?.color ? spreadsheetColor(style.color) : '#000000')
    if (explicit) {
      ctx.fillStyle = color
      ctx.font = font
      out.text = { ...layoutCellText(ctx, text, style, typeof cell.value === 'number', x, y, w, hh, color, isCenter, overflow, indentPx, shaper), font }
    } else {
      // Preserve accepted ordinary default horizontal layout exactly.
      ctx.font = font
      // The authored string, not `ctx.font` read back: a browser normalises that (px units, bare family names),
      // and the shaper, which draws from the authored string, would not know it.
      const textW = measured(font, text)
      const tx = typeof cell.value === 'number'
        ? x + w - PADDING_R - textW
        : isCenter
          ? x + (w - textW) / 2
          : x + PADDING_L
      const ty = y + hh - (hh - (style?.fontSizePt ?? 10) * (96 / 72)) / 2
      out.text = { kind: 'plain', text, font, color, tx, ty, width: textW }
      // Text reaching past the room its empty neighbours give is clipped there.
      const band = overflowBand(x, w, tx, textW, overflow)
      if (band) out.text.clipX = band
    }
    if (style?.underline || style?.strike) out.text.decoration = { ...(style.underline ? { underline: style.underline } : {}), ...(style.strike ? { strike: true } : {}), sizePx: (style.fontSizePt ?? 10) * 96 / 72 }
  }
  if (cell.style?.borders) out.borders = cell.style.borders
  if (cell.style?.borderColors) out.borderColors = cell.style.borderColors
  return out
}

/** SpreadsheetML colours (styles.xml fills, fonts, borders) are ARGB whose alpha
 * byte Excel ignores: openpyxl writes every opaque colour as 00RRGGBB. The shared
 * resolver keeps DrawingML/WordprocessingML alpha semantics for DOCX/PPTX. */
/** @internal */
export function spreadsheetColor(raw: string): string {
  const hex = raw.trim().replace(/^#/, '')
  return /^[0-9a-f]{8}$/i.test(hex) ? `#${hex.slice(2).toUpperCase()}` : resolveColor(raw)
}

/** Sub-pixel slack for Excel's integer-pixel layout of Calibri advances. */
const EXCEL_FIT_TOLERANCE_PX = 0.5
/** Smallest shrink-to-fit size; below it a number shows '#' (Excel's own floor is lower). */
const MIN_SHRINK_FONT_PT = 4
/** The font size (0.1 pt steps) at which the text fits `inner`; `base` when it already fits. */
function shrunkFontSize(base: number, inner: number, widthAt: (sizePt: number) => number): number {
  const natural = widthAt(base)
  if (natural <= inner) return base
  let size = natural > 0 ? Math.floor(base * inner / natural * 10) / 10 : 0
  while (size >= MIN_SHRINK_FONT_PT && widthAt(size) > inner) size = Math.round((size - 0.1) * 10) / 10
  return size
}

/** The horizontal clip [x0, x1] for text spanning [tx, tx + textW] in the box
 * [x, x + w], or undefined when the allowance covers it (no clip, as before). */
function overflowBand(x: number, w: number, tx: number, textW: number, overflow: OverflowAllowance | undefined): { x0: number; x1: number } | undefined {
  if (!overflow) return undefined
  const needLeft = Math.max(0, x - tx), needRight = Math.max(0, tx + textW - (x + w))
  if (needLeft <= overflow.left && needRight <= overflow.right) return undefined
  return { x0: x - Math.min(needLeft, overflow.left), x1: x + w + Math.min(needRight, overflow.right) }
}

/**
 * Excel fidelity (S13 V4): a number/date/time whose formatted text does not
 * fit the cell interior is shown as '#' repeated to fill it (at least one) —
 * never clipped digits, never spilled into a neighbour. General has already
 * dropped decimals and tried scientific notation and signals "nothing fits"
 * with a single '#'. Text (and an authored '@' text format), booleans and
 * errors keep their existing overflow/clip behaviour; wrapped and rotated
 * cells keep their measured layout. A shrink-to-fit cell reaches this only
 * when even the minimum font size does not fit. Measurement uses the same
 * font string the cell paints with.
 * Only the painted string changes: cellDisplayText (find, accessible value)
 * keeps the real formatted value.
 */
function numericOverflowText(cell: XlsxCell, text: string, font: string, w: number, measured: MeasureCached, generalNoFit: boolean, excelFits?: (text: string) => boolean, allocation?: FormatAllocation): string {
  if (typeof cell.value !== 'number' || text === '' || cell.valueIsError) return text
  const style = cell.style
  if (style?.wrapText === true || cellTextRotation(style?.textRotation) !== undefined) return text
  // Eligibility comes from the value type and the SELECTED format section, not
  // from the output string: a number shown through an '@' section is text.
  if (style?.formatCode !== undefined && numericSectionIsText(cell.value, style.formatCode, allocation)) return text
  const inner = Math.max(0, w - PADDING_L - PADDING_R)
  if (!generalNoFit && (measured(font, text) <= inner || excelFits?.(text))) return text
  const glyph = measured(font, '#')
  return '#'.repeat(Math.max(1, glyph > 0 ? Math.floor(inner / glyph) : 1))
}

/** Replay one cell layout at its own coordinates; returns the deferred border. */
/** @internal */
export function paintCellLayout(ctx: CanvasRenderingContext2D, layout: CellBodyLayout, extent: { width: number; height: number }, phase: 'all' | 'fill' | 'content' = 'all',
  /** The shaper the layout was measured with (`MeasureCached.shaper`): its text is drawn by it too. */
  shaper?: TextShaper): (() => void) | undefined {
  const { x, y, w, h: hh } = layout
  if (layout.fill && phase !== 'content') {
    ctx.fillStyle = layout.fill
    ctx.fillRect(x, y, w, hh)
  }
  if (phase === 'fill') return undefined
  const text = layout.text
  if (text) {
    const group = (ctx as TextRecordingContext)[RECORD_GROUP]
    // One decoration scope per decorated cell: its text, then its own lines.
    const decorated = text.decoration && !(text.kind === 'layout' && text.stacked) ? (ctx as TextRecordingContext)[PAINT_DECORATION] : undefined
    group?.(layout)
    try {
      ctx.fillStyle = text.color
      ctx.font = text.font
      decorated?.('text')
      // Plain text: the shaper draws what it measured (and tells a recording context, which hears only fillText).
      const fillPlain = (value: string, tx: number, ty: number, width: number) => {
        const shaped = shapedCellText(shaper, text.font, value)
        if (!shaped) { ctx.fillText(value, tx, ty); return }
        shaper!.paint(ctx, shaped, tx, ty)
        const record = (ctx as TextRecordingContext)[RECORD_TEXT]
        // Search and selection place carets where the shaper set each cluster.
        record?.(value, tx, ty, width, undefined, undefined, Math.abs(shaped.width - width) < .5 ? shaper!.carets?.(shaped) : undefined)
      }
      if (text.kind === 'layout') paintCellText(ctx, text, shaper)
      else if (text.clipX) {
        // Horizontal clip only: plain text keeps its unclipped vertical extent.
        ctx.save()
        ctx.beginPath()
        ctx.rect(text.clipX.x0, y - hh * 8, text.clipX.x1 - text.clipX.x0, hh * 17)
        ctx.clip()
        ctx.textBaseline = 'alphabetic'
        fillPlain(text.text, text.tx, text.ty, text.width)
        decorated?.('line')
        if (text.decoration) paintDecoration(ctx, text.decoration, text.tx, text.ty, text.width, x, w)
        ctx.restore()
      } else {
        ctx.textBaseline = 'alphabetic'; fillPlain(text.text, text.tx, text.ty, text.width)
        decorated?.('line')
        if (text.decoration) paintDecoration(ctx, text.decoration, text.tx, text.ty, text.width, x, w)
      }
      if (text.kind === 'layout' && text.decoration && !text.stacked) { decorated?.('line'); paintLayoutDecoration(ctx, text, x, w) }
    } finally { decorated?.(false); group?.(undefined) }
  }
  // borders (anchor draws the merged rect's outline)
  const b = layout.borders
  if (!b) return undefined
  const colors = layout.borderColors
  return () => {
    const draw = (side: 'left' | 'right' | 'top' | 'bottom', x1: number, yy1: number, x2: number, yy2: number) => {
      const name = b[side]
      if (!name) return
      const spec = BORDER_STYLES[name] ?? BORDER_STYLES.thin
      const vertical = x1 === x2
      ctx.strokeStyle = colors?.[side] ? spreadsheetColor(colors[side]!) : '#000000'
      ctx.lineWidth = spec.width
      ctx.setLineDash(spec.dash ?? [])
      // A double border is two 1px lines straddling the grid line; wider
      // strokes centre on it (odd widths on the pixel, even on its edge) and
      // square their caps so adjoining sides meet at the corners.
      ctx.lineCap = spec.width > 1 ? 'square' : 'butt'
      const centre = spec.width % 2 ? 0.5 : 0
      for (const offset of spec.double ? [-1, 1] : [0]) {
        // Upper clamp only: interactive bodies sit at the origin and replay
        // under a translation, so a lower clamp would move every left/top side.
        const at = (v: number, limit: number) => Math.min(v + centre + offset, limit - spec.width / 2)
        const ex = (v: number) => Math.min(v + 0.5, extent.width - 0.5), ey = (v: number) => Math.min(v + 0.5, extent.height - 0.5)
        ctx.beginPath()
        // Keep outer borders within the worksheet bitmap instead of
        // clipping the right/bottom stroke completely off the canvas.
        if (vertical) { ctx.moveTo(at(x1, extent.width), ey(yy1)); ctx.lineTo(at(x2, extent.width), ey(yy2)) }
        else { ctx.moveTo(ex(x1), at(yy1, extent.height)); ctx.lineTo(ex(x2), at(yy2, extent.height)) }
        ctx.stroke()
      }
      ctx.setLineDash([])
      ctx.lineCap = 'butt'
    }
    draw('left', x, y, x, y + hh)
    draw('right', x + w, y, x + w, y + hh)
    draw('top', x, y, x + w, y)
    draw('bottom', x, y + hh, x + w, y + hh)
    ctx.lineWidth = 1
  }
}

/** Underline and strikethrough of one run of text whose baseline starts at
 * (tx, ty) and spans `width`, in the current transform. Accounting underlines
 * sit below the descenders and span the cell box [cellX, cellX + cellW]. */
function paintDecoration(ctx: CanvasRenderingContext2D, d: CellTextDecoration, tx: number, ty: number, width: number, cellX?: number, cellW?: number): void {
  const t = Math.max(1, Math.round(d.sizePx / 16))
  const line = (x0: number, w: number, y: number) => ctx.fillRect(x0, Math.round(y), w, t)
  if (d.strike) line(tx, width, ty - d.sizePx * 0.27)
  if (!d.underline) return
  const accounting = d.underline === 'singleAccounting' || d.underline === 'doubleAccounting'
  const x0 = accounting && cellX !== undefined && cellW !== undefined ? cellX + 1 : tx
  const w = accounting && cellX !== undefined && cellW !== undefined ? Math.max(0, cellW - 2) : width
  const y = ty + Math.max(1, Math.round(d.sizePx * (accounting ? 0.22 : 0.11)))
  line(x0, w, y)
  if (d.underline === 'double' || d.underline === 'doubleAccounting') line(x0, w, y + 2 * t)
}
/** Decorations of a laid-out (aligned, wrapped or rotated) cell text: each
 * segment in its own baseline frame, clipped as the text is. Accounting
 * underlines span the cell only when the text is unrotated. */
function paintLayoutDecoration(ctx: CanvasRenderingContext2D, text: Extract<NonNullable<CellBodyLayout['text']>, { kind: 'layout' }>, cellX: number, cellW: number): void {
  const d = text.decoration!
  ctx.save()
  try {
    ctx.beginPath()
    ctx.rect(text.clip.x, text.clip.y, text.clip.width, text.clip.height)
    ctx.clip()
    for (const line of text.layout.lines) for (const segment of line.segments) {
      if (segment.text === '\n' || segment.width <= 0) continue
      const m = segment.transform ?? { a: 1, b: 0, c: 0, d: 1, e: segment.x, f: line.baseline }
      if (!text.rotation && m.a === 1 && m.b === 0 && m.c === 0 && m.d === 1) {
        paintDecoration(ctx, d, m.e, m.f, segment.width, cellX, cellW)
        continue
      }
      ctx.save()
      ctx.transform(m.a, m.b, m.c, m.d, m.e, m.f)
      paintDecoration(ctx, d, 0, 0, segment.width)
      ctx.restore()
    }
  } finally { ctx.restore() }
}

/** Excel's border line styles (ECMA-376 ST_BorderStyle) at 100% zoom. */
const BORDER_STYLES: Record<string, { width: number; dash?: number[]; double?: boolean }> = {
  thin: { width: 1 },
  hair: { width: 1, dash: [1, 1] },
  dotted: { width: 1, dash: [1, 2] },
  dashed: { width: 1, dash: [3, 1] },
  dashDot: { width: 1, dash: [9, 3, 3, 3] },
  dashDotDot: { width: 1, dash: [9, 3, 3, 3, 3, 3] },
  medium: { width: 2 },
  mediumDashed: { width: 2, dash: [9, 3] },
  mediumDashDot: { width: 2, dash: [9, 3, 3, 3] },
  mediumDashDotDot: { width: 2, dash: [9, 3, 3, 3, 3, 3] },
  slantDashDot: { width: 2, dash: [11, 1, 5, 1] },
  thick: { width: 3 },
  double: { width: 1, double: true },
}

/** Drawings are positioned in worksheet CSS pixels by the parser; both paths
 * paint them in the same (translated) sheet space. */
/** @internal */
export function paintSheetDrawings(sheet: XlsxSheet, drawings: readonly XlsxDrawing[], ctx: CanvasRenderingContext2D, prepared?: RenderSheetAssets): void {
  const math = prepared?.math
  if (drawings.length) paintScene(drawings, ctx, {
    images: prepared?.images,
    paintContent(node, context, w, h) {
      if (!node.content) return
      if (node.content.kind === 'slicer' || node.content.kind === 'timeline') {
        paintControlIn(context, node.content, w, h, family => JSON.stringify(prepared?.resolveFont?.(family) ?? family))
        return
      }
      paintDrawingContent(node.content, context, w, h, {
        assets: prepared,
        // The sheet's shaper rides on its resolver; the CSS wrapper built here carries it on to the chart painter.
        fontFamilyCss: withAttachedShaper((family: string) => JSON.stringify(prepared?.resolveFont?.(family) ?? family), attachedShaper(prepared?.resolveFont)),
        paintDiagramText(shape, c, width, height) { if (shape.textBody) paintTextBody(shape.textBody, c, 0, 0, width, height, prepared?.resolveFont ?? (f => f), sheet.drawingTheme) },
        paintTextbox(content, c, width, height) { paintTextBody({ paragraphs: content.paragraphs, anchor: 't', wrap: true, insetLeftEmu: content.insets.left, insetTopEmu: content.insets.top, insetRightEmu: content.insets.right, insetBottomEmu: content.insets.bottom }, c, 0, 0, width, height, prepared?.resolveFont ?? (f => f), sheet.drawingTheme) },
      })
    },
    // Only Choice shapes hold equation runs; any other text lays out as it would without the context.
    paintText(node, context, w, h) { if (node.textBody) paintTextBody(node.textBody, context, 0, 0, w, h, prepared?.resolveFont ?? (f => f), sheet.drawingTheme, math ? { math } : undefined) },
    ...(math ? { mathChoice: (node: XlsxDrawing) => { const resolved = resolveMathAlternate(node, math); return resolved.use === 'choice' ? resolved.shapes : undefined } } : {}),
  })
}

/** @internal The horizontal band [x0, x1] of a laid-out body whose single line
 * of text is painted past its own box into empty neighbours (S13), widened to
 * cover the box; undefined when the text stays inside it. */
export function spillSpan(body: CellBodyLayout): { x0: number; x1: number } | undefined {
  const text = body.text
  if (!text) return undefined
  let x0: number, x1: number
  if (text.kind === 'plain') {
    x0 = text.clipX ? Math.max(text.tx, text.clipX.x0) : text.tx
    x1 = text.clipX ? Math.min(text.tx + text.width, text.clipX.x1) : text.tx + text.width
  } else {
    if (text.wrap || text.rotation || text.stacked) return undefined
    x0 = text.clip.x
    x1 = text.clip.x + text.clip.width
  }
  if (x0 >= body.x && x1 <= body.x + body.w) return undefined
  return { x0: Math.min(x0, body.x), x1: Math.max(x1, body.x + body.w) }
}
/** @internal Gridline spans a region cell's fill covers (regionGrid.ts), stroked like gridlines in that fill. */
export function paintCoveredLines(ctx: CanvasRenderingContext2D, covered: ReadonlyArray<{ color: string; vertical: boolean; at: number; segments: ReadonlyArray<readonly [number, number]> }>, origin: { x: number; y: number } = { x: 0, y: 0 }): void {
  for (const line of covered) {
    if (!line.segments.length) continue
    ctx.strokeStyle = line.color
    ctx.beginPath()
    for (const [a, b] of line.segments) {
      if (line.vertical) { ctx.moveTo(line.at - origin.x + 0.5, a - origin.y + 0.5); ctx.lineTo(line.at - origin.x + 0.5, b - origin.y + 0.5) }
      else { ctx.moveTo(a - origin.x + 0.5, line.at - origin.y + 0.5); ctx.lineTo(b - origin.x + 0.5, line.at - origin.y + 0.5) }
    }
    ctx.stroke()
  }
}
/**
 * The static painter's styled-region gridline rule (see viewportRegionLines), asked
 * only along the part of each line the viewport can show (PR #55 P1 follow-up).
 * A line segment [a, b] strokes [a + 0.5, b + 0.5] across the line, so hiding or
 * covering the band of cell k changes pixels only when (starts[k] + 0.5,
 * starts[k + 1] + 0.5) meets the viewport; bands within 1px of it on either side
 * are kept, the rest change nothing but off-page geometry. Each kept band still
 * consults the cells on both sides of the line, so a line on the page edge sees
 * its off-page neighbour. Whole-sheet paints keep every band.
 */
function staticRegionLines(sheet: XlsxSheet, colX: number[], rowY: number[], cols: number, rows: number, vp: SheetViewport, styles?: RegionStyleLayer):
  { lines(segments: Array<[number, number]>, line: number, vertical: boolean): Array<[number, number]>; covered: Array<{ color: string; vertical: boolean; at: number; segments: Array<[number, number]> }> } | undefined {
  const rowSpan = bandWindow(rowY, rows, vp.y - 1, vp.y + vp.height + 1)
  const colSpan = bandWindow(colX, cols, vp.x - 1, vp.x + vp.width + 1)
  const lineRule = regionGrid(sheet, ownStyleLookup(sheet, rowSpan, colSpan), styles)
  if (!lineRule) return undefined
  const covered: Array<{ color: string; vertical: boolean; at: number; segments: Array<[number, number]> }> = []
  return {
    covered,
    lines(segments, line, vertical) {
      const hidden: Array<[number, number]> = []
      const starts = vertical ? rowY : colX, count = vertical ? rows : cols
      for (const r of lineRule.rects) {
        if (vertical ? line < r.minCol || line > r.maxCol + 1 : line < r.minRow || line > r.maxRow + 1) continue
        const [from, until] = vertical ? rowSpan : colSpan
        for (let k = Math.max(0, from, vertical ? r.minRow : r.minCol), to = Math.min(count - 1, until, vertical ? r.maxRow : r.maxCol); k <= to; k++) {
          const rule = vertical ? lineRule.line(k, line - 1, k, line) : lineRule.line(line - 1, k, line, k)
          if (rule === undefined) continue
          hidden.push([starts[k], starts[k + 1]])
          if (rule) covered.push({ color: spreadsheetColor(rule), vertical, at: vertical ? colX[line] : rowY[line], segments: intersectInterval(segments, starts[k], starts[k + 1]) })
        }
      }
      return subtractIntervals(segments, hidden)
    },
  }
}
/** A cell's own style by source coordinates, indexed on first use. */
function ownStyleLookup(sheet: XlsxSheet, rows: [number, number], cols: [number, number]): (row: number, col: number) => XlsxCellStyle | undefined {
  let index: Map<number, XlsxCellStyle | undefined> | undefined
  return (row, col) => {
    if (!index) {
      index = new Map()
      for (const r of sheet.rows) for (const c of r.cells) {
        const row = cellSourceRow(r, c)
        // Include neighbours on either side of the clipped page's gridlines.
        if (row < rows[0] - 1 || row > rows[1] + 1 || c.col < cols[0] - 1 || c.col > cols[1] + 1) continue
        index.set(row * MAX_COLS + c.col, c.style)
      }
    }
    return index.get(row * MAX_COLS + col)
  }
}
/** Spill bands of laid-out bodies, with the rows they occupy. */
function spillBands(bodies: readonly CellBodyLayout[]): Array<{ x0: number; x1: number; y0: number; y1: number }> {
  const out: Array<{ x0: number; x1: number; y0: number; y1: number }> = []
  for (const body of bodies) {
    const span = spillSpan(body)
    if (span) out.push({ ...span, y0: body.y, y1: body.y + body.h })
  }
  return out
}
/** Vertical gridline segments at x minus the rows where a spill band
 * crosses x strictly inside it (a clip at a blocking neighbour keeps its edge). */
function withoutSpills(segments: Array<[number, number]>, x: number, spills: ReadonlyArray<{ x0: number; x1: number; y0: number; y1: number }>): Array<[number, number]> {
  const hidden = spills.filter(band => band.x0 < x && x < band.x1).map(band => [band.y0, band.y1] as [number, number])
  if (!hidden.length) return segments
  hidden.sort((a, b) => a[0] - b[0])
  const out: Array<[number, number]> = []
  for (const [start, end] of segments) {
    let pos = start
    for (const [h0, h1] of hidden) {
      if (h1 <= pos || h0 >= end) continue
      if (h0 > pos) out.push([pos, h0])
      pos = Math.max(pos, h1)
    }
    if (pos < end) out.push([pos, end])
  }
  return out
}

/**
 * Visible segments of one grid boundary. For vertical boundaries, `index` is
 * the column index and hidden intervals come from merges whose row span
 * covers this boundary's column-crossing. `vertical=true` → x fixed at
 * boundary `index`, hidden y intervals derived from row spans.
 */
function visibleSegments(
  index: number,
  ranges: XlsxMergeRange[],
  starts: number[],
  total: number,
  vertical: boolean,
): Array<[number, number]> {
  // hidden intervals along the boundary's axis
  const hidden: Array<[number, number]> = []
  for (const r of ranges) {
    const interior = vertical
      ? index > r.minCol && index <= r.maxCol
      : index > r.minRow && index <= r.maxRow
    if (!interior) continue
    // A merge starting beyond the grid has no boundary inside it; it must not
    // mask from the origin. Its far edge still clamps to the grid extent.
    const first = starts[vertical ? r.minRow : r.minCol]
    if (first === undefined) continue
    hidden.push([first, starts[(vertical ? r.maxRow : r.maxCol) + 1] ?? total])
  }
  if (hidden.length === 0) return [[0, total]]
  hidden.sort((a, b) => a[0] - b[0])
  const segs: Array<[number, number]> = []
  let pos = 0
  for (const [h1, h2] of hidden) {
    if (h1 > pos) segs.push([pos, h1])
    pos = Math.max(pos, h2)
  }
  if (pos < total) segs.push([pos, total])
  return segs
}

const PADDING_L = 3
const PADDING_R = 3
