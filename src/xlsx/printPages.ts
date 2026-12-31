/**
 * A sheet as paper pages, for print: the sheet's own paper size, orientation,
 * margins and scale (Excel's defaults where it sets none), broken between rows
 * and columns so no cell is cut in two. Pages run down, then across, as Excel
 * orders them by default.
 */
import { paintWatermark, type ResolvedWatermark, type WatermarkOptions } from '../core/watermark'
import { computePrintMetrics, renderSheet, STATIC_SHEET_BUDGET, type GridMetrics, type PrintMetrics, type RenderSheetAssets } from './render'
import type { XlsxSheet } from './types'

/** A span of the sheet along one axis, in sheet px. */
export type PrintBand = readonly [start: number, end: number]
export interface SheetPrintPlan {
  print: PrintMetrics
  /** Column bands, left to right. */
  across: PrintBand[]
  /** Row bands, top to bottom. */
  down: PrintBand[]
  /** `across.length × down.length`. */
  pages: number
}

/**
 * Cuts `total` px into bands of at most `room` px, at the edges between `sizes`
 * (rows or columns) where one fits. A single row or column larger than a page,
 * and anything past the last edge (a drawing that overhangs the grid), is cut
 * at the page edge instead.
 */
export function printBands(sizes: readonly number[], total: number, room: number, maxBands: number = STATIC_SHEET_BUDGET.maxPrintPages): PrintBand[] | undefined {
  const bands: PrintBand[] = []
  if (!(room > 0) || !(total > 0)) return [[0, Math.max(0, total)]]
  let start = 0, edge = 0, last = 0, over = false
  const cut = (to: number) => {
    // A cut that does not advance (room below what a float can add) or one band too many ends the plan.
    if (!(to > start) || bands.length >= maxBands) { over = true; return }
    bands.push([start, to]); start = to
  }
  // A hair of tolerance: a band that fills its page exactly is not a page too long.
  const fits = (to: number) => to - start <= room + 1e-6
  const reach = (to: number) => {
    while (!over && !fits(to)) cut(last > start && fits(last) ? last : start + room)
    last = to
  }
  for (const size of sizes) {
    if (over || edge >= total) break
    edge = Math.min(total, edge + (size > 0 ? size : 0))
    reach(edge)
  }
  reach(total)
  if (!over && total > start) cut(total)
  if (over) return undefined
  return bands.length ? bands : [[0, total]]
}

/** Less printable room than this (in px, each way) is margins that leave no page: the sheet prints as one unit. */
const MIN_PRINTABLE_PX = 24

/** The sheet's pages, or undefined when it has more than the static print budget allows. */
export function planSheetPrint(sheet: XlsxSheet, metrics: GridMetrics): SheetPrintPlan | undefined {
  const print = computePrintMetrics(sheet, metrics)
  if (!(print.printable.width >= MIN_PRINTABLE_PX && print.printable.height >= MIN_PRINTABLE_PX)) return undefined
  // Fit-to-page counts pages on the continuous sheet; breaks moved back to cell edges can need one more. The scale
  // comes down until the cell-aligned pages are within the authored limit (never below Excel's 10%).
  const fit = sheet.pageSetup?.fitToPage ? { wide: sheet.pageSetup.fitToWidth ?? 0, tall: sheet.pageSetup.fitToHeight ?? 0 } : undefined
  let across: PrintBand[] | undefined, down: PrintBand[] | undefined
  for (let tries = 0; ; tries++) {
    across = printBands(metrics.colWidthsPx, metrics.widthPx, print.printable.width / print.scale)
    down = across && printBands(metrics.rowHeightsPx, metrics.heightPx, print.printable.height / print.scale)
    if (!across || !down) return undefined
    const over = !!fit && ((fit.wide > 0 && across.length > fit.wide) || (fit.tall > 0 && down.length > fit.tall))
    if (!over || print.scale <= 0.1 || tries >= 200) break
    print.scale = Math.max(0.1, print.scale * 0.98)
  }
  const pages = across.length * down.length
  return pages > STATIC_SHEET_BUDGET.maxPrintPages ? undefined : { print, across, down, pages }
}

/** Paints page `index` (down, then across) on a paper-sized surface. */
export function renderSheetPrintPage(
  sheet: XlsxSheet, ctx: CanvasRenderingContext2D, metrics: GridMetrics, plan: SheetPrintPlan, index: number,
  watermark?: WatermarkOptions | ResolvedWatermark, prepared?: RenderSheetAssets,
): void {
  if (!Number.isSafeInteger(index) || index < 0 || index >= plan.pages) throw new RangeError('Print page is outside the page grid')
  const [x0, x1] = plan.across[Math.floor(index / plan.down.length)]!
  const [y0, y1] = plan.down[index % plan.down.length]!
  const { paperPx, printable, scale } = plan.print
  ctx.save()
  try {
    ctx.fillStyle = '#ffffff'
    ctx.fillRect(0, 0, paperPx.width, paperPx.height)
    // A cell border is centred on its edge, so the last column's and row's reach a pixel past the band: the clip
    // takes that pixel in (never past the printable area), or a table would lose its border at every page break.
    const edge = 1 / scale
    const w = Math.min((x1 - x0 + edge) * scale, printable.width + 1), h = Math.min((y1 - y0 + edge) * scale, printable.height + 1)
    ctx.save()
    ctx.beginPath()
    ctx.rect(printable.x, printable.y, w, h)
    ctx.clip()
    ctx.translate(printable.x, printable.y)
    ctx.scale(scale, scale)
    renderSheet(sheet, ctx, metrics, undefined, prepared, { x: x0, y: y0, width: x1 - x0, height: y1 - y0 })
    ctx.restore()
    // The watermark belongs to the paper, not to the sheet, and goes on last: the sheet starts by painting its own
    // window white, which would erase a mark drawn first.
    if (watermark) paintWatermark(ctx, { widthPx: paperPx.width, heightPx: paperPx.height }, watermark)
  } finally { ctx.restore() }
}
