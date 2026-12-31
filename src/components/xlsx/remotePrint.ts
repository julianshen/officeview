/**
 * Print for a worker-backed (large-file) workbook. Its cells live in the worker, so no static sheet can be drawn; the
 * pages are drawn the way the screen is: a page is a frame over its band of the sheet, its rows are read into the row
 * cache first, and the tile renderer paints it. One page is read, painted and released at a time.
 *
 * Pages are paper pages like a resident sheet's (`planSheetPrint`): the sheet's paper, margins and scale, broken at
 * row and column edges, ordered down then across. Only the used range prints.
 */
import type { Paintable } from '../../render/paint'
import type { XlsxSheet } from '../../xlsx/types'
import type { AxisMetrics, LogicalCellBox, ProfileId } from '../../xlsx/view/contracts'
import type { SourceRect } from '../../xlsx/view/coordinates'
import { computePrintMetrics, STATIC_SHEET_BUDGET } from '../../xlsx/render'
import type { GridMetrics } from '../../xlsx/render'
import { paintWatermark, type ResolvedWatermark } from '../../core/watermark'
import { paneSurfaceBytes, SheetTileRenderer, type SheetFrame } from './sheetTiles'

/** Less printable room than this (px, each way) leaves no page. */
const MIN_PRINTABLE_PX = 24
/** How long one page may wait for its rows. */
export const REMOTE_PRINT_PAGE_MS = 30_000
const POLL_MS = 40

type Band = readonly [start: number, end: number]

/** Bands of at most `room` px over [0, total), cut at index edges of `axis`; undefined past `max` bands. */
export function axisBands(axis: Pick<AxisMetrics, 'start' | 'locate'>, total: number, room: number, max: number): Band[] | undefined {
  if (!(total > 0) || !(room > 0)) return [[0, Math.max(0, total)]]
  const bands: Band[] = []
  let start = 0
  while (total - start > room + 1e-6) {
    if (bands.length >= max) return undefined
    const limit = start + room
    // The index the limit falls in starts the next page, unless it is wider than a page: then it is cut through.
    const index = axis.locate(Math.min(limit + 1e-6, total - 1e-6))
    const edge = index === null ? limit : axis.start(index)
    const end = edge > start + 1e-6 ? Math.min(edge, limit) : limit
    if (!(end > start)) return undefined
    bands.push([start, end]); start = end
  }
  if (bands.length >= max) return undefined
  bands.push([start, total])
  return bands
}

export interface RemotePrintInput {
  sheet: XlsxSheet
  metrics: { rows: AxisMetrics; cols: AxisMetrics }
  /** The sheet's used range, when the source knows it: nothing past it prints. */
  used?: SourceRect | undefined
  profile: ProfileId
  /** The screen's frame moved over `box` at `scale` device px per sheet px, with no frozen panes and no watermark. */
  frameAt(box: LogicalCellBox, scale: number): SheetFrame
  /** Asks for the rows of `box` and answers the parts still loading. */
  pendingIn(box: LogicalCellBox, scale: number): readonly LogicalCellBox[]
  /** Starts a new page-read allowance (the screen starts one per frame). */
  beginFrame(): void
  watermark?: ResolvedWatermark | undefined
  createCanvas(): HTMLCanvasElement
}

/** The sheet's paper pages, or undefined when there are more than the print budget allows or the margins leave no page. */
export function remotePrintPages(input: RemotePrintInput): Paintable[] | undefined {
  const { metrics, used } = input
  const end = (axis: AxisMetrics, last: number | undefined) => {
    const total = axis.totalCss()
    if (last === undefined || !(axis.logicalCount > 0)) return total
    const index = Math.min(axis.logicalCount - 1, Math.max(0, last))
    return Math.min(total, axis.start(index) + axis.size(index))
  }
  const width = end(metrics.cols, used?.c1), height = end(metrics.rows, used?.r1)
  const print = computePrintMetrics(input.sheet, { widthPx: width, heightPx: height } as GridMetrics)
  const { printable, paperPx, scale } = print
  if (!(printable.width >= MIN_PRINTABLE_PX && printable.height >= MIN_PRINTABLE_PX) || !(width > 0) || !(height > 0)) return undefined
  const max = STATIC_SHEET_BUDGET.maxPrintPages
  const across = axisBands(metrics.cols, width, printable.width / scale, max)
  const down = across && axisBands(metrics.rows, height, printable.height / scale, max)
  if (!across || !down || across.length * down.length > max) return undefined
  // Twice the printed size, like every print page. A band is at most the printable area over the scale, so its canvas
  // is at most twice the printable area however small fit-to-page makes the scale (never a floor on this: a floor would
  // size the canvas by the sheet, not by the paper).
  const device = Math.min(3, 2 * scale)
  const spec = { widthPx: paperPx.width, heightPx: paperPx.height }
  return Array.from({ length: across.length * down.length }, (_, index): Paintable => {
    const [x0, x1] = across[Math.floor(index / down.length)]!, [y0, y1] = down[index % down.length]!
    const box = { x: x0, y: y0, width: x1 - x0, height: y1 - y0 }
    let drawn: HTMLCanvasElement | undefined
    const draw = (): { canvas: HTMLCanvasElement; pending: boolean } => {
      const canvas = drawn ?? input.createCanvas()
      canvas.width = Math.max(1, Math.round(box.width * device)); canvas.height = Math.max(1, Math.round(box.height * device))
      const renderer = new SheetTileRenderer(input.profile, paneSurfaceBytes(box, device))
      try {
        input.beginFrame()
        const waiting = input.pendingIn(box, device).length > 0
        renderer.present(canvas.getContext('2d')!, input.frameAt(box, device))
        return { canvas, pending: waiting || renderer.stats.pendingTiles > 0 }
      } finally { renderer.dispose() }
    }
    return {
      spec,
      async prepare(signal) {
        const until = Date.now() + REMOTE_PRINT_PAGE_MS
        for (;;) {
          if (signal.aborted) return
          const { canvas, pending } = draw()
          drawn = canvas
          if (!pending) return
          if (Date.now() > until) { canvas.width = canvas.height = 0; drawn = undefined; throw new Error('Print page did not load') }
          await new Promise(resolve => setTimeout(resolve, POLL_MS))
        }
      },
      paint(ctx) {
        const canvas = drawn ?? draw().canvas
        drawn = undefined
        ctx.drawImage(canvas, 0, 0, canvas.width, canvas.height, printable.x, printable.y, box.width * scale, box.height * scale)
        canvas.width = canvas.height = 0
        if (input.watermark) paintWatermark(ctx, spec, input.watermark)
      },
    }
  })
}
