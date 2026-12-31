// @vitest-environment node
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { sheetPaintable } from '../src/render/paint'
import { computeMetrics } from '../src/xlsx/render'
import { planSheetPrint, printBands, renderSheetPrintPage } from '../src/xlsx/printPages'
import type { XlsxSheet } from '../src/xlsx/types'

/** A sheet of `rows × cols` text cells, every one naming itself. */
function grid(rows: number, cols: number, extra: Partial<XlsxSheet> = {}): XlsxSheet {
  return {
    name: 'Grid', cols: [], merges: [], mergeRanges: [],
    rows: Array.from({ length: rows }, (_, r) => ({ index: r, cells: Array.from({ length: cols }, (_, c) => ({ col: c, row: r, value: `r${r}c${c}` })) })),
    ...extra,
  } as unknown as XlsxSheet
}

describe('printBands', () => {
  it('cuts between rows, never through one that fits a page', () => {
    expect(printBands([40, 40, 40, 40, 40], 200, 100)).toEqual([[0, 80], [80, 160], [160, 200]])
    expect(printBands([30, 30, 30], 90, 90)).toEqual([[0, 90]])
    expect(printBands([50, 50], 100, 50)).toEqual([[0, 50], [50, 100]])
  })
  it('cuts a row larger than the page at the page edge, then goes back to row edges', () => {
    expect(printBands([20, 250, 20], 290, 100)).toEqual([[0, 20], [20, 120], [120, 220], [220, 290]])
  })
  it('covers what overhangs the last row (a drawing below the cells)', () => {
    expect(printBands([40, 40], 250, 100)).toEqual([[0, 80], [80, 180], [180, 250]])
  })
  it('leaves no gap and no overlap, whatever the sizes', () => {
    const sizes = Array.from({ length: 400 }, (_, i) => 7 + ((i * 37) % 61))
    const total = sizes.reduce((a, b) => a + b, 0) + 13
    const bands = printBands(sizes, total, 233)
    expect(bands[0]![0]).toBe(0); expect(bands.at(-1)![1]).toBe(total)
    bands.forEach(([a, b], i) => { expect(b).toBeGreaterThan(a); expect(b - a).toBeLessThanOrEqual(233 + 1e-6); if (i) expect(a).toBe(bands[i - 1]![1]) })
  })
  it('gives one band for an empty axis or no room', () => {
    expect(printBands([], 0, 100)).toEqual([[0, 0]])
    expect(printBands([10], 10, 0)).toEqual([[0, 10]])
  })
})

describe('a sheet as paper pages', () => {
  it('uses Letter portrait and Excel margins by default, and counts pages down then across', () => {
    const sheet = grid(120, 20), m = computeMetrics(sheet), plan = planSheetPrint(sheet, m)!
    expect(plan.print.paperPx).toEqual({ width: 816, height: 1056 })
    expect(plan.down.length).toBeGreaterThan(1); expect(plan.across.length).toBeGreaterThan(1)
    expect(plan.pages).toBe(plan.down.length * plan.across.length)
    // Every band ends on a row or column edge.
    const edges = (sizes: number[]) => new Set(sizes.reduce<number[]>((all, size) => [...all, all.at(-1)! + size], [0]))
    const rowEdges = edges(m.rowHeightsPx), colEdges = edges(m.colWidthsPx)
    for (const [, end] of plan.down) expect(rowEdges.has(end) || end === m.heightPx).toBe(true)
    for (const [, end] of plan.across) expect(colEdges.has(end) || end === m.widthPx).toBe(true)
  })
  it('follows the sheet: A4 landscape, and fit to one page wide', () => {
    const sheet = grid(120, 20, { pageSetup: { paperSizeId: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } })
    const plan = planSheetPrint(sheet, computeMetrics(sheet))!
    expect(plan.print.paperPx.width).toBeCloseTo(11.69 * 96); expect(plan.print.paperPx.height).toBeCloseTo(8.27 * 96)
    expect(plan.across).toHaveLength(1)
    expect(plan.print.scale).toBeLessThan(1)
  })
  it('paints each page inside the margins, with different cells on each', () => {
    const sheet = grid(120, 4), m = computeMetrics(sheet), plan = planSheetPrint(sheet, m)!
    const ink = (index: number) => {
      const canvas = createCanvas(816, 1056), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
      renderSheetPrintPage(sheet, ctx, m, plan, index)
      const { data } = ctx.getImageData(0, 0, 816, 1056)
      let inside = 0, outside = 0
      const { x, y, width, height } = plan.print.printable
      for (let py = 0; py < 1056; py += 2) for (let px = 0; px < 816; px += 2) {
        if (data[(py * 816 + px) * 4] === 255 && data[(py * 816 + px) * 4 + 1] === 255) continue
        if (px >= x - 1 && px <= x + width + 1 && py >= y - 1 && py <= y + height + 1) inside++; else outside++
      }
      return { inside, outside, hash: Buffer.from(data.buffer).toString('base64').length && data.reduce((a, v, i) => (a + v * (i % 251)) >>> 0, 0) }
    }
    const first = ink(0), second = ink(1)
    expect(first.inside).toBeGreaterThan(0); expect(first.outside).toBe(0)
    expect(second.inside).toBeGreaterThan(0); expect(second.outside).toBe(0)
    expect(second.hash).not.toBe(first.hash)
    expect(() => renderSheetPrintPage(sheet, createCanvas(8, 8).getContext('2d') as unknown as CanvasRenderingContext2D, m, plan, plan.pages)).toThrow(RangeError)
  })
  it('a sheet unit offers its paper pages, all of the paper size', () => {
    const sheet = grid(120, 4), unit = sheetPaintable(sheet, {})
    const pages = unit.printPages!()
    expect(pages.length).toBe(planSheetPrint(sheet, computeMetrics(sheet))!.pages)
    for (const page of pages) expect(page.spec).toEqual({ widthPx: 816, heightPx: 1056 })
    // On screen it is still one unit of the sheet's own size.
    expect(unit.spec.heightPx).toBeGreaterThan(1056)
  })
})
