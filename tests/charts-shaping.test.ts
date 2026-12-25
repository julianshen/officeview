// @vitest-environment node
// Stage 5 of text shaping: chart text is measured and drawn by the document's shaper.
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import { loadShaper } from '../src/core/shaping'
import { withAttachedShaper } from '../src/core/shaping/attach'
import { createRecordingContext, type TextSpan } from '../src/core/search'
import { parseXmlOrdered } from '../src/core/xml'
import { parseXlsxChart } from '../src/charts/parse'
import { paintXlsxChart } from '../src/charts/paint'
import { shapedChartContext } from '../src/charts/shapedText'
import { createChartWorkspace } from '../src/charts/workspace'
import { parseXlsx } from '../src/xlsx/parse'
import { getPaintables } from '../src/render/paint'
import { CACHED_COLUMN, chartWorkbook } from './helpers/xlsx-chart-fixture'

const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
// "Wide" exists only in the shaper: every Liberation Mono glyph advances 1229 of 2048 units.
const wide = { fonts: [{ family: 'Wide', data: font('LiberationMono-Regular.ttf') }] }
const carlito = { fonts: [{ family: 'Carlito', data: font('Carlito-Regular.ttf') }, { family: 'Carlito', bold: true, data: font('Carlito-Bold.ttf') }], aliases: { Calibri: 'Carlito' } }
const MONO = 1229 / 2048

function surface(width = 400, height = 260) {
  const canvas = createCanvas(width, height), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
  const texts: string[] = [], fills: Array<{ e: number; f: number; a: number }> = []
  const fillText = ctx.fillText.bind(ctx), fill = ctx.fill.bind(ctx)
  ctx.fillText = (...args: Parameters<typeof fillText>) => { texts.push(args[0]); fillText(...args) }
  ctx.fill = ((...args: []) => { const m = ctx.getTransform(); fills.push({ e: m.e, f: m.f, a: m.a }); fill(...args) }) as typeof ctx.fill
  return { canvas, ctx, texts, fills }
}
/** Columns of the canvas holding ink. */
function inkColumns(s: ReturnType<typeof surface>) {
  const { width, height } = s.canvas, data = s.ctx.getImageData(0, 0, width, height).data
  let min = width, max = -1, top = height, bottom = -1
  for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) if (data[(y * width + x) * 4 + 3] > 40) { min = Math.min(min, x); max = Math.max(max, x); top = Math.min(top, y); bottom = Math.max(bottom, y) }
  return { min, max, top, bottom }
}

describe('shaped chart context', () => {
  it('measures a chart font with the shaper, and anything else with the canvas', async () => {
    const { shaper } = await loadShaper(wide)
    const s = surface(), view = shapedChartContext(s.ctx, shaper!, JSON.stringify)
    view.ctx.font = `20px ${view.familyCss('Wide')}`
    expect(view.ctx.measureText('abcd').width).toBeCloseTo(4 * MONO * 20, 3)
    expect(view.ctx.measureText('').width).toBe(0)
    view.ctx.font = `bold 20px ${view.familyCss('Wide')}`
    expect(view.ctx.measureText('abcd').width).toBeCloseTo(4 * MONO * 20, 3)
    // A family the shaper has no font for, and a character its font lacks.
    view.ctx.font = `20px ${view.familyCss('Other')}`
    expect(view.ctx.measureText('abcd').width).toBe(s.ctx.measureText('abcd').width)
    view.ctx.font = `20px ${view.familyCss('Wide')}`
    expect(view.ctx.measureText('\u4e00\u4e8c').width).toBe(s.ctx.measureText('\u4e00\u4e8c').width)
  })

  it('draws with the shaper at the canvas\'s alignment and baseline', async () => {
    const { shaper } = await loadShaper(wide)
    const width = 4 * MONO * 40
    const drawn = (align: CanvasTextAlign, baseline: CanvasTextBaseline) => {
      const s = surface(), view = shapedChartContext(s.ctx, shaper!, JSON.stringify)
      view.ctx.font = `40px ${view.familyCss('Wide')}`
      view.ctx.textAlign = align; view.ctx.textBaseline = baseline
      view.ctx.fillStyle = '#000'
      view.ctx.fillText('HHHH', 200, 130)
      expect(s.texts).toEqual([])
      return inkColumns(s)
    }
    const left = drawn('left', 'alphabetic'), center = drawn('center', 'alphabetic'), right = drawn('right', 'alphabetic')
    expect(left.min).toBeGreaterThanOrEqual(200)
    expect(left.max).toBeLessThanOrEqual(201 + width)
    expect(right.max).toBeLessThanOrEqual(200)
    expect(right.min).toBeGreaterThanOrEqual(199 - width)
    expect((center.min + center.max) / 2).toBeCloseTo(200, -1)
    // Capital letters stand on the alphabetic baseline, hang below `top` and straddle `middle`.
    expect(left.bottom).toBeLessThanOrEqual(130)
    const top = drawn('left', 'top'), middle = drawn('left', 'middle'), bottom = drawn('left', 'bottom')
    expect(top.top).toBeGreaterThanOrEqual(130)
    expect(bottom.bottom).toBeLessThan(130)
    expect(middle.top).toBeLessThan(130)
    expect(middle.bottom).toBeGreaterThan(130)
  })

  it('squeezes text wider than maxWidth and draws nothing for a width that is not positive', async () => {
    const { shaper } = await loadShaper(wide)
    const s = surface(), view = shapedChartContext(s.ctx, shaper!, JSON.stringify)
    view.ctx.font = `40px ${view.familyCss('Wide')}`
    view.ctx.fillStyle = '#000'
    view.ctx.fillText('HHHHHHHH', 100, 130, 60)
    const ink = inkColumns(s)
    expect(ink.min).toBeGreaterThanOrEqual(100)
    expect(ink.max).toBeLessThanOrEqual(161)
    const empty = surface(), none = shapedChartContext(empty.ctx, shaper!, JSON.stringify)
    none.ctx.font = `40px ${none.familyCss('Wide')}`
    none.ctx.fillText('HHHH', 100, 130, 0)
    expect(inkColumns(empty).max).toBe(-1)
  })

  it('follows the font through save and restore, and leaves other fonts to the canvas', async () => {
    const { shaper } = await loadShaper(wide)
    const s = surface(), view = shapedChartContext(s.ctx, shaper!, JSON.stringify)
    view.ctx.font = `20px ${view.familyCss('Other')}`
    view.ctx.save()
    view.ctx.font = `20px ${view.familyCss('Wide')}`
    expect(view.ctx.font).toBe('20px "Wide"')
    view.ctx.fillText('ab', 10, 40)
    view.ctx.restore()
    expect(view.ctx.font).toBe('20px "Other"')
    view.ctx.fillText('cd', 10, 80)
    expect(s.texts).toEqual(['cd'])
  })

  it('orders mixed-direction text by the context\'s direction, as fillText does', async () => {
    const { shaper } = await loadShaper({ fonts: [{ family: 'Sans', data: font('LiberationSans-Regular.ttf') }] })
    // Latin then Hebrew: a left-to-right paragraph starts with the Latin on the left, a right-to-left one on the right.
    const text = 'WWWWWW \u05d5\u05d5\u05d5'
    const inkOf = (direction: CanvasDirection) => {
      const s = surface(), view = shapedChartContext(s.ctx, shaper!, JSON.stringify)
      view.ctx.direction = direction
      view.ctx.textAlign = 'left'
      view.ctx.font = `40px ${view.familyCss('Sans')}`
      view.ctx.fillStyle = '#000'
      view.ctx.fillText(text, 50, 130)
      expect(s.texts).toEqual([])
      const { width, height } = s.canvas, data = s.ctx.getImageData(0, 0, width, height).data
      // The wide Latin letters hold far more ink than the thin Hebrew ones.
      let left = 0, right = 0
      const middle = 50 + view.ctx.measureText(text).width / 2
      for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) if (data[(y * width + x) * 4 + 3] > 40) { if (x < middle) left++; else right++ }
      return { left, right }
    }
    const ltr = inkOf('ltr'), rtl = inkOf('rtl')
    expect(ltr.left).toBeGreaterThan(ltr.right + 100)
    expect(rtl.right).toBeGreaterThan(rtl.left + 100)
  })

  it('tells a recording context the text it drew, with the shaper\'s width', async () => {
    const { shaper } = await loadShaper(wide)
    const spans: TextSpan[] = []
    const view = shapedChartContext(createRecordingContext(surface().ctx, spans), shaper!, JSON.stringify)
    view.ctx.font = `20px ${view.familyCss('Wide')}`
    view.ctx.textAlign = 'center'
    view.ctx.fillText('abcd', 100, 50)
    expect(spans.map(span => span.text)).toEqual(['abcd'])
    expect(spans[0].width).toBeCloseTo(4 * MONO * 20, 3)
    expect(spans[0].x).toBeCloseTo(100 - 2 * MONO * 20, 3)
  })
})

describe('chart shaping', () => {
  const model = () => parseXlsxChart(parseXmlOrdered(CACHED_COLUMN), undefined)!

  it('paints a chart\'s text with the shaper attached to its font resolver', async () => {
    const { shaper } = await loadShaper(carlito)
    const plain = surface()
    paintXlsxChart(model(), plain.ctx, 400, 260)
    expect(plain.texts).toContain('Sales')
    expect(plain.texts.length).toBeGreaterThan(3)
    const shaped = surface()
    paintXlsxChart(model(), shaped.ctx, 400, 260, withAttachedShaper(JSON.stringify, shaper))
    expect(shaped.texts).toEqual([])
    expect(shaped.fills.length).toBeGreaterThan(plain.fills.length)
  })

  it('keeps layouts measured by the shaper apart from those measured by the canvas', async () => {
    // Calibri set in a monospaced face: its labels are far wider than the canvas's, so the plot is laid out narrower.
    const { shaper } = await loadShaper({ ...wide, aliases: { Calibri: 'Wide' } })
    const model20 = () => Object.assign(model(), { fontSizePt: 20 })
    const chart = model20()
    const pixels = (s: ReturnType<typeof surface>) => Buffer.from(s.ctx.getImageData(0, 0, 400, 260).data)
    // The same model, size and document context (which keeps layouts between paints): a shared layout would give
    // one the other's widths.
    const context = { profile: 'desktop' as const, workspace: createChartWorkspace('desktop') }
    const fresh = surface()
    paintXlsxChart(model20(), fresh.ctx, 400, 260)
    const a = surface(), b = surface(), c = surface(), d = surface()
    paintXlsxChart(chart, a.ctx, 400, 260, JSON.stringify, context)
    paintXlsxChart(chart, b.ctx, 400, 260, withAttachedShaper(JSON.stringify, shaper), context)
    paintXlsxChart(chart, c.ctx, 400, 260, JSON.stringify, context)
    expect(pixels(a).equals(pixels(fresh))).toBe(true)
    expect(b.texts).toEqual([])
    expect(c.texts).toEqual(a.texts)
    expect(pixels(c).equals(pixels(a))).toBe(true)
    // And the other way round, on a chart the canvas has not laid out: shaped first, then the canvas.
    const other = model20()
    paintXlsxChart(other, surface().ctx, 400, 260, withAttachedShaper(JSON.stringify, shaper), context)
    paintXlsxChart(other, d.ctx, 400, 260, JSON.stringify, context)
    expect(pixels(d).equals(pixels(a))).toBe(true)
  })

  it('shapes the charts of a sheet page from getPaintables, and still records their text', async () => {
    const doc = await parseXlsx(await chartWorkbook(CACHED_COLUMN))
    const registerFont = (() => undefined) as never
    const pages = await getPaintables(doc, { registerFont, shaping: carlito })
    const s = surface(pages[0].spec.widthPx, pages[0].spec.heightPx)
    pages[0].paint(s.ctx)
    expect(s.texts).not.toContain('Sales')
    const spans: TextSpan[] = []
    pages[0].paint(createRecordingContext(surface(pages[0].spec.widthPx, pages[0].spec.heightPx).ctx, spans))
    expect(spans.map(span => span.text)).toContain('Sales')
    pages.dispose?.()
    const unshaped = await getPaintables(doc, { registerFont })
    const t = surface(unshaped[0].spec.widthPx, unshaped[0].spec.heightPx)
    unshaped[0].paint(t.ctx)
    expect(t.texts).toContain('Sales')
    unshaped.dispose?.()
  })
})
