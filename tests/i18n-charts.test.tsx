import { readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { cleanup, render, waitFor } from '@testing-library/react'
import { afterEach, describe, expect, it } from 'vitest'
import { CHART_DESCRIPTION_LIMIT, chartDescription, chartFacts } from '../src/charts/describe'
import { documentChartContext } from '../src/charts/context'
import type { ChartModel } from '../src/charts/model'
import { CHART_DESCRIPTIONS_PER_PAGE, prepareChartPaintables } from '../src/charts/paintables'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { SheetChartDescriptions, chartNotices } from '../src/components/xlsx/sheetCharts'
import { chartReason, chartText } from '../src/components/viewerControls'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { cardChart } from '../src/drawing/content'
import { load } from '../src/i18n/load'
import { fmt } from '../src/i18n/fmt'
import { TextContext } from '../src/i18n/react'
import { EN } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { chartReasonId } from '../src/i18n/chartReasons'
import { buildChartDocx, officeChartWorkbook, officeChartXml } from './helpers/chart-fixtures'

afterEach(cleanup)
const LOCALES = ['zh-CN', 'zh-TW', 'zh-HK', 'ja', 'ko', 'de', 'es', 'en-GB'] as const
const source = async (tag: string): Promise<TextSource> => { const s = await load(tag); if (!s) throw new Error(tag); return s }

type Family = ChartModel['groups'][number]['family']
type Grouping = ChartModel['groups'][number]['grouping']
interface Shape { family?: Family; barDir?: 'bar' | 'col'; grouping?: Grouping; derived?: string; title?: string; series?: number; values?: readonly (number | undefined)[]; categories?: number; truncated?: boolean; name?: string }
const pointsFrom = (values: readonly (number | undefined)[]) => ({ length: values.length, states: Uint8Array.from(values, v => v === undefined ? 0 : 1), values: Float64Array.from(values, v => v ?? 0) })
/** A model with only what a description reads. */
function model({ family = 'bar', barDir = 'col', grouping = 'clustered', derived, title = 'Umsatz', series = 2, values = [1, 2.5, 1234.5678], categories = 3, truncated, name = 'Nord' }: Shape = {}): ChartModel {
  return {
    ...(title ? { title } : {}), ...(derived ? { derivedFamily: derived } : {}), ...(truncated ? { truncated } : {}),
    groups: [{ family, barDir, grouping, series: Array.from({ length: series }, (_, i) => ({ name: `${name} ${i + 1}`, values: pointsFrom(values) })) }],
    axes: [], categories: Array.from({ length: categories }, (_, i) => `K${i + 1}`), fontFamily: 'Calibri', fontSizePt: 10,
  } as unknown as ChartModel
}
const FAMILIES = ['line', 'area', 'pie', 'doughnut', 'ofPie', 'scatter', 'bubble', 'radar', 'stock', 'contour', 'waterfall', 'funnel', 'treemap', 'sunburst', 'boxWhisker'] as const
const MODELS: [string, ChartModel][] = [
  ...FAMILIES.map((family): [string, ChartModel] => [family, model({ family: family as Family })]),
  ['bar', model({ barDir: 'bar' })], ['col', model()], ['histogram', model({ derived: 'histogram' })], ['pareto', model({ derived: 'pareto' })],
  ['a type nobody named', model({ family: 'other' as Family })],
  ...(['bar', 'line', 'area'] as const).flatMap((family) => (['stacked', 'percentStacked'] as const).flatMap((grouping): [string, ChartModel][] => [
    [`${family} ${grouping}`, model({ family, grouping })], ...(family === 'bar' ? [[`row ${grouping}`, model({ family, grouping, barDir: 'bar' })] as [string, ChartModel]] : []),
  ])),
  ['no title', model({ title: '' })],
  ['12 values and 12 categories', model({ values: Array.from({ length: 12 }, (_, i) => i / 7), categories: 12 })],
  ['13 values and 13 categories', model({ values: Array.from({ length: 13 }, (_, i) => i * 1000), categories: 13 })],
  ['no values', model({ values: [undefined, undefined] })],
  ['no categories', model({ categories: 0 })],
  ['8 series', model({ series: 8 })], ['9 series', model({ series: 9 })],
  ['cut data', model({ truncated: true })],
  ['very small, very large and negative numbers', model({ values: [1e-9, 1e21, -1234567.891, -0, 0.00012] })],
  ['long names', model({ title: 'T'.repeat(300), name: 'S'.repeat(300), series: 8 })],
  ['a card', cardChart('This chart type is not supported', 'Future')], ['a card without a title', cardChart('invalid binning')],
  ['no groups', { ...model(), groups: [] }],
]
const REASONS = [
  'This chart type is not supported', 'This chart format is not supported', 'ChartEx charts are not supported yet', 'This chart uses XML the viewer does not read',
  '3-D surface charts are shown as a placeholder', 'Region map charts are not supported', 'Combination pie charts are not supported', 'Combination radar charts are not supported',
  'Funnel and waterfall charts with more than one visible series are not supported', 'Automatic histogram overflow and underflow bins are not supported',
  'This chart has no data series', 'This chart has no data to draw', "This chart's data is not available", "This chart's values are out of range",
  'This chart could not be read', 'This chart could not be drawn', 'Chart data could not be read', 'invalid binning', 'Reading the chart data was cancelled',
  'This chart has too many data points to summarize', 'This chart is too large to display', 'This chart contains markup larger than the viewer reads', 'This chart reads more cells than the viewer reads',
  'This chart needs more memory than is available for charts', 'This chart needs more worker memory than the document has free', "This chart's axes cannot be placed (",
]

describe('a chart described in the reader’s language', () => {
  it.each(MODELS)('%s: in English it is the description of today', (_, chart) => {
    expect(chartText(EN, chartFacts(chart))).toBe(chartDescription(chart))
  })
  it('in German it has no English word', async () => {
    const de = await source('de')
    for (const [name, chart] of MODELS) {
      const text = chartText(de, chartFacts(chart))
      expect(text, name).not.toMatch(/\b(chart|series|categor|no data|more|placeholder|stacked|truncated|this|viewer)\b/i)
      expect(text, name).not.toBe('')
    }
    expect(chartText(de, chartFacts(model()))).toContain('1.234,5678')
  })
  it('stays within the limit in every language', async () => {
    for (const tag of LOCALES) {
      const text = await source(tag)
      for (const [name, chart] of MODELS) expect(chartText(text, chartFacts(chart)).length, `${tag} ${name}`).toBeLessThanOrEqual(CHART_DESCRIPTION_LIMIT)
    }
  })
  it('is blank while the language loads', () => { expect(chartText(undefined, chartFacts(model()))).toBe('') })
  it('facts stay small, whatever the chart holds', () => {
    const facts = chartFacts(model({ title: 'T'.repeat(5000), name: 'S'.repeat(5000), series: 40, values: Array.from({ length: 500 }, (_, i) => i), categories: 500 }))
    expect(facts.title).toHaveLength(120)
    expect(facts.series).toHaveLength(8)
    expect(facts.series.every(s => s.name.length === 120 && !s.values)).toBe(true)
    expect(facts.categories).toHaveLength(0)
    expect([facts.seriesCount, facts.categoryCount]).toEqual([40, 500])
  })
})

describe('why a chart is a placeholder', () => {
  const code = (dir: string): string => readdirSync(dir, { withFileTypes: true }).map(e => e.isDirectory() ? code(join(dir, e.name)) : /\.ts$/.test(e.name) ? readFileSync(join(dir, e.name), 'utf8') : '').join('\n')
  const engine = [code('src/charts'), code('src/drawing'), readFileSync('src/xlsx/view/pagedSource.ts', 'utf8')].join('\n')
  it.each(REASONS)('%s: is worded in German, and is what the engine says', async (reason) => {
    expect(engine).toContain(reason)
    expect(chartReasonId(reason)).toBeDefined()
    expect(chartReason(EN, reason)).toBe(reason)
    expect(chartReason(await source('de'), reason)).not.toContain(reason)
  })
  it('any other reason follows a general line', async () => {
    const reason = 'Chart data on sheet “A” could not be read: odd'
    expect(chartReason(EN, reason)).toBe(reason)
    const text = chartReason(await source('de'), reason)
    expect(text).toContain(reason)
    expect(text).not.toBe(reason)
  })
})

describe('charts on a page', () => {
  const page = (count: number) => {
    const charts = Array.from({ length: count }, (_, i) => model({ title: `Chart ${i}` }))
    return { pages: 1, bound: () => count, collect: () => charts.map((chart, i) => ({ chart, x: 0, y: i, width: 10, height: 10 })) }
  }
  /** The lowest budget a page still gets its list with. */
  async function needs(facts: boolean): Promise<number> {
    let low = 0, high = 4 << 20
    while (high - low > 1) {
      const mid = (low + high) >> 1, context = documentChartContext('desktop')
      context.workspace.reserve(context.workspace.limit - context.workspace.used - mid, 'filler')
      const list = (await prepareChartPaintables(context, page(3), facts ? { facts } : {})).page(0).charts
      if (list.some(c => !c.notice)) high = mid; else low = mid
    }
    return high
  }
  it('asks for no more memory than before when no language is set, and holds no facts', async () => {
    expect(await needs(false)).toBe(128 + 128 + 3 * 96 + (8 * 1024 + 4096) + 3 * (64 + 48 + 2048) + (64 + 320) + 64 + 320)
    const context = documentChartContext('desktop')
    const list = (await prepareChartPaintables(context, page(2))).page(0).charts
    expect(list.every(c => !c.facts && c.description)).toBe(true)
  })
  it('charges the facts it keeps, and gives them back', async () => {
    const used = async (facts: boolean) => { const context = documentChartContext('desktop'), before = context.workspace.used; const made = await prepareChartPaintables(context, page(3), { facts }); const held = context.workspace.used - before; made.release(); expect(context.workspace.used).toBe(before); return held }
    expect(await used(true)).toBeGreaterThan(await used(false) + 3 * 200)
    expect(await needs(true)).toBeGreaterThan(await needs(false))
  })
  it('without room for facts, still waits for the pictures drawn on the charts', async () => {
    const context = documentChartContext('desktop'), source = page(3)
    const image = { data: new Uint8Array(8), mime: 'image/png' }
    const collect = () => source.collect().map((placed) => ({ ...placed, chart: { ...placed.chart, userShapes: { images: [image], anchors: [] } as never } }))
    let asked = 0
    const clock = { after: () => { asked++; return { done: Promise.resolve(), cancel: () => {} } } }
    context.workspace.reserve(context.workspace.limit - context.workspace.used - (await needs(true)) + 1, 'filler')
    const made = await prepareChartPaintables(context, { ...source, collect }, { facts: true, clock: clock as never })
    expect(asked).toBe(1)
    expect(made.page(0).charts[0]).toMatchObject({ notice: true })
  })
  it('without room for facts, leaves the facts and the descriptions out together', async () => {
    const context = documentChartContext('desktop')
    context.workspace.reserve(context.workspace.limit - context.workspace.used - (await needs(true)) + 1, 'filler')
    const { charts } = (await prepareChartPaintables(context, page(3), { facts: true })).page(0)
    expect(charts).toHaveLength(1)
    expect(charts[0]).toMatchObject({ notice: true })
    expect(charts[0].facts).toBeUndefined()
  })
  it('says how many charts it leaves out', async () => {
    const { charts } = (await prepareChartPaintables(documentChartContext('desktop'), page(CHART_DESCRIPTIONS_PER_PAGE + 3), { facts: true })).page(0)
    expect(charts.at(-1)).toMatchObject({ notice: true, more: 3 })
  })
  const docx = async () => parseDocx(await OfficePackage.load(buildChartDocx([{ chartXml: officeChartXml(), workbook: officeChartWorkbook([4.3, 2.5]) }]).bytes))
  it('with a language, the list has nothing in English', async () => {
    const view = render(<OfficeDoc document={await docx()} locale="de" />)
    const item = await waitFor(() => { const at = view.container.querySelector('[data-testid="officeview-page-charts"] [role="img"]'); if (!at) throw new Error('no chart yet'); return at })
    expect(item.getAttribute('aria-label')).toMatch(/Säulendiagramm/)
    expect(item.closest('[data-testid="officeview-page-charts"]')!.querySelector('[lang="en"]')).toBeNull()
  })
  it('a page prepared before a language was set keeps its English, and says so', async () => {
    const document = await docx()
    const view = render(<OfficeDoc document={document} />)
    await waitFor(() => expect(view.container.querySelector('[data-testid="officeview-page-charts"] [role="img"]')).not.toBeNull())
    view.rerender(<OfficeDoc document={document} locale="de" />)
    await waitFor(() => expect(view.container.querySelector('[data-testid="officeview-page-charts"] ul')!.getAttribute('lang')).toBe('de'))
    const item = view.container.querySelector('[data-testid="officeview-page-charts"] [role="img"]')!
    expect(item.getAttribute('aria-label')).toMatch(/^Chart/)
    expect(item.getAttribute('lang')).toBe('en')
  })
})

describe('charts on a sheet', () => {
  const charts = [model(), cardChart('This chart type is not supported', 'Sales'), cardChart('invalid binning')]
  it('are named and explained in German', async () => {
    const de = await source('de')
    const view = render(<TextContext value={de}><SheetChartDescriptions charts={charts} /></TextContext>)
    const list = view.getByTestId('officeview-sheet-charts')
    expect(list.getAttribute('lang')).toBe('de')
    expect(list.outerHTML).not.toMatch(/Charts on|placeholder|series/)
    const notices = chartNotices(de, charts)
    expect(notices).toHaveLength(2)
    expect(notices[0]).toContain('Sales')
    expect(notices.join()).not.toMatch(/placeholder|not supported|binning/)
  })
  it('say what they said before in English', () => {
    const view = render(<SheetChartDescriptions charts={charts} />)
    const list = view.getByTestId('officeview-sheet-charts')
    expect(list.getAttribute('aria-label')).toBe('Charts on this sheet (3)')
    expect(list.hasAttribute('lang')).toBe(false)
    expect([...list.children].map(li => li.getAttribute('aria-label'))).toEqual(charts.map(chartDescription))
    expect(chartNotices({ table: {}, f: fmt('en-US') }, charts)).toEqual([
      'Chart “Sales” is shown as a placeholder: This chart type is not supported.', 'A chart is shown as a placeholder: invalid binning.',
    ])
  })
})
