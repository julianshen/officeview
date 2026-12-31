import { readFileSync } from 'node:fs'
import { act, cleanup, render, waitFor } from '@testing-library/react'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeDoc } from '../src/components/OfficeDoc'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { preparePrintUnits } from '../src/components/xlsx/sheetAssets'
import { SheetTileRenderer, type SheetFrame } from '../src/components/xlsx/sheetTiles'
import { paintWords } from '../src/components/xlsx/sheetWords'
import { OfficePackage } from '../src/core/zip'
import { cardChart } from '../src/drawing/content'
import { paintChartPlaceholder } from '../src/drawing/content-paint'
import { drawn, drawnIn, drawnKey, type DrawnWords } from '../src/drawing/drawnText'
import { pivot } from '../src/i18n/en/pivot'
import { sheet as sheetText } from '../src/i18n/en/sheet'
import { load } from '../src/i18n/load'
import zhTW from '../src/i18n/locales/zh-TW'
import { TextContext, textLoader } from '../src/i18n/react'
import { EN, say } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import type { PptxSlide } from '../src/pptx/types'
import { paintDirect } from '../src/slideshow/render/direct'
import type { XlsxDrawing } from '../src/xlsx/types'
import type { TimelineLevel, TimelineModel } from '../src/xlsx/pivots/slicers/model'
import { timelineLayout } from '../src/xlsx/pivots/slicers/paint'
import { LayoutCache } from '../src/xlsx/view/textLayout'
import { buildSheetGeometry, MergeQueryCache } from '../src/xlsx/view/viewport'
import { buildChartDocx, buildChartPptx } from './helpers/chart-fixtures'
import { workbookOf } from './helpers/xlsx-find'

const LOCALES = ['zh-CN', 'zh-TW', 'zh-HK', 'ja', 'ko', 'de', 'es'] as const
const source = async (tag: string, over?: TextSource['over']): Promise<TextSource> => { const s = await load(tag); if (!s) throw new Error(tag); return over ? { ...s, over } : s }
const words = async (tag: string, over?: TextSource['over']): Promise<DrawnWords> => { const s = await source(tag, over); return s.drawn!(s.over)! }

/** Everything written on any canvas, with its place and its font. */
const written: { text: string; at: unknown[] }[] = []
const texts = () => written.map(({ text }) => text)
beforeEach(() => {
  written.length = 0
  const proto = Object.getPrototypeOf(document.createElement('canvas').getContext('2d')) as CanvasRenderingContext2D, fillText = proto.fillText
  vi.spyOn(proto, 'fillText').mockImplementation(function (this: CanvasRenderingContext2D, ...args) { written.push({ text: args[0], at: [this.font, ...args.slice(1)] }); fillText.apply(this, args) })
})
afterEach(() => { cleanup(); vi.restoreAllMocks() })
const context = () => document.createElement('canvas').getContext('2d')!

const UNSUPPORTED = 'This chart type is not supported'
const card = (w?: DrawnWords, chart = cardChart(UNSUPPORTED)) => { written.length = 0; drawnIn(w, () => paintChartPlaceholder(chart, context(), 300, 150)); return written.map((x) => ({ ...x })) }

describe('the card of a chart that cannot be drawn', () => {
  it('is in English without a language, inside a paint or outside one', () => {
    expect(card().map(({ text }) => text)).toEqual(['Chart', UNSUPPORTED])
    written.length = 0
    paintChartPlaceholder({ ...cardChart(''), unsupported: undefined }, context(), 300, 150)
    expect(texts()).toEqual(['Chart', 'Chart not loaded'])
  })
  it.each(['en-US', 'en-GB'])('says in %s what it says without a language', async (tag) => { expect(card(await words(tag))).toEqual(card()) })
  it.each(LOCALES)('is all in %s, in the same place', async (tag) => {
    const w = await words(tag), plain = card(), own = card(w)
    expect(own.map(({ at }) => at)).toEqual(plain.map(({ at }) => at))
    own.forEach(({ text }, i) => { expect(text).toMatch(/\S/); expect(text).not.toContain(plain[i]!.text) })
    expect(card(w, { ...cardChart(''), unsupported: undefined })[1]!.text).not.toBe('Chart not loaded')
  })
  it('keeps the title of the document, and shows a reason nobody named inside a sentence', async () => {
    expect(card(await words('de'), cardChart('Something odd', 'Sales')).map(({ text }) => text)).toEqual(['Sales', 'Dieses Diagramm kann nicht gezeichnet werden (Something odd)'])
  })
  it('takes the host\'s own text, and survives one that throws', async () => {
    expect(card(await words('de', { 'controls.chartWhyType': () => 'Geht nicht' })).at(-1)!.text).toBe('Geht nicht')
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    expect(card(await words('de', { 'controls.chartWhyType': () => { throw new Error('x') } })).at(-1)!.text).toBe(UNSUPPORTED)
  })
})

describe('the language of a paint', () => {
  it('ends with it, also when it throws, and a paint inside another has its own', async () => {
    const de = await words('de'), ja = await words('ja'), seen: (string | undefined)[] = [], look = () => { drawn((w) => seen.push(w?.tag)) }
    expect(() => drawnIn(de, () => { look(); drawnIn(ja, look); look(); throw new Error('x') })).toThrow('x')
    look()
    expect(seen).toEqual(['de', 'ja', 'de', undefined])
  })
  it('tells whether another one would read differently', async () => {
    const said = drawnIn(undefined, () => paintChartPlaceholder(cardChart(UNSUPPORTED), context(), 100, 100))
    expect(drawnKey(said)).toBe(drawnKey(said, await words('en-US')))
    expect(drawnKey(said)).not.toBe(drawnKey(said, await words('de')))
    expect(drawnKey(drawnIn(undefined, () => {}))).toBe('')
  })
})

const SURFACE = '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:futureChart/></c:plotArea></c:chart></c:chartSpace>'
describe('a page with such a card', () => {
  it.each([['Word', () => buildChartDocx([{ chartXml: SURFACE }]).bytes], ['PowerPoint', () => buildChartPptx([{ chartXml: SURFACE }]).bytes]] as const)('of %s follows the language', async (_, build) => {
    const document = await detectAndParse(await OfficePackage.load(build()))
    const ui = render(<OfficeDoc document={document} locale="de" />)
    await waitFor(() => expect(texts()).toContain('Diagramm'))
    written.length = 0
    ui.rerender(<OfficeDoc document={document} locale="ja" />)
    await waitFor(() => expect(texts()).toContain('グラフ'))
    written.length = 0
    ui.rerender(<OfficeDoc document={document} />)
    await waitFor(() => expect(ui.container.querySelector('[lang]')).toBeNull())
    await act(async () => {})
    expect(texts()).not.toContain('グラフ')
  })
})

describe('texts of a host that sets no language', () => {
  const doc = async () => detectAndParse(await OfficePackage.load(buildChartDocx([{ chartXml: SURFACE }]).bytes))
  it('are painted, and leave the rest in English', async () => {
    const over = { 'controls.chartWhyType': () => 'Not this one', 'pivot.allPeriods': 'Always' }, w = EN.drawn!(over)!
    expect(card(w).map(({ text }) => text)).toEqual(['Chart', 'Not this one'])
    expect(card(w, cardChart('invalid binning')).at(-1)!.text).toBe('invalid binning')
    expect(EN.drawn!()).toBeUndefined()
  })
  it('are painted on a page, which follows them without loading a language', async () => {
    const load = vi.spyOn(textLoader, 'load'), document = await doc()
    const ui = render(<OfficeDoc document={document} messages={{ 'controls.chartOther': 'Mine' }} />)
    await waitFor(() => expect(texts()).toContain('Mine'))
    ui.rerender(<OfficeDoc document={document} messages={{ 'controls.chartOther': 'Another' }} />)
    await waitFor(() => expect(texts()).toContain('Another'))
    expect(load).not.toHaveBeenCalled()
  })
  it('explain the card also when it was painted before the rules arrived', async () => {
    const document = await doc()
    render(<OfficeDoc document={document} messages={{ 'controls.chartWhyType': () => 'Not this', 'controls.chartWhyEmpty': () => 'Nothing in it' }} />)
    await waitFor(() => expect(texts().some((text) => text === 'Not this' || text === 'Nothing in it')).toBe(true))
  })
})

const drawing = { xEmu: 0, yEmu: 0, widthEmu: 1_905_000, heightEmu: 952_500, content: { kind: 'xlsxChart', chart: cardChart(UNSUPPORTED) } } as unknown as XlsxDrawing
describe('a sheet with such a card', () => {
  const book = () => { const doc = workbookOf([{ sheetId: 's', cells: [{ row: 0, col: 0, value: 'Cell' }] }]); doc.sheets[0]!.drawings = [drawing]; return doc }
  it('is painted again when the language changes, and only then', async () => {
    const sheet = book().sheets[0]!, geometry = buildSheetGeometry(sheet)
    if (geometry.kind !== 'ready') throw new Error('no geometry')
    const renderer = new SheetTileRenderer('D', 0, () => { const canvas = document.createElement('canvas'); canvas.width = 512; canvas.height = 512; return { canvas, width: 512, height: 512, close() {} } })
    const layoutCache = new LayoutCache(), merges = new MergeQueryCache(), pane = context()
    const show = async (tag?: string) => {
      const s = tag ? await source(tag) : undefined
      const frame: SheetFrame = {
        sheet, geometry, identity: { docId: 'd', sheetId: 's', valueGen: 0, fontGen: 0, viewGen: 0 }, origin: { x: 0, y: 0 }, viewport: { width: 200, height: 80 }, zoom: 1, dpr: 1,
        extent: { width: geometry.metrics.cols.totalCss(), height: geometry.metrics.rows.totalCss() }, paletteKey: '', layoutCache, merges, ...(s ? { words: paintWords(say(s, sheetText), s) } : {}),
      }
      written.length = 0
      renderer.present(pane, frame)
      return texts().filter((text) => text !== 'Cell')
    }
    expect(await show()).toEqual(['Chart', UNSUPPORTED])
    expect(await show()).toEqual([])
    expect((await show('de'))[0]).toBe('Diagramm')
    expect(await show('de')).toEqual([])
    expect((await show('ja'))[0]).toBe('グラフ')
    expect(await show()).toEqual(['Chart', UNSUPPORTED])
    renderer.dispose()
  })
  it.each([undefined, 'de'])('is painted again when only the host\'s texts change (%s)', async (tag) => {
    const doc = book(), base = tag ? await source(tag) : EN
    const view = (title: string) => <TextContext.Provider value={{ ...base, over: { 'controls.chartOther': title } }}><InteractiveSheetDoc doc={doc} /></TextContext.Provider>
    const ui = render(view('One'))
    await waitFor(() => expect(texts()).toContain('One'), { timeout: 15_000 })
    ui.rerender(view('Two'))
    await waitFor(() => expect(texts()).toContain('Two'), { timeout: 5_000 })
  }, 30_000)
  it('prints it in the language', async () => {
    const doc = book(), de = await source('de')
    const print = async (text?: () => TextSource) => { const units = await preparePrintUnits(doc, text ? { text } : {}); written.length = 0; units[0]!.paint(context()); units.dispose(); return texts() }
    expect(await print(() => de)).toContain('Diagramm')
    expect(await print(() => EN)).toContain(UNSUPPORTED)
    expect(await print()).toContain(UNSUPPORTED)
  })
})

it('a slide in a show has the card in the language of the show', async () => {
  const slide = { index: 0, widthEmu: 1_905_000, heightEmu: 952_500, shapes: [{ ...drawing, spid: '1' }] } as unknown as PptxSlide
  const paint = (w?: DrawnWords) => { written.length = 0; paintDirect(context(), slide, new Map(), { images: [], resolveFont: (f) => f, scale: 1, scratch: { lease: () => ({ release() {} }) } as never, ...(w ? { words: w } : {}) }); return texts() }
  expect(paint()).toEqual(['Chart', UNSUPPORTED])
  expect(paint(await words('de'))[0]).toBe('Diagramm')
})

describe('the labels of a timeline', () => {
  const box = { x: 0, y: 0, width: 900, height: 160 }
  const model = (level: TimelineLevel, labelLocale?: 'zh-TW', all?: true): TimelineModel => ({
    name: 'T', drives: [], caption: 'Date', style: 'TimeSlicerStyleLight1', level, ...(labelLocale ? { labelLocale } : {}),
    range: { start: Date.UTC(2023, 0, 1), end: Date.UTC(2025, 0, 1) }, ...(all ? {} : { selection: { start: Date.UTC(2024, 2, 5), end: Date.UTC(2024, 4, 7) } }),
  })
  const LEVELS = ['years', 'quarters', 'months', 'days'] as const
  const labels = (m: TimelineModel, w?: DrawnWords) => { const l = timelineLayout(m, box, 1, w); return { selection: l.selectionLabel!.text, level: l.level!.text, periods: [...new Set(l.periods.map((p) => p.label))].slice(0, 12), groups: l.periods.flatMap((p) => p.group ?? []) } }

  it('are without a language as Excel writes them in the language of the workbook', () => {
    expect(LEVELS.map((level) => labels(model(level)).selection)).toEqual(['2024', '2024 Q1 - Q2', '2024 MAR - MAY', '2024 MAR 5 - MAY 7'])
    expect(LEVELS.map((level) => labels(model(level, 'zh-TW')).selection)).toEqual(['2024', '2024 Q1 - Q2', '2024 3月 - 5月', '2024 3月5日 - 5月7日'])
    expect(labels(model('months', undefined, true)).selection).toBe('All Periods')
  })
  it('are the same with the matching language', async () => {
    for (const level of LEVELS) for (const all of [undefined, true] as const) {
      const english = timelineLayout(model(level, undefined, all), box, 1)
      for (const tag of ['en-US', 'en-GB']) expect(timelineLayout(model(level, undefined, all), box, 1, await words(tag))).toEqual(english)
      // The viewer's language wins over the workbook's, as Excel's does.
      expect(timelineLayout(model(level, 'zh-TW', all), box, 1, await words('en-US'))).toEqual(english)
      expect(timelineLayout(model(level, undefined, all), box, 1, await words('zh-TW'))).toEqual(timelineLayout(model(level, 'zh-TW', all), box, 1))
    }
    // The English messages are the painter's own English.
    expect(timelineLayout(model('days'), box, 1, { text: (id, args) => { const m = pivot[id as 'pivot.monthInYear']; return typeof m === 'function' ? m(args as never) : m }, reason: (raw) => raw })).toEqual(timelineLayout(model('days'), box, 1))
    expect(zhTW['pivot.allPeriods']).toBe('所有週期')
  })
  it('are whole phrases in the other languages', async () => {
    const at = async (tag: string) => Promise.all((['quarters', 'months', 'days'] as const).map(async (level) => labels(model(level), await words(tag)).selection))
    expect(await at('de')).toEqual(['Q1 – Q2 2024', 'MRZ – MAI 2024', '5. MRZ – 7. MAI 2024'])
    expect(await at('es')).toEqual(['T1 – T2 2024', 'MAR – MAY 2024', '5 MAR – 7 MAY 2024'])
    expect(await at('ja')).toEqual(['2024年Q1 ～ Q2', '2024年3月 ～ 5月', '2024年3月5日 ～ 5月7日'])
    expect(await at('ko')).toEqual(['2024년 1분기 ~ 2분기', '2024년 3월 ~ 5월', '2024년 3월 5일 ~ 5월 7일'])
    expect(await at('zh-CN')).toEqual(['2024年Q1 至 Q2', '2024年3月 至 5月', '2024年3月5日 至 5月7日'])
  })
  it.each(LOCALES)('have twelve months in %s, and move nothing', async (tag) => {
    const w = await words(tag)
    expect(w.text('pivot.monthLabels')!.split(' ')).toHaveLength(12)
    const bare = (x?: DrawnWords) => { const { periods, selectionLabel, level, ...rest } = timelineLayout(model('days'), box, 1, x); return { ...rest, periods: periods.map(({ label: _, group, ...p }) => ({ ...p, grouped: group !== undefined })), at: [selectionLabel!.x, level!.right] } }
    expect(bare(w)).toEqual(bare())
  })
  it('fall back to English for a list of months that is too short', async () => {
    expect(labels(model('months'), await words('de', { 'pivot.monthLabels': 'JAN' })).periods.slice(0, 2)).toEqual(['JAN', '2'])
  })
  it('are painted in the language of the paint', async () => {
    const bytes = new Uint8Array(readFileSync(`${__dirname}/fixtures/xlsx-pivots/controls/controls-seed.xlsx`))
    const doc = await detectAndParse(await OfficePackage.load(bytes))
    if (!('sheets' in doc)) throw new Error('no workbook')
    const de = await source('de'), units = await preparePrintUnits(doc, { text: () => de })
    written.length = 0
    for (const unit of units) unit.paint(context())
    units.dispose()
    expect(texts().some((text) => /^(MONATE|QUARTALE|JAHRE|TAGE)$/.test(text)), texts().join('|')).toBe(true)
    expect(texts().some((text) => /^(MONTHS|QUARTERS|YEARS|DAYS|月)$/.test(text))).toBe(false)
  })
})
