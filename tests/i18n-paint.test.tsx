import { act, cleanup, render, waitFor, type RenderResult } from '@testing-library/react'
import { createRef } from 'react'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { showLoader, SlideShowError, type OfficeViewerHandle, type PresentPlatform } from '../src/components/present'
import { OfficePackage } from '../src/core/zip'
import de from '../src/i18n/locales/de'
import ja from '../src/i18n/locales/ja'
import { buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { SheetTileRenderer, type SheetFrame } from '../src/components/xlsx/sheetTiles'
import { paintWords } from '../src/components/xlsx/sheetWords'
import { sheet as sheetText } from '../src/i18n/en/sheet'
import { fmt } from '../src/i18n/fmt'
import { TextContext, textLoader } from '../src/i18n/react'
import { say } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { renderSheetViewport } from '../src/xlsx/view/renderViewport'
import type { ViewportWords } from '../src/xlsx/view/viewportWords'
import { LayoutCache } from '../src/xlsx/view/textLayout'
import { buildSheetGeometry, emptyWork, MergeQueryCache, planViewport, type ViewportPlan } from '../src/xlsx/view/viewport'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import { workbookOf } from './helpers/xlsx-find'

// The real pages, with each page's paints counted and its last drawn text kept.
const h = vi.hoisted(() => ({ laidOut: 0, paints: 0, drawn: [] as string[] }))
vi.mock('../src/render/paint', async (importOriginal) => {
  const m = await importOriginal<typeof import('../src/render/paint')>()
  const getPaintables: typeof m.getPaintables = async (...args) => {
    h.laidOut++
    const pages = await m.getPaintables(...args)
    for (const page of pages) {
      const paint = page.paint
      page.paint = (ctx) => {
        const drawn: string[] = [], fillText = ctx.fillText
        ctx.fillText = function (this: CanvasRenderingContext2D, s: string, ...at: [number, number]) { drawn.push(s); fillText.call(ctx, s, ...at) }
        paint(ctx)
        ctx.fillText = fillText
        h.paints++
        h.drawn = drawn
      }
    }
    return pages
  }
  return { ...m, getPaintables }
})

const realLoad = textLoader.load
beforeEach(() => { h.laidOut = 0; h.paints = 0; h.drawn = [] })
afterEach(() => { cleanup(); vi.restoreAllMocks(); textLoader.load = realLoad })
const open = async (bytes: Uint8Array) => detectAndParse(await OfficePackage.load(bytes))

describe('text painted on a page', () => {
  const tooLarge = async () => open(await buildXlsx([{ name: 'Data', rows: [{ r: 16_386, cells: [{ ref: 'A16386', v: 1 }] }] }]))
  const refusal = (table: typeof de) => [table['core.tooLarge']({ name: 'Data' }, undefined as never), table['core.tooLargeWhy'], table['core.tooLargeFix']]

  it('repaints the refusal when the language arrives, and when it changes, without a new layout', async () => {
    let arrive!: () => void
    const gate = new Promise<void>((ok) => { arrive = ok })
    textLoader.load = async () => { await gate; return realLoad() }
    const document = await tooLarge()
    const ui = render(<OfficeDoc document={document} locale="de" />)
    await waitFor(() => expect(h.paints).toBeGreaterThan(0))
    expect(h.drawn.join('')).toBe('')
    await act(async () => { arrive() })
    await waitFor(() => expect(h.drawn).toEqual(refusal(de)))
    ui.rerender(<OfficeDoc document={document} locale="ja" />)
    await waitFor(() => expect(h.drawn).toEqual(refusal(ja)))
    expect(h.laidOut).toBe(1)
  })

  it('is painted again when the host changes its own text', async () => {
    const document = await tooLarge()
    const view = (fix: string) => <OfficeDoc document={document} locale="de" messages={{ 'core.tooLargeFix': fix }} />
    const ui = render(view('Eins.'))
    await waitFor(() => expect(h.drawn[2]).toBe('Eins.'))
    ui.rerender(view('Zwei.'))
    await waitFor(() => expect(h.drawn[2]).toBe('Zwei.'))
    expect(h.laidOut).toBe(1)
  })

  it('leaves the pages of a document as they are when the language changes', async () => {
    const document = await open(await buildPptx([{ paragraphs: [] }]))
    const ui = render(<OfficeDoc document={document} locale="de" />)
    await ui.findByRole('region', { name: de['core.viewer'] })
    await waitFor(() => expect(h.paints).toBeGreaterThan(0))
    const paints = h.paints
    ui.rerender(<OfficeDoc document={document} locale="ja" />)
    await ui.findByRole('region', { name: ja['core.viewer'] })
    await act(async () => {})
    expect(h.paints).toBe(paints)
  })

  it('is not painted again for messages written inline', async () => {
    const document = await tooLarge()
    const view = () => <OfficeDoc document={document} locale="de" messages={{ 'core.tooLargeFix': 'Drucken Sie Teile.' }} />
    const ui = render(view())
    await waitFor(() => expect(h.drawn[2]).toBe('Drucken Sie Teile.'))
    const paints = h.paints
    for (let i = 0; i < 5; i++) ui.rerender(view())
    await act(async () => {})
    expect(h.paints).toBe(paints)
  })
})

describe('starting a slideshow', () => {
  const platform: PresentPlatform = {
    hasActivation: () => true, requestFullscreen: () => Promise.resolve(), exitFullscreen: () => Promise.resolve(), fullscreenElement: () => null, open: () => null,
  }
  async function deck(): Promise<RenderResult & { start: () => Promise<unknown>; show: (locale: string) => void }> {
    const document = await open(await buildPptx([{ paragraphs: [] }]))
    const ref = createRef<OfficeViewerHandle>()
    const view = (locale: string) => <OfficeDoc ref={ref} document={document} locale={locale} __presentPlatform={platform} />
    const ui = render(view('de'))
    await ui.findByRole('region', { name: de['core.viewer'] })
    return { ...ui, start: () => ref.current!.present(), show: (locale) => ui.rerender(view(locale)) }
  }

  it('that cannot load says so in the language, and rejects in English', async () => {
    vi.spyOn(showLoader, 'load').mockRejectedValue(new Error('gone'))
    const ui = await deck()
    let failure: unknown
    await act(async () => { failure = await ui.start().catch((e: unknown) => e) })
    expect((failure as SlideShowError).message).toBe('Slideshow could not load. Reload to retry.')
    const alert = ui.getByRole('alert')
    expect(alert.textContent).toBe(de['core.showFailed'])
    expect(alert.getAttribute('lang')).toBe('de')
    ui.show('ja')
    await waitFor(() => expect(alert.textContent).toBe(ja['core.showFailed']))
  })

  it('that fails for another reason shows that reason', async () => {
    vi.spyOn(showLoader, 'load').mockRejectedValue(new SlideShowError('load-failed', 'No room for the show'))
    const ui = await deck()
    await act(async () => { await ui.start().catch(() => {}) })
    expect(ui.getByRole('alert').textContent).toBe('No room for the show')
    expect(ui.getByRole('alert').hasAttribute('lang')).toBe(false)
  })

  it('hands the show the text it started with', async () => {
    const runShow = vi.fn((_: { text?: { tag?: string } }) => new Promise(() => {}))
    vi.spyOn(showLoader, 'load').mockResolvedValue({ runShow, viewerCallbacks: () => ({}) } as never)
    const ui = await deck()
    await act(async () => { void ui.start().catch(() => {}) })
    await waitFor(() => expect(runShow).toHaveBeenCalled())
    expect(runShow.mock.calls[0]![0].text?.tag).toBe('de')
  })
})

describe('notices painted on a sheet', () => {
  const DE: TextSource = { tag: 'de', table: de, f: fmt('de') }, JA: TextSource = { tag: 'ja', table: ja, f: fmt('ja') }
  const words = (source: TextSource): ViewportWords => paintWords(say(source, sheetText))
  const box = { x: 0, y: 0, width: 200, height: 80 }, viewport = { box, zoom: 1, deviceScale: 1 }
  const bookOf = (value: string) => {
    const sheet = workbookOf([{ sheetId: 's', cells: [{ row: 0, col: 0, value }] }]).sheets[0]!, geometry = buildSheetGeometry(sheet)
    if (geometry.kind !== 'ready') throw new Error('no geometry')
    return { sheet, geometry }
  }
  type Call = [text: string, font: string, ...at: (number | undefined)[]]
  const recorder = () => {
    const canvas = document.createElement('canvas'), calls: Call[] = []
    canvas.width = 512; canvas.height = 512
    const ctx = canvas.getContext('2d')!, draw = ctx.fillText.bind(ctx)
    ctx.fillText = (text, x, y, max) => { calls.push([text, ctx.font, x, y, max]); if (max === undefined) draw(text, x, y); else draw(text, x, y, max) }
    return { canvas, ctx, calls }
  }
  const { sheet, geometry } = bookOf('東京の売上')
  const extent = { width: geometry.metrics.cols.totalCss(), height: geometry.metrics.rows.totalCss() }
  const coarse: ViewportPlan = { kind: 'coarse', diagnostics: [], groups: [{ groupId: 'g', bounds: box, slots: { start: 0, end: 3 }, cols: { c0: 0, c1: 2 } }], extent, work: emptyWork() }
  const detail = planViewport(geometry, viewport, 'D')
  const plans: [string, ViewportPlan, string, string][] = [
    ['cells on their way', { kind: 'pending', diagnostics: [] } as unknown as ViewportPlan, 'Loading…', de['sheet.loadingCells']],
    ['a view too wide for cells', coarse, 'Zoom in or inspect a cell for detail', de['sheet.paintZoomIn']],
    ['a sheet without a layout', { kind: 'diagnostic', diagnostics: [] } as unknown as ViewportPlan, 'This sheet cannot be laid out', de['sheet.paintNoLayout']],
    ['a part that is loading', { ...detail, pending: [{ bounds: box, error: false }] } as ViewportPlan, 'Loading…', de['sheet.loadingCells']],
    ['a part that failed', { ...detail, pending: [{ bounds: box, error: true }] } as ViewportPlan, 'Cells could not be loaded', de['sheet.paintFailed']],
  ]
  it.each(plans)('%s: in the language, and as before without one', (_, preparedPlan, english, german) => {
    const paint = (w?: ViewportWords) => {
      const to = recorder()
      renderSheetViewport(sheet, to.ctx, geometry, viewport, undefined, { preparedPlan, ...(w ? { words: w } : {}) })
      return to.calls.at(-1)!
    }
    const plain = paint(), translated = paint(words(DE))
    expect(plain[0]).toBe(english)
    expect(plain[4]).toBeUndefined()
    expect(translated[0]).toBe(german)
    expect(translated.slice(1, 4)).toEqual(plain.slice(1, 4))
    // It stays inside the box: 8 px free on each side.
    expect(translated[4]).toBe(box.width - 16)
  })

  it('draws the cells of a sheet the same in every language', () => {
    const paint = (w?: ViewportWords) => {
      const to = recorder()
      renderSheetViewport(sheet, to.ctx, geometry, viewport, undefined, w ? { words: w } : {})
      return to.calls
    }
    expect(paint().map(([text]) => text)).toContain('東京の売上')
    expect(paint(words(DE))).toEqual(paint())
  })

  const frame = (plan: ViewportPlan, w?: ViewportWords): SheetFrame => ({
    sheet, geometry, identity: { docId: 'd', sheetId: 's', valueGen: 0, fontGen: 0, viewGen: 0 }, origin: { x: 0, y: 0 }, viewport: { width: 200, height: 80 }, zoom: 1, dpr: 1, extent,
    paletteKey: '', layoutCache: new LayoutCache(), merges: new MergeQueryCache(), plan: () => plan, ...(w ? { words: w } : {}),
  })
  const tiles = () => {
    const drawn: string[] = [], renderer = new SheetTileRenderer('D', 0, () => {
      const { canvas, ctx } = recorder(), draw = ctx.fillText
      ctx.fillText = (...args) => { drawn.push(args[0]); draw(...args) }
      return { canvas, width: 512, height: 512, close() { canvas.width = 0; canvas.height = 0 } }
    })
    return { renderer, drawn, pane: recorder().ctx }
  }
  it('repaints a kept summary in the new language, and only then', () => {
    const { renderer, drawn, pane } = tiles()
    renderer.present(pane, frame(coarse, words(DE)))
    expect(renderer.cache.stats().tiles).toBe(1)
    renderer.present(pane, frame(coarse, words(DE)))
    expect(drawn).toEqual([de['sheet.paintZoomIn']])
    renderer.present(pane, frame(coarse, words(JA)))
    expect(drawn).toEqual([de['sheet.paintZoomIn'], ja['sheet.paintZoomIn']])
    renderer.present(pane, frame(coarse))
    expect(drawn.at(-1)).toBe('Zoom in or inspect a cell for detail')
    expect(renderer.cache.stats().tiles).toBe(1)
    renderer.dispose()
  })
  it('keeps the tiles that show cells when the language changes', () => {
    const { renderer, pane } = tiles()
    renderer.present(pane, frame(detail, words(DE)))
    renderer.present(pane, frame(detail, words(JA)))
    expect(renderer.stats).toMatchObject({ basePaints: 1, tileHits: 1 })
    renderer.dispose()
  })

  it('follows the language in an open sheet without painting its cells again', FIRST_PAINT_TEST, async () => {
    const doc = workbookOf([{ sheetId: 's', cells: [{ row: 0, col: 0, value: 'Cell' }] }])
    const view = (source: TextSource) => <TextContext.Provider value={source}><InteractiveSheetDoc doc={doc} /></TextContext.Provider>
    const drawn: string[] = [], proto = Object.getPrototypeOf(document.createElement('canvas').getContext('2d')) as CanvasRenderingContext2D, fillText = proto.fillText
    vi.spyOn(proto, 'fillText').mockImplementation(function (this: CanvasRenderingContext2D, ...args) { drawn.push(args[0]); fillText.apply(this, args) })
    const ui = render(view(DE))
    await waitFor(() => expect(drawn).toContain('Cell'), FIRST_PAINT_WAIT)
    expect(drawn).toContain(de['sheet.loadingCells'])
    expect(drawn).not.toContain('Loading…')
    await act(async () => { await new Promise((r) => setTimeout(r, 50)) })
    const cells = drawn.filter((text) => text === 'Cell').length
    ui.rerender(view(JA))
    await act(async () => { await new Promise((r) => setTimeout(r, 50)) })
    expect(drawn.filter((text) => text === 'Cell')).toHaveLength(cells)
  })
})
