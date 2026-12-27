import { act, cleanup, render, waitFor, type RenderResult } from '@testing-library/react'
import { createRef } from 'react'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { showLoader, SlideShowError, type OfficeViewerHandle, type PresentPlatform } from '../src/components/present'
import { OfficePackage } from '../src/core/zip'
import de from '../src/i18n/locales/de'
import ja from '../src/i18n/locales/ja'
import { textLoader } from '../src/i18n/react'
import { buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'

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
