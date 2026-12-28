import { act, cleanup, fireEvent, render, waitFor, type RenderResult } from '@testing-library/react'
import type { ComponentProps } from 'react'
import { renderToString } from 'react-dom/server'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { MACROS_NOTICE_CODE } from '../src/core/macros'
import { OfficePackage } from '../src/core/zip'
import de from '../src/i18n/locales/de'
import ja from '../src/i18n/locales/ja'
import { textLoader } from '../src/i18n/react'
import type { RemoteOfficeDoc } from '../src/stream/remote/remote-doc'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildDocx, buildXlsx } from '../src/testdata/ooxml-builders'
import { fixture } from './helpers/vba-fixture'

const h = vi.hoisted(() => ({ chromeRequested: false, sheetCode: Promise.resolve() }))
vi.mock('../src/components/paged/PagedChrome', async (importOriginal) => {
  h.chromeRequested = true
  return importOriginal()
})

vi.mock('../src/components/xlsx/InteractiveSheetDoc', async (importOriginal) => {
  await h.sheetCode
  return importOriginal()
})

type LoadModule = Awaited<ReturnType<typeof textLoader.load>>
const realLoad = textLoader.load
const stall = () => { textLoader.load = () => new Promise(() => {}) }
/** Language files that arrive when the test says so. */
function gated(): Record<string, () => Promise<void>> {
  const arrive: Record<string, () => Promise<void>> = {}
  textLoader.load = async () => ({
    load: async (locale?: string) => {
      const loaded = await (await realLoad()).load(locale)
      await new Promise<void>((ok) => { arrive[locale!] = () => act(async () => { ok() }) })
      return loaded
    },
  }) as LoadModule
  return arrive
}
afterEach(() => { cleanup(); vi.restoreAllMocks(); vi.useRealTimers(); textLoader.load = realLoad })

const open = async (bytes: Uint8Array) => detectAndParse(await OfficePackage.load(bytes))
const docx = async () => open(await buildDocx([{ runs: [{ text: 'x' }] }]))
const book = async () => open(await buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }]))
const docm = async () => open(await asVariant(await buildDocx([{ runs: [{ text: 'x' }] }]), 'docm', { parts: { 'word/vbaProject.bin': fixture() } }))
const viewer = (ui: RenderResult) => ui.container.querySelector('[data-officeview-root]')!
const label = (ui: RenderResult) => viewer(ui).getAttribute('aria-label')
const root = (ui: RenderResult) => ui.container.querySelector('[data-ov-theme-root]')!
const placeholder = (ui: RenderResult) => ui.container.querySelector('[data-testid="officeview-toolbar-placeholder"]')
type Messages = ComponentProps<typeof OfficeDoc>['messages']

describe('opening in another language', () => {
  // First, while the toolbar's module has not been asked for yet.
  it('starts the toolbar code and the language file together', async () => {
    stall()
    const ui = render(<OfficeDoc document={await docx()} locale="de" />)
    await waitFor(() => expect(h.chromeRequested).toBe(true))
    await act(async () => { await import('../src/components/paged/PagedChrome') })
    expect(placeholder(ui)).toBeTruthy()
    expect(ui.queryByRole('searchbox')).toBeNull()
  })

  it('keeps a document that must not print out of print before the language arrives', async () => {
    stall()
    // A host without officeview.css: its print rules are missing, so the viewer adds one of its own.
    const styled = window.getComputedStyle.bind(window)
    vi.spyOn(window, 'getComputedStyle').mockImplementation((el, pseudo) => {
      const style = styled(el, pseudo), read = style.getPropertyValue.bind(style)
      style.getPropertyValue = (name) => name === '--ov-sentinel' ? '' : read(name)
      return style
    })
    vi.spyOn(console, 'warn').mockImplementation(() => {})
    const ui = render(<OfficeDoc document={await docx()} locale="de" allowPrint={false} />)
    await waitFor(() => expect(document.head.querySelector('[data-ov-print-guard]')).toBeTruthy())
    expect(placeholder(ui)).toBeTruthy()
    expect(ui.queryByRole('searchbox')).toBeNull()
  })

  it('opens the search asked for while the language was loading', async () => {
    const arrive = gated()
    const ui = render(<OfficeDoc document={await docx()} locale="de" />)
    await act(async () => { await import('../src/components/paged/PagedChrome') })
    await waitFor(() => expect(arrive.de).toBeDefined())
    act(() => { fireEvent.keyDown(viewer(ui), { key: 'f', ctrlKey: true, metaKey: true }) })
    await act(async () => {})
    await arrive.de!()
    expect(document.activeElement).toBe(await ui.findByRole('searchbox'))
  })

  it('shows the placeholder, then the language, and never English', async () => {
    const ui = render(<OfficeDoc document={await docx()} locale="de" />)
    const seen = new Set([label(ui)])
    const watch = new MutationObserver(() => seen.add(label(ui)))
    watch.observe(ui.container, { subtree: true, attributes: true, childList: true })
    expect(placeholder(ui)).toBeTruthy()
    await ui.findByRole('searchbox')
    watch.disconnect()
    expect([...seen]).toEqual(['', de['core.viewer']])
    expect(root(ui).getAttribute('data-ov-locale')).toBe('de')
    await waitFor(() => expect(ui.container.querySelector('canvas')!.getAttribute('aria-label')).toMatch(/^Seite \d+x\d+$/))
  })

  it('renders the placeholder on the server', async () => {
    const html = renderToString(<OfficeDoc document={await docx()} locale="de" />)
    expect(html).toContain('officeview-toolbar-placeholder')
    expect(html).not.toContain('Document viewer')
  })

  it('shows a blank status for a sheet, then the sheet', async () => {
    let arrive!: () => void
    h.sheetCode = new Promise((ok) => { arrive = ok })
    const ui = render(<OfficeDoc document={await book()} interactiveSheets locale="de" />)
    expect(ui.getByRole('status').textContent).toBe('')
    await waitFor(() => expect(ui.getByRole('status').textContent).toBe(de['core.sheetLoading']))
    expect(ui.getByRole('status').getAttribute('lang')).toBe('de')
    expect(root(ui).getAttribute('data-ov-locale')).toBe('de')
    arrive()
    await waitFor(() => expect(ui.container.querySelector('[data-officeview-sheet-instance]')).toBeTruthy(), { timeout: 15_000 })
    expect(root(ui).getAttribute('data-ov-locale')).toBe('de')
  }, 20_000)

  it('translates the macro notice of a page view and marks its language', async () => {
    const ui = render(<OfficeDoc document={await docm()} locale="de" />)
    const notice = await ui.findByText(de['core.macros'])
    expect(notice.getAttribute('lang')).toBe('de')
    expect(await ui.findByRole('button', { name: de['macros.button'] })).toBeTruthy()
  })

  it('translates the macro notice of a sheet view', async () => {
    const bytes = await asVariant(await buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }]), 'xlsm', { parts: { 'xl/vbaProject.bin': fixture() } })
    const ui = render(<OfficeDoc document={await open(bytes)} interactiveSheets locale="de" />)
    await waitFor(() => expect(ui.container.textContent).toContain(de['core.macros']), { timeout: 15_000 })
    expect(ui.container.textContent).not.toContain('They are not run')
  }, 20_000)

  it('holds a streamed document until its text is ready, then translates its macro notice', async () => {
    const arrive = gated()
    const manifest = {
      name: 'report.docm', kind: 'docx', units: { count: 1, list: [{ w: 100, h: 50 }] },
      can: { search: true, copy: true, print: true, textA11y: false, present: false, notes: false, links: false },
      caps: { copy: { maxChars: 1000 }, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
      recorder: { scalesBuckets: [1, 2] }, notices: [MACROS_NOTICE_CODE],
    }
    const doc = {
      kind: 'remote', manifest, units: async () => [{ widthPx: 100, heightPx: 50 }], paint: async () => {},
      search: () => new Promise(() => {}), copy: () => new Promise(() => {}), close() {}, ended: new Promise(() => {}),
    } as unknown as RemoteOfficeDoc
    const ui = render(<OfficeDoc document={doc} locale="de" />)
    await act(async () => { await import('../src/components/remote/RemoteDocView') })
    await waitFor(() => expect(arrive.de).toBeDefined())
    expect(ui.container.querySelector('[data-ov-theme-root]')).toBeNull()
    await arrive.de!()
    expect(root(ui).getAttribute('data-ov-locale')).toBe('de')
    expect(ui.container.querySelector('[role="status"]')!.textContent).toBe(de['core.macros'])
  })
})

describe('messages from the host', () => {
  it('written inline show from the first paint and never load anything again', async () => {
    const load = vi.fn(realLoad)
    textLoader.load = load
    const doc = await docx()
    const mine = (): Messages => ({ 'core.viewer': 'Mine' })
    const ui = render(<OfficeDoc document={doc} messages={mine()} />)
    expect(label(ui)).toBe('Mine')
    for (let i = 0; i < 5; i++) ui.rerender(<OfficeDoc document={doc} messages={mine()} />)
    await ui.findByRole('searchbox')
    expect(label(ui)).toBe('Mine')
    expect(load).not.toHaveBeenCalled()
  })

  it('written inline beside a locale load it once, and win over it', async () => {
    const load = vi.fn(realLoad)
    textLoader.load = load
    const doc = await docx()
    const view = () => <OfficeDoc document={doc} locale="de" messages={{ 'core.page': ({ w }) => `Blatt ${w}` }} />
    const ui = render(view())
    for (let i = 0; i < 5; i++) ui.rerender(view())
    await waitFor(() => expect(label(ui)).toBe(de['core.viewer']))
    await waitFor(() => expect(ui.container.querySelector('canvas')!.getAttribute('aria-label')).toMatch(/^Blatt \d+$/))
    expect(load).toHaveBeenCalledTimes(1)
  })
})

describe('changing the language', () => {
  it('uses the last of two quick changes, even when the first file arrives last', async () => {
    const arrive = gated()
    const doc = await docx()
    const ui = render(<OfficeDoc document={doc} locale="ja" />)
    ui.rerender(<OfficeDoc document={doc} locale="de" />)
    await waitFor(() => expect(Object.keys(arrive).sort()).toEqual(['de', 'ja']))
    await arrive.de!()
    await arrive.ja!()
    expect(label(ui)).toBe(de['core.viewer'])
  })

  it('keeps the current text and pages while the next file loads, and if it never arrives', async () => {
    const doc = await docx()
    const ui = render(<OfficeDoc document={doc} locale="ja" />)
    await waitFor(() => expect(label(ui)).toBe(ja['core.viewer']))
    const canvas = await waitFor(() => { const c = ui.container.querySelector('canvas'); expect(c).toBeTruthy(); return c })
    stall()
    vi.useFakeTimers()
    ui.rerender(<OfficeDoc document={doc} locale="de" />)
    expect(label(ui)).toBe(ja['core.viewer'])
    await act(async () => { await vi.advanceTimersByTimeAsync(3500) })
    expect(label(ui)).toBe(ja['core.viewer'])
    expect(root(ui).getAttribute('data-ov-locale')).toBe('ja')
    expect(ui.container.querySelector('canvas')).toBe(canvas)
  })

  it('back to none returns to English with no language set', async () => {
    const doc = await docx()
    const ui = render(<OfficeDoc document={doc} locale="de" />)
    await waitFor(() => expect(label(ui)).toBe(de['core.viewer']))
    ui.rerender(<OfficeDoc document={doc} />)
    await waitFor(() => expect(label(ui)).toBe('Document viewer'))
    expect(root(ui).hasAttribute('data-ov-locale')).toBe(false)
  })
})

describe('a language file that is late or missing', () => {
  it('shows English after 3 seconds, then the language when it does arrive', async () => {
    const arrive = gated()
    const doc = await docx()
    vi.useFakeTimers({ shouldAdvanceTime: true })
    const ui = render(<OfficeDoc document={doc} locale="de" />)
    await act(async () => { await vi.advanceTimersByTimeAsync(2500) })
    expect(label(ui)).toBe('')
    await act(async () => { await vi.advanceTimersByTimeAsync(1000) })
    expect(label(ui)).toBe('Document viewer')
    await waitFor(() => expect(arrive.de).toBeDefined())
    await arrive.de!()
    expect(label(ui)).toBe(de['core.viewer'])
  })

  it('shows English after 3 seconds in all, however often the language changes, and warns once', async () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    stall()
    const doc = await docx()
    vi.useFakeTimers({ shouldAdvanceTime: true })
    const ui = render(<OfficeDoc document={doc} locale="ja" />)
    await act(async () => { await vi.advanceTimersByTimeAsync(2000) })
    ui.rerender(<OfficeDoc document={doc} locale="de" />)
    await act(async () => { await vi.advanceTimersByTimeAsync(800) })
    expect(label(ui)).toBe('')
    await act(async () => { await vi.advanceTimersByTimeAsync(500) })
    expect(label(ui)).toBe('Document viewer')
    await act(async () => { await vi.advanceTimersByTimeAsync(5000) })
    expect(warn.mock.calls.filter(([m]) => /chunk not loaded/.test(String(m)))).toHaveLength(1)
  })

  it('shows English and one warning when the file fails, and the viewer works', async () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
    textLoader.load = () => Promise.reject(new Error('gone'))
    const ui = render(<OfficeDoc document={await docx()} locale="de" />)
    await ui.findByRole('searchbox')
    expect(label(ui)).toBe('Document viewer')
    expect(warn).toHaveBeenCalledTimes(1)
  })
})

it('two viewers on one page show two languages', async () => {
  const doc = await docx()
  const ui = render(<><OfficeDoc document={doc} locale="de" /><OfficeDoc document={doc} locale="ja" /></>)
  await waitFor(() => expect([...ui.container.querySelectorAll('[data-officeview-root]')].map((r) => r.getAttribute('aria-label')))
    .toEqual([de['core.viewer'], ja['core.viewer']]))
})

it('without a locale, nothing carries a language and nothing is loaded', async () => {
  const load = vi.fn(realLoad)
  textLoader.load = load
  for (const document of [await docm(), await book()]) {
    const ui = render(<OfficeDoc document={document} interactiveSheets />)
    await waitFor(() => expect(ui.container.querySelector('canvas,[data-officeview-sheet-instance]')).toBeTruthy(), { timeout: 15_000 })
    expect(ui.container.querySelectorAll('[lang],[data-ov-locale]')).toHaveLength(0)
    cleanup()
  }
  expect(load).not.toHaveBeenCalled()
}, 20_000)
