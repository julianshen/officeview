import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import { useRef, type ReactElement } from 'react'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { detectAndParse } from '../src/components/loadOfficeSource'
import MacroPanel from '../src/components/MacroPanel'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { FindInspector, type FindInspectorProps } from '../src/components/paged/FindInspector'
import { PageCharts } from '../src/components/paged/PageCharts'
import { printLoader } from '../src/components/paged/PagedChrome'
import { PagedStatus, type PagedKind } from '../src/components/paged/PagedStatus'
import { PagedToolbar, type PagedToolbarProps } from '../src/components/paged/PagedToolbar'
import { Spine } from '../src/components/paged/Spine'
import { showLoader, SlideShowError, type PresentPlatform } from '../src/components/present'
import RemoteDocView from '../src/components/remote/RemoteDocView'
import { printFailure } from '../src/components/remote/RemotePrint'
import { A11Y_RETRY_MS, a11yFailure, copyFailure } from '../src/components/remote/RemoteText'
import { AppearanceMenu } from '../src/components/ui/appearance'
import { ExtensionTag, ViewOnly, type DocumentKind } from '../src/components/ui/chrome'
import { useTooltips } from '../src/components/ui/tooltip'
import { SearchBar, ZoomControls } from '../src/components/viewerControls'
import { MACROS_NOTICE_CODE } from '../src/core/macros'
import type { SearchMatch } from '../src/core/search'
import type { VbaModule } from '../src/core/vba/source'
import * as vba from '../src/core/vba/source'
import { OfficePackage } from '../src/core/zip'
import { english, marked } from '../src/debug/marked'
import { controls } from '../src/i18n/en/controls'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import enGB from '../src/i18n/locales/en-GB'
import ja from '../src/i18n/locales/ja'
import { TextContext } from '../src/i18n/react'
import { EN, say } from '../src/i18n/say'
import type { Fmt, TextSource, ViewerMessages } from '../src/i18n/types'
import type { Paintable } from '../src/render/paint'
import { StreamSessionError } from '../src/stream/remote/errors'
import { remoteShowLoader } from '../src/stream/remote/present-start'
import type { PrintedPage, RemoteOfficeDoc } from '../src/stream/remote/remote-doc'
import { ACCENTS } from '../src/styles/tokens'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { mockViewerLayout } from './helpers/paged-viewer'
import { code, fixture } from './helpers/vba-fixture'
import { SAMPLES } from './helpers/i18n-samples'
import { unmarked } from './helpers/unmarked'

const f = fmt('en-US')
const text = (table: ViewerMessages, key: string): string => {
  const m = table[key as keyof ViewerMessages] as string | ((args: unknown, f: Fmt) => string)
  return typeof m === 'string' ? m : m(SAMPLES[key as keyof typeof SAMPLES], f)
}

describe('the test language', () => {
  it('is at least 40% longer, keeps every value, and is marked once', () => {
    expect(Object.keys(marked)).toEqual(Object.keys(english))
    for (const key of Object.keys(english)) {
      const plain = text(english, key), long = text(marked, key)
      expect(long, key).toMatch(/^⟦[^⟦⟧]+⟧$/)
      expect(long, key).toContain(plain)
      expect(long.length, key).toBeGreaterThanOrEqual(plain.length * 1.4)
    }
  })
  it('can still wrap: no added word is longer than ten letters', () => {
    const added = text(marked, 'errors.unknownFile').replace(text(english, 'errors.unknownFile'), '')
    for (const word of added.replace(/[⟦⟧]/g, '').split(' ')) expect(word.length).toBeLessThanOrEqual(10)
  })
})

describe('unmarked', () => {
  const page = (html: string) => { const root = document.createElement('div'); root.innerHTML = html; return root }
  it('reports text, spoken attributes, and words beside a marked text', () => {
    expect(unmarked(page('<p>Zoom</p><button aria-label="Close" title="Shut">x</button><input placeholder="Search…"><b>⟦Page⟧ of many</b>')))
      .toEqual(['Zoom', 'aria-label: Close', 'title: Shut', 'placeholder: Search…', '⟦Page⟧ of many'])
  })
  it('skips numbers, signs, marked text, styles and the text of the document', () => {
    expect(unmarked(page('<p>100%</p><p>3 / 10</p><i title="⟦Zoom⟧">⟦Zoom xx⟧</i><style>a{color:red}</style><q data-doc title="Budget">Budget <b>2026 plan</b></q>'), '[data-doc]')).toEqual([])
  })
  it('reads the attributes of the root itself', () => {
    const root = page(''); root.setAttribute('aria-label', 'Viewer')
    expect(unmarked(root)).toEqual(['aria-label: Viewer'])
  })
})

afterEach(cleanup)
const MARKED: TextSource = { ...EN, table: marked }
const inLocale = (tag: string, table: Partial<ViewerMessages>): TextSource => ({ tag, table, f: fmt(tag) })
const show = (ui: ReactElement, source: TextSource = MARKED) => render(<TextContext.Provider value={source}>{ui}</TextContext.Provider>)
const nothing = () => {}

describe('controls shared by every view', () => {
  function Search(p: Partial<Parameters<typeof SearchBar>[0]>) {
    const ref = useRef<HTMLInputElement | null>(null)
    return <SearchBar inputRef={ref} query="x" onQuery={nothing} count={14} active={1} indexing={false} onPrev={nothing} onNext={nothing} {...p} />
  }
  const status = (p: Partial<Parameters<typeof SearchBar>[0]>, source?: TextSource) => {
    const { container, getByTestId } = show(<Search {...p} />, source)
    const text = getByTestId('officeview-search-status').textContent
    expect(source ? [] : unmarked(container)).toEqual([])
    cleanup()
    return text
  }

  it('the search bar shows only marked text', () => {
    for (const p of [{}, { indexing: true }, { count: 0 }, { count: 0, query: '' }, { count: 0, note: '3' }, { countLabel: '200+' }]) status(p)
  })
  it('the search status is as before in English, and written as each language writes it', () => {
    const states: [Partial<Parameters<typeof SearchBar>[0]>, string, string][] = [
      [{}, '2 of 14', '2 von 14'],
      [{ note: 'incomplete' }, '2 of 14 (incomplete)', '2 von 14 (incomplete)'],
      [{ count: 1234 }, '2 of 1234', '2 von 1.234'],
      [{ countLabel: '200+' }, '2 of 200+', '2 von 200+'],
      [{ count: 0 }, 'no matches', 'keine Treffer'],
      [{ count: 0, note: 'incomplete' }, 'no matches (incomplete)', 'keine Treffer (incomplete)'],
      [{ count: 0, query: '' }, '', ''],
      [{ failure: 'search failed' }, 'search failed', 'search failed'],
    ]
    for (const [p, en, german] of states) { expect(status(p, EN)).toBe(en); expect(status(p, inLocale('de', de))).toBe(german) }
  })
  it('the zoom controls, the View only chip and the kind tag show only marked text', () => {
    const kinds: DocumentKind[] = ['document', 'slides', 'sheet-pages', 'sheet']
    const { container } = show(<><ZoomControls zoom={1.25} onIn={nothing} onOut={nothing} onReset={nothing} atFit={false} /><ViewOnly />{kinds.map((kind) => <ExtensionTag key={kind} kind={kind} />)}</>)
    expect(unmarked(container)).toEqual([])
  })
  it('a file extension is the file\'s own, and its language is unknown', () => {
    const { container } = show(<><ExtensionTag name="Report.docx" kind="document" /><ExtensionTag kind="document" /></>, inLocale('de', de))
    expect([...container.children].map((el) => [el.textContent, el.getAttribute('lang')])).toEqual([['.docx', ''], [de['controls.kindDocument'], 'de']])
  })

  const look = { theme: 'light', accent: 'custom', customAccent: '#ffd400', locked: { mode: false, accent: false } } as const
  const card = (source?: TextSource) => {
    const ui = show(<AppearanceMenu look={look} />, source)
    fireEvent.click(ui.container.querySelector('[data-ov-control=appearance]')!)
    return ui
  }
  it('the Appearance card shows only marked text', () => {
    const ui = card()
    expect(ui.getByTestId('officeview-accent-adjusted')).toBeTruthy()
    // A color code is the same in every language.
    expect(unmarked(ui.container, 'code')).toEqual([])
  })
  it('the line about a darkened accent keeps the color in its own style, wherever the sentence puts it', () => {
    for (const [source, before] of [[EN, 'Darkened to '], [inLocale('de', de), 'Auf '], [inLocale('ja', ja), /.+/]] as const) {
      const line = card(source).getByTestId('officeview-accent-adjusted'), color = line.querySelector('code')!.textContent!
      expect(color).toMatch(/^#[0-9A-F]{6}$/)
      expect(line.firstChild!.textContent).toMatch(before)
      const said = source === EN ? controls['controls.darkened']({ color }) : (source.table['controls.darkened'] as (a: { color: string }, f: Fmt) => string)({ color }, source.f)
      expect(line.textContent).toBe(said)
      cleanup()
    }
  })
  it('a host\'s own line about a darkened accent may leave the color out', () => {
    const line = card({ ...EN, over: { 'controls.darkened': () => 'Adjusted.' } }).getByTestId('officeview-accent-adjusted')
    expect(line.textContent).toBe('Adjusted.')
  })
  it('color is spelled for American readers, and colour for British ones', () => {
    expect(card(EN).getByLabelText('Custom accent color')).toBeTruthy()
    cleanup()
    expect(card(inLocale('en-GB', enGB)).getByLabelText('Custom accent colour')).toBeTruthy()
  })
  it('the English accent names are those of the tokens', () => {
    const names = Object.entries(ACCENTS).map(([key, { name }]) => [`controls.accent${key[0].toUpperCase()}${key.slice(1)}`, name])
    expect(names.map(([id]) => [id, controls[id as keyof typeof controls]])).toEqual(names)
  })

  it('every shared control has the language of its text, and none without a locale', () => {
    const all = <><Search /><ZoomControls zoom={1} onIn={nothing} onOut={nothing} onReset={nothing} atFit={false} /><ViewOnly /><AppearanceMenu look={look} /></>
    expect([...show(all, inLocale('de', de)).container.children].map((el) => el.getAttribute('lang'))).toEqual(['de', 'de', 'de', 'de'])
    cleanup()
    expect(show(all, EN).container.querySelector('[lang]')).toBeNull()
  })
  it('a tooltip card has the language of its control', () => {
    vi.useFakeTimers()
    try {
      function Host() {
        const ref = useRef<HTMLDivElement | null>(null)
        useTooltips(ref)
        return <div lang="fr"><div data-ov-theme-root=""><div ref={ref}><p lang="de"><button aria-label="a" title="Drucken">a</button></p><p lang=""><span title="報告.docx">報告.docx</span></p><button aria-label="b" title="Print">b</button></div></div></div>
      }
      const ui = render(<Host />)
      const languages = [...ui.container.querySelectorAll('[title]')].map((el) => {
        fireEvent.pointerOver(el, { pointerType: 'mouse' })
        vi.advanceTimersByTime(400)
        return document.querySelector('[data-officeview-ui=tooltip]')!.getAttribute('lang')
      })
      expect(languages).toEqual(['de', '', null])
    } finally { vi.useRealTimers() }
  })
})

describe('the zoom', () => {
  it('is a percentage as the language writes it', () => {
    const readout = (source: TextSource) => {
      const { getByTestId } = show(<ZoomControls zoom={1.2} onIn={nothing} onOut={nothing} onReset={nothing} atFit={false} />, source)
      const text = getByTestId('officeview-zoom-controls').textContent
      cleanup()
      return text
    }
    expect([EN, inLocale('ja', ja), inLocale('de', de)].map(readout)).toEqual(['120%', '120%', '120\u00a0%'])
  })
})

describe('Word and PowerPoint pages', () => {
  const OF_FILE = '[data-testid=officeview-title], [data-testid=officeview-extension]'
  const GERMAN = inLocale('de', de), JAPANESE = inLocale('ja', ja)
  const bar = (p: Partial<PagedToolbarProps> = {}) => (
    <PagedToolbar title="報告.docx" kind="document" current={3} total={10} onPrev={nothing} onNext={nothing} zoom={1.2} onZoomIn={nothing} onZoomOut={nothing}
      onZoomTo={nothing} maxZoom={4} onResetZoom={nothing} onFit={nothing} fitActive onCopy={nothing} copyEnabled copyState="idle" onPrint={nothing}
      spine={{ pressed: true, onToggle: nothing }} compact={false} wide showSearch showZoom focusSearchRequest={0} onEscapeToDocument={nothing} {...p} />
  )
  const deck = { kind: 'slides', present: { start: nothing } } as const
  const control = (ui: { container: HTMLElement }, name: string) => ui.container.querySelector<HTMLElement>(`[data-ov-control="${name}"]`)!
  const stubShow = () => { vi.spyOn(showLoader, 'load').mockResolvedValue({ prepareScreens: nothing } as never) }
  afterEach(() => { vi.restoreAllMocks() })

  it('a Word page and a deck show only marked text, compact and regular', () => {
    stubShow()
    for (const kind of [{}, deck, { kind: 'sheet-pages' }] as const) for (const compact of [false, true]) {
      for (const state of [{}, { copyState: 'done' }, { copyState: 'failed' }, { current: 1, total: 0 }] as const) {
        const ui = show(bar({ ...kind, compact, ...state }))
        for (const menu of ['more', 'present-more']) if (control(ui, menu)) fireEvent.click(control(ui, menu))
        expect(ui.queryAllByRole('menuitem').length > 0, JSON.stringify({ kind, compact })).toBe(compact || 'present' in kind)
        expect(unmarked(ui.container, OF_FILE), JSON.stringify({ kind, compact, state })).toEqual([])
        cleanup()
      }
    }
  })
  it('the status line shows only marked text', () => {
    for (const kind of ['document', 'slides', 'sheet-pages'] as const) for (const [total, words] of [[0, null], [10, 1234]] as const)
      expect(unmarked(show(<PagedStatus kind={kind} current={3} total={total} words={words} />).container)).toEqual([])
  })
  it('1,234 words in English and 1.234 Wörter in German', () => {
    const words = (n: number | null, source: TextSource) => {
      const text = show(<PagedStatus kind="document" current={3} total={10} words={n} />, source).getByTestId('officeview-status').textContent
      cleanup()
      return text
    }
    expect([1234, 1, null].map((n) => words(n, EN))).toEqual(['Page 3 of 10 · 1,234 words', 'Page 3 of 10 · 1 words', 'Page 3 of 10 · — words'])
    expect([1234, 1, null].map((n) => words(n, GERMAN))).toEqual(['Seite 3 von 10 · 1.234 Wörter', 'Seite 3 von 10 · 1 Wort', 'Seite 3 von 10 · — Wörter'])
  })

  it.each([['Present', false, 'present-more'], ['More', true, 'more']])('a language change keeps the open %s menu and its focused item', (_, compact, menu) => {
    stubShow()
    const at = (source: TextSource) => <TextContext.Provider value={source}>{bar({ ...deck, compact })}</TextContext.Provider>
    const ui = render(at(GERMAN))
    fireEvent.click(control(ui, menu))
    fireEvent.keyDown(document.activeElement!, { key: 'ArrowDown' })
    const item = document.activeElement!
    expect([item.getAttribute('role'), item.textContent]).toEqual(['menuitem', de['paged.fromCurrent']])
    ui.rerender(at(JAPANESE))
    expect(document.activeElement).toBe(item)
    expect(item.textContent).toBe(ja['paged.fromCurrent'])
    expect(ui.getByRole('menu')).toBeTruthy()
  })

  it('the title is marked as unknown language, and has no lang without a locale', () => {
    const ui = show(bar(), GERMAN)
    expect(ui.getByRole('toolbar').getAttribute('lang')).toBe('de')
    expect([ui.getByTestId('officeview-title'), ui.getByTestId('officeview-extension')].map((el) => el.getAttribute('lang'))).toEqual(['', ''])
    cleanup()
    const all = <>{bar({ ...deck })}<PagedStatus kind="document" current={1} total={2} words={3} /></>
    expect(show(all, EN).container.querySelector('[lang]')).toBeNull()
    cleanup()
    expect(show(<PagedStatus kind="document" current={1} total={2} words={3} />, GERMAN).getByTestId('officeview-status').getAttribute('lang')).toBe('de')
  })

  const page = (over: Partial<Paintable> = {}): Paintable => ({ spec: { widthPx: 800, heightPx: 1000 } as Paintable['spec'], paint: vi.fn(), ...over })
  const spine = (pages: Paintable[], kind: PagedKind = 'document') => <Spine pages={pages} kind={kind} current={1} onGo={nothing} />
  it('thumbnail labels are in the language, and no canvas gets a new lang', () => {
    const ui = show(<div lang="fr">{spine([page(), page()])}</div>, GERMAN)
    expect(ui.getAllByRole('button').map((b) => b.getAttribute('aria-label'))).toEqual([null, null])
    expect(['Seite 1', 'Seite 2'].map((name) => ui.getByRole('button', { name }).querySelector('[lang]')!.getAttribute('lang'))).toEqual(['de', 'de'])
    expect(ui.getByRole('navigation', { name: 'Seiten' }).firstElementChild!.getAttribute('lang')).toBe('de')
    expect([...ui.container.querySelectorAll('canvas')].map((c) => c.closest('[lang]')!.getAttribute('lang'))).toEqual(['fr', 'fr'])
    cleanup()
    for (const kind of ['document', 'slides'] as const) { expect(unmarked(show(spine([page()], kind)).container)).toEqual([]); cleanup() }
    const plain = show(spine([page()]), EN)
    expect(plain.getByRole('button').getAttribute('aria-label')).toBe('Page 1')
    expect(plain.container.querySelector('[lang]')).toBeNull()
    expect(plain.getByRole('button').textContent).toBe('1')
  })
  it('a sheet-too-large thumbnail is painted again after a language change', async () => {
    let said = 'too large'
    const refusal = page({ words: () => [said] }), other = page(), pages = [refusal, other]
    const at = (source: TextSource) => <TextContext.Provider value={source}>{spine(pages, 'sheet-pages')}</TextContext.Provider>
    const painted = () => [refusal, other].map((p) => (p.paint as ReturnType<typeof vi.fn>).mock.calls.length)
    const ui = render(at(EN))
    await waitFor(() => expect(painted()).toEqual([1, 1]))
    said = 'zu groß'
    ui.rerender(at(GERMAN))
    await waitFor(() => expect(painted()).toEqual([2, 1]))
  })

  const chart = (description: string, over = {}) => ({ description, ...over }) as NonNullable<Paintable['charts']>[number]
  const charts = [page(), page({ charts: [chart('Column chart, 2 series'), chart('Pie chart')], chartTotal: 12 }), page({ charts: [chart('Line chart')] }), page({ charts: [chart('Not kept', { notice: true })] })]
  it('chart descriptions prepared in English are marked English; their list and its notes have the language', () => {
    const ui = show(<PageCharts pages={charts} kind="document" selectable />, GERMAN)
    expect(ui.getAllByRole('list').map((l) => [l.getAttribute('aria-label'), l.getAttribute('lang')]))
      .toEqual([['Diagramme auf Seite 2 (12)', 'de'], ['Diagramme auf Seite 3 (1)', 'de'], ['Diagramme auf Seite 4', 'de']])
    expect([...ui.container.querySelectorAll('li')].map((l) => l.getAttribute('lang'))).toEqual(['en', 'en', 'en', null])
    cleanup()
    for (const [kind, name] of [['document', 'page'], ['slides', 'slide'], ['sheet-pages', 'sheet']] as const) {
      expect(unmarked(show(<PageCharts pages={charts} kind={kind} selectable />).container, 'li')).toEqual([])
      cleanup()
      const plain = show(<PageCharts pages={charts} kind={kind} selectable />, EN)
      expect(plain.getAllByRole('list').map((l) => l.getAttribute('aria-label'))).toEqual([`Charts on ${name} 2 (12)`, `Charts on ${name} 3 (1)`, `Charts on ${name} 4`])
      expect(plain.container.querySelector('[lang]')).toBeNull()
      cleanup()
    }
  })
})

describe('find and print on pages', () => {
  const GERMAN = inLocale('de', de)
  /** Text of the file is marked as unknown language, so whatever is left must be a message. */
  const TAGGED: TextSource = { ...MARKED, tag: 'de' }, OF_FILE = '[lang=""]'
  const match = (pageIndex: number, start = 0): SearchMatch => ({ pageIndex, lineIndex: 0, start, end: start + 3, rects: [] })
  const find = (p: Partial<FindInspectorProps> = {}) => (
    <FindInspector top={0} kind="document" matches={[match(0), match(2), match(2, 9)]} active={1} indexing={false} onPick={nothing} onPrev={nothing} onNext={nothing} onClose={nothing} {...p} />
  )
  const snippet = () => '報告 of the year'

  it('the Find card shows only marked text, apart from excerpts', () => {
    for (const kind of ['document', 'slides', 'sheet-pages'] as const) for (const p of [{}, { snippet }, { matches: [] }, { matches: [match(0)] }, { indexing: true }]) {
      expect(unmarked(show(find({ kind, ...p }), TAGGED).container, OF_FILE), JSON.stringify({ kind, ...p })).toEqual([])
      cleanup()
    }
  })
  it('the Find card counts and places matches as each language does', () => {
    const rows = (p: Partial<FindInspectorProps>, source: TextSource) => {
      const ui = show(find(p), source)
      const text = [ui.getByTestId('officeview-find-count').textContent, ...ui.queryAllByRole('listitem').map((el) => el.textContent)]
      cleanup()
      return text
    }
    expect(rows({}, EN)).toEqual(['3 matches', 'p.1Page 1, match 1', 'p.3Page 3, match 1', 'p.3Page 3, match 2'])
    expect(rows({ kind: 'slides', matches: [match(4)] }, EN)).toEqual(['1 match', 's.5Slide 5, match 1'])
    expect(rows({}, GERMAN)).toEqual(['3 Treffer', 'S. 1Seite 1, Treffer 1', 'S. 3Seite 3, Treffer 1', 'S. 3Seite 3, Treffer 2'])
  })
  it('an excerpt is marked as unknown language', () => {
    const excerpt = (source: TextSource) => show(find({ snippet }), source).getAllByText(/報告/)[0]
    expect(excerpt(GERMAN).getAttribute('lang')).toBe('')
    expect(excerpt(GERMAN).closest('[lang=de]')).toBeTruthy()
    cleanup()
    // Without an excerpt the row is a sentence of the interface.
    expect(show(find(), GERMAN).getByText('Seite 1, Treffer 1').closest('[lang]')!.getAttribute('lang')).toBe('de')
    cleanup()
    expect(show(find({ snippet }), EN).container.querySelector('[lang]')).toBeNull()
  })

  describe('in the whole viewer', () => {
    let restore = nothing
    afterEach(() => { cleanup(); restore(); vi.restoreAllMocks() })
    /** A Word page with a query, its Find card, and a print that failed. */
    const open = async (props: Partial<Parameters<typeof OfficeDoc>[0]>) => {
      restore = mockViewerLayout({ width: 1400, height: 800 })
      vi.spyOn(printLoader, 'load').mockRejectedValue(new Error('network'))
      const doc = await detectAndParse(await OfficePackage.load(await buildDocx(['The quick brown fox', 'jumps over the fox'].map((text) => ({ runs: [{ text }] })))))
      const at = (more: typeof props) => <OfficeDoc document={doc} title="報告.docx" {...props} {...more} />
      const ui = render(at({}))
      const root = ui.container.querySelector('[data-officeview-root]')!
      fireEvent.change(await ui.findByRole('searchbox', {}, { timeout: 10_000 }), { target: { value: 'fox' } })
      const found = () => ui.container.querySelector('[data-officeview-ui="find-inspector"]')
      await waitFor(() => expect(found()?.querySelectorAll('[role=listitem]').length).toBe(2), { timeout: 10_000 })
      fireEvent.keyDown(root, { key: 'p', ctrlKey: true })
      const notice = ui.container.querySelector<HTMLElement>('[data-ov-print-notice]')!
      await waitFor(() => expect(notice.textContent).not.toBe(''))
      return { ui, found, notice, change: (more: typeof props) => ui.rerender(at(more)) }
    }

    it('everything around a Word page is marked, apart from the text of the file', async () => {
      const { ui } = await open({ locale: 'de', messages: marked })
      expect(ui.container.querySelector('[data-officeview-ui="spine"]')).toBeTruthy()
      expect(unmarked(ui.container, OF_FILE)).toEqual([])
    }, 30_000)
    it('a language change keeps the Find card open and changes its text', async () => {
      const { ui, found, change } = await open({ locale: 'de' })
      const card = found()!, close = ui.getByRole('button', { name: de['paged.findClose'] })
      expect(card.querySelector('h2')!.textContent).toBe('Suchen')
      close.focus()
      await act(async () => { change({ locale: 'ja' }) })
      await waitFor(() => expect(card.querySelector('h2')!.textContent).toBe('検索'))
      expect(found()).toBe(card)
      expect(document.activeElement).toBe(close)
      expect(close.getAttribute('aria-label')).toBe(ja['paged.findClose'])
    }, 30_000)
    it('a print notice on screen changes with the language', async () => {
      const { notice, change } = await open({ locale: 'de' })
      expect([notice.textContent, notice.getAttribute('lang')]).toEqual([de['controls.printFailed'], 'de'])
      await act(async () => { change({ locale: 'ja' }) })
      await waitFor(() => expect(notice.textContent).toBe(ja['controls.printFailed']))
      expect(notice.getAttribute('lang')).toBe('ja')
      expect(notice.querySelector('button')!.getAttribute('aria-label')).toBe(ja['paged.printDismiss'])
    }, 30_000)
  })
})

describe('streamed pages', () => {
  const GERMAN = inLocale('de', de)
  const TAGGED: TextSource = { ...MARKED, tag: 'de' }, OF_FILE = '[lang=""]'
  type Manifest = RemoteOfficeDoc['manifest']
  const LIST = [{ w: 200, h: 100 }, { w: 200, h: 100 }]
  /** A session with every service on. Its answers are empty until a test gives others. */
  function session(can: Partial<Manifest['can']> = {}, more: Record<string, unknown> = {}) {
    let settle: (e: StreamSessionError) => void = nothing
    const doc = {
      kind: 'remote',
      manifest: {
        name: 'deck.pptx', kind: 'pptx', units: { count: LIST.length, list: LIST },
        can: { search: true, copy: true, print: true, textA11y: true, present: true, notes: false, links: false, ...can },
        caps: { copy: { maxParagraphs: 20, maxSessionParagraphs: 60 }, a11y: 'focused', print: { maxPages: 2, maxSessionPages: 9 } },
        recorder: { scalesBuckets: [1, 2] }, notices: [MACROS_NOTICE_CODE],
      },
      units: async () => LIST.map((u) => ({ widthPx: u.w, heightPx: u.h })),
      paint: vi.fn(async () => {}),
      search: vi.fn(async (): Promise<unknown> => ({ total: 0, truncated: false })),
      select: vi.fn(async () => ({ units: [], paragraphs: 0 })),
      copy: vi.fn(async (): Promise<string> => ''),
      a11y: vi.fn(async (_unit: number, k?: number): Promise<unknown> => [0, 1].map((j) => ({ rect: { x: 0, y: 0, width: 9, height: 9 }, ...(j === k ? { text: 'Text of the file' } : {}) }))),
      print: vi.fn(async (): Promise<PrintedPage[]> => []),
      close: vi.fn(),
      ended: new Promise<StreamSessionError>((r) => { settle = r }),
      ...more,
    }
    return { doc, end: () => act(async () => settle(new StreamSessionError('revoked'))) }
  }
  type Session = ReturnType<typeof session>['doc']
  const platform: PresentPlatform = { hasActivation: () => true, requestFullscreen: () => new Promise(nothing), exitFullscreen: async () => {}, fullscreenElement: () => null, open: () => null }
  const at = (doc: Session, source: TextSource) => (
    <TextContext.Provider value={source}><RemoteDocView document={doc as unknown as RemoteOfficeDoc} title="2026" __presentPlatform={platform} /></TextContext.Provider>
  )
  type View = ReturnType<typeof render>
  const pages = (ui: View) => ui.container.querySelector('[data-officeview-root]')!
  const key = (ui: View, k: string) => fireEvent.keyDown(pages(ui), { key: k, ctrlKey: true })
  const status = (ui: View) => ui.container.querySelector('[role=status][data-officeview-notice]')!
  const press = (ui: View, what: string) => fireEvent.click(ui.container.querySelector(`[data-ov-${what}-button]`)!)
  afterEach(() => { cleanup(); vi.restoreAllMocks(); vi.useRealTimers() })

  it('a streamed deck shows only marked text', async () => {
    vi.spyOn(remoteShowLoader, 'load').mockRejectedValue(new Error('network'))
    const { doc, end } = session()
    const ui = render(at(doc, TAGGED))
    const clean = (state: string) => expect(unmarked(ui.container, OF_FILE), state).toEqual([])
    await waitFor(() => expect(ui.container.querySelectorAll('[data-a11y-layer] button')).toHaveLength(4))
    clean('at rest')
    fireEvent.click(ui.container.querySelector('[data-a11y-layer] button')!)
    await waitFor(() => expect(ui.getByText('Text of the file')).toBeTruthy())
    key(ui, 'f')
    fireEvent.change(ui.getByRole('searchbox'), { target: { value: 'x' } })
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).not.toBe(''))
    clean('a search')
    press(ui, 'print')
    clean('the print dialog')
    let progress: (done: number, total: number) => void = nothing, fail: (e: Error) => void = nothing
    doc.print.mockImplementation(((_range: unknown, o: { onProgress: typeof progress }) => { progress = o.onProgress; return new Promise((_, no) => { fail = no }) }) as never)
    fireEvent.click(ui.getByRole('dialog').querySelector('button:last-of-type')!)
    await waitFor(() => expect(doc.print).toHaveBeenCalled())
    act(() => progress(1, 2))
    expect(ui.queryByRole('dialog')).toBeNull()
    clean('a print under way')
    await act(async () => fail(new StreamSessionError('rate-limited')))
    expect(ui.getAllByRole('alert')).toHaveLength(1)
    press(ui, 'present')
    await waitFor(() => expect(ui.getAllByRole('alert')).toHaveLength(2))
    clean('a failed print and a failed show')
    await end()
    expect(ui.container.querySelector('[data-stream-error=revoked]')!.textContent).toBe(marked['stream.ended'])
    clean('the end of the session')
    cleanup()
    const off = render(at(session({ copy: false, textA11y: false }).doc, TAGGED))
    expect(status(off).textContent).toContain(marked['stream.textOff'])
    expect(unmarked(off.container, OF_FILE)).toEqual([])
  })
  it('marks its language on the interface, and none on the text and pictures of the file', async () => {
    const { doc } = session()
    const ui = render(at(doc, GERMAN))
    await waitFor(() => expect(ui.container.querySelectorAll('[data-a11y-layer] button')).toHaveLength(4))
    fireEvent.click(ui.container.querySelector('[data-a11y-layer] button')!)
    const paragraph = await ui.findByText('Text of the file')
    const langOf = (el: Element) => el.closest('[lang]')?.getAttribute('lang')
    expect([paragraph, ui.container.querySelector('canvas')!, status(ui), ui.getByRole('group', { name: 'Seite 1' })].map(langOf)).toEqual(['', undefined, 'de', 'de'])
    ui.rerender(at(doc, EN))
    expect(ui.container.querySelector('[lang]')).toBeNull()
  })
  it('a show stopped by its own memory limit is told in the language', async () => {
    const why = 'The slideshow workspace cannot hold the output surface'
    vi.spyOn(remoteShowLoader, 'load').mockResolvedValue({ runRemoteShow: async () => { throw new SlideShowError('load-failed', why) } } as never)
    const ui = render(at(session().doc, GERMAN))
    press(ui, 'present')
    expect((await ui.findByText(de['core.showNoMemory'])).getAttribute('lang')).toBe('de')
    expect(ui.queryByText(why)).toBeNull()
  })
  it('a streamed sheet\'s own notices are marked', async () => {
    const layout = {
      sheetId: '0', viewGen: 0, defaults: { rowPx: 20, colPx: 64 }, rows: [], cols: [], collapsedRows: [], collapsedCols: [], merges: [], filters: [], sort: null,
      filterSummary: [], authorHidden: false, counts: { visibleRows: 40, totalRows: 40 }, used: { r0: 0, c0: 0, r1: 39, c1: 9 },
    }
    const { doc, end } = session({ present: false }, {
      sheets: { list: [{ sheetId: '0', name: '2026' }], layout: async () => layout, tiles: () => new Promise(nothing) },
    })
    Object.assign(doc.manifest, {
      docRef: 'doc:i18n-sheet', kind: 'xlsx', sheetMode: 'tiles', sheets: [{ sheetId: '0', name: '2026' }],
      tiles: { px: 512, zoomSteps: [0.5, 1, 2], dprs: [1, 2], palettes: ['light', 'dark'], maxBatch: 64 },
    })
    const ui = render(at(doc, TAGGED))
    await waitFor(() => expect(ui.getByText(marked['stream.textOff'])).toBeTruthy(), { timeout: 20_000 })
    press(ui, 'print')
    expect(ui.getByRole('dialog', { name: marked['stream.printSheets'] })).toBeTruthy()
    expect(unmarked(ui.container.querySelector('[data-ov-remote-chrome]')!)).toEqual([])
    await end()
    const alert = ui.container.querySelector('[data-stream-error=revoked]')!
    expect([alert.textContent, alert.getAttribute('lang')]).toEqual([marked['stream.ended'], 'de'])
  }, 30_000)

  it('each copy, print and search failure has its own message', async () => {
    const no = (code: string, limit?: number) => new StreamSessionError(code as never, 'x', limit === undefined ? {} : { limit })
    const caps = { maxParagraphs: 20, maxSessionParagraphs: 60 }
    const lines = [
      [printFailure(no('print-too-large', 20)), 'stream.printLimit'],
      [printFailure(no('print-too-large')), 'controls.printTooLarge'],
      [printFailure(no('print-quota-exhausted', 20)), 'stream.printQuota'],
      [printFailure(no('rate-limited')), 'stream.busy'],
      [printFailure(new Error('boom')), 'controls.printFailed'],
      [copyFailure(no('copy-too-large', 20), caps), 'stream.copyLimit'],
      [copyFailure(no('copy-too-large', 20), null), 'stream.copyTooLarge'],
      [copyFailure(no('copy-quota-exhausted', 20), caps), 'stream.copyQuota'],
      [copyFailure(no('rate-limited'), caps), 'stream.busy'],
      [copyFailure(no('copy-timeout'), caps), 'stream.copySlow'],
      [copyFailure(new Error('boom'), caps), 'stream.copyFailed'],
      [a11yFailure(no('copy-quota-exhausted', 20)), 'stream.copyQuota'],
      [a11yFailure(new Error('boom')), 'stream.textFailed'],
    ] as const
    for (const [line, id] of lines) for (const table of [marked, de])
      expect(line(say(inLocale('en-US', table), english as never) as never), id).toBe(text(table, id))
    const { doc } = session(), ui = render(at(doc, GERMAN))
    key(ui, 'f')
    for (const [code, id] of [['rate-limited', 'searchBusy'], ['text-unavailable', 'searchOff'], ['closed', 'searchFailed']] as const) {
      doc.search.mockRejectedValueOnce(no(code))
      fireEvent.change(ui.getByRole('searchbox'), { target: { value: code } })
      await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe(de[`stream.${id}`]))
    }
    fireEvent.change(ui.getByRole('searchbox'), { target: { value: 'x'.repeat(300) } })
    await waitFor(() => expect(ui.getByTestId('officeview-search-status').textContent).toBe(de['stream.searchTooLong']))
  })
  it('Text unavailable. clears after a retry succeeds, in German', async () => {
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] })
    const { doc } = session()
    doc.manifest.notices = []
    for (const _ of LIST) doc.a11y.mockRejectedValueOnce(new StreamSessionError('policy-refused'))
    const ui = render(at(doc, GERMAN))
    await act(async () => {})
    expect(status(ui).textContent).toBe('Text nicht verfügbar.')
    await act(async () => { vi.advanceTimersByTime(A11Y_RETRY_MS) })
    expect(doc.a11y).toHaveBeenCalledTimes(4)
    expect(status(ui).textContent).toBe('')
  })
  it('a copy failure on screen changes with the language, and so does a print failure', async () => {
    const { doc } = session()
    doc.copy.mockRejectedValue(new StreamSessionError('copy-too-large', 'x', { limit: 20 }))
    doc.print.mockRejectedValue(new StreamSessionError('print-quota-exhausted', 'x', { limit: 20 }))
    const ui = render(at(doc, GERMAN))
    key(ui, 'a'); key(ui, 'c')
    press(ui, 'print')
    fireEvent.click(ui.getByRole('dialog').querySelector('button:last-of-type')!)
    const said = () => [status(ui).textContent, ui.queryByRole('alert')?.textContent]
    await waitFor(() => expect(said()).toEqual([text(de, 'stream.copyLimit'), text(de, 'stream.printQuota')]))
    ui.rerender(at(doc, inLocale('ja', ja)))
    expect(said()).toEqual([text(ja, 'stream.copyLimit'), text(ja, 'stream.printQuota')])
  })
})

describe('the macro source panel', () => {
  const TAGGED: TextSource = { ...MARKED, tag: 'de' }, OF_FILE = '[lang=""]'
  const panel = async (read: () => Promise<Uint8Array>, source: TextSource) => {
    const ui = show(<MacroPanel read={read as never} copy />, source)
    await act(async () => { fireEvent.click(ui.getByRole('button')) })
    return ui
  }
  const modules = (...list: [VbaModule['kind'], ...string[]][]) =>
    list.map(([kind, ...automatic], i): VbaModule => ({ name: `Name${i + 1}`, kind, text: code, automatic }))
  /** The panel over a project that holds these modules. */
  const holding = async (project: vba.Project, source: TextSource) => {
    vi.spyOn(vba, 'readProject').mockReturnValue(project)
    const ui = await panel(async () => new Uint8Array(), source)
    await waitFor(() => expect(ui.queryByText(/⟦(?:Loading|Reading) /)).toBeNull())
    return ui
  }
  afterEach(() => { cleanup(); vi.restoreAllMocks() })

  it('the macro panel shows only marked text, apart from names and source', async () => {
    const states: [string, () => Promise<ReturnType<typeof render>>][] = [
      ['macros.reading', () => panel(() => new Promise(nothing), TAGGED)],
      ['macros.failed', () => panel(async () => { throw new Error('boom') }, TAGGED)],
      ['macros.locked', () => panel(async () => fixture(''), TAGGED)],
      ['macros.none', () => holding({ protected: false, modules: [] }, TAGGED)],
      ['macros.module', () => holding({ protected: false, modules: modules(['standard', 'AutoOpen', 'Document_Open'], ['document']) }, TAGGED)],
    ]
    for (const [key, open] of states) {
      const ui = await open()
      await waitFor(() => expect(ui.container.textContent, key).toContain(marked[key as 'macros.none']))
      expect(unmarked(ui.container, OF_FILE), key).toEqual([])
      cleanup(); vi.restoreAllMocks()
    }
  })
  it('names each kind of module, and the procedures that would start alone', async () => {
    const all = modules(['standard', 'AutoOpen', 'Document_Open'], ['document'], ['class'], ['form'])
    const words = async (source: TextSource) => {
      const ui = await holding({ protected: false, modules: all }, source)
      const said = [...[...ui.container.querySelectorAll('option')].map((o) => o.textContent), ui.container.querySelector('section p')!.textContent]
      cleanup()
      return said
    }
    expect(await words(EN)).toEqual(['Name1 (standard)', 'Name2 (document)', 'Name3 (class)', 'Name4 (form)', 'Automatic procedure names (inactive): AutoOpen, Document_Open'])
    expect(await words(inLocale('de', de))).toEqual(['Name1 (Standardmodul)', 'Name2 (Dokumentmodul)', 'Name3 (Klassenmodul)', 'Name4 (Formular)', 'Automatische Prozedurnamen (inaktiv): AutoOpen und Document_Open'])
  })
  it('module names and source are marked as unknown language', async () => {
    const ui = await panel(async () => fixture(), inLocale('de', de))
    const source = await ui.findByRole('region', { name: 'VBA-Quellcode' })
    const langOf = (el: Element) => el.closest('[lang]')?.getAttribute('lang')
    expect(source.querySelector('pre')!.textContent).toBe(code)
    expect([source.querySelector('pre')!, source.querySelector('option')!, source, ui.getByRole('button', { name: 'Makros' })].map(langOf)).toEqual(['', '', 'de', 'de'])
    const find = ui.getByRole('searchbox', { name: 'In Modulen suchen' })
    fireEvent.change(find, { target: { value: 'workbook_open' } })
    fireEvent.click(ui.getByRole('button', { name: 'Nächster Treffer' }))
    expect(ui.getByRole('status').textContent).toBe('Book, Zeile 1')
    expect(langOf(source.querySelector('mark')!)).toBe('')
    cleanup()
    const plain = await panel(async () => fixture(), EN)
    await plain.findByRole('region', { name: 'VBA source' })
    expect(plain.container.querySelector('[lang]')).toBeNull()
  })
})
