import { cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import { useRef, type ReactElement } from 'react'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { PageCharts } from '../src/components/paged/PageCharts'
import { PagedStatus, type PagedKind } from '../src/components/paged/PagedStatus'
import { PagedToolbar, type PagedToolbarProps } from '../src/components/paged/PagedToolbar'
import { Spine } from '../src/components/paged/Spine'
import { showLoader } from '../src/components/present'
import { AppearanceMenu } from '../src/components/ui/appearance'
import { ExtensionTag, ViewOnly, type DocumentKind } from '../src/components/ui/chrome'
import { useTooltips } from '../src/components/ui/tooltip'
import { SearchBar, ZoomControls } from '../src/components/viewerControls'
import { english, marked } from '../src/debug/marked'
import { controls } from '../src/i18n/en/controls'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import enGB from '../src/i18n/locales/en-GB'
import ja from '../src/i18n/locales/ja'
import { TextContext } from '../src/i18n/react'
import { EN } from '../src/i18n/say'
import type { Fmt, TextSource, ViewerMessages } from '../src/i18n/types'
import type { Paintable } from '../src/render/paint'
import { ACCENTS } from '../src/styles/tokens'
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
  it('chart descriptions are marked English, and their list has the language', () => {
    const ui = show(<PageCharts pages={charts} kind="document" selectable />, GERMAN)
    expect(ui.getAllByRole('list').map((l) => [l.getAttribute('aria-label'), l.getAttribute('lang')]))
      .toEqual([['Diagramme auf Seite 2 (12)', 'de'], ['Diagramme auf Seite 3 (1)', 'de'], ['Diagramme auf Seite 4', 'de']])
    expect([...ui.container.querySelectorAll('li')].map((l) => l.getAttribute('lang'))).toEqual(['en', 'en', 'en', 'en'])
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
