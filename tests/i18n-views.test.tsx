import { cleanup, fireEvent, render } from '@testing-library/react'
import { useRef, type ReactElement } from 'react'
import { afterEach, describe, expect, it, vi } from 'vitest'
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
  it('a file extension is the file\'s own, and has no language', () => {
    const { container } = show(<><ExtensionTag name="Report.docx" kind="document" /><ExtensionTag kind="document" /></>, inLocale('de', de))
    expect([...container.children].map((el) => [el.textContent, el.getAttribute('lang')])).toEqual([['.docx', null], [de['controls.kindDocument'], 'de']])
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
