import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import type { ReactElement } from 'react'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { FilterDropdown } from '../src/components/xlsx/FilterDropdown'
import { SortDialog } from '../src/components/xlsx/SortDialog'
import { marked } from '../src/debug/marked'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import { TextContext } from '../src/i18n/react'
import { EN } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import type { ColumnClassification } from '../src/xlsx/view/filter'
import { spoken as inLanguage } from './helpers/sheet-words'
import { unmarked } from './helpers/unmarked'
import { controlsFixture } from './helpers/xlsx-controls-fixture'

const DE: TextSource = { tag: 'de', table: de, f: fmt('de') }
const MARKED: TextSource = { tag: 'de', table: marked, f: fmt('de') }
/** What the file or the entry format decides. */
const NOT_OURS = '[lang=""], [placeholder="YYYY-MM-DD"]'

const NUMBER: ColumnClassification = { kind: 'number', hasNumeric: true }, DATE: ColumnClassification = { kind: 'date', hasNumeric: true }, TEXT: ColumnClassification = { kind: 'text', hasNumeric: true }
function open(kind: 'filter' | 'sort', source: TextSource, classification = NUMBER, more: Record<string, unknown> = {}, count = 8, table = false) {
  const fixture = controlsFixture(count, classification, table), notice = vi.fn(), props = { owner: fixture.snapshot.owner, client: fixture.client, applied: null, onClose: vi.fn(), onNotice: notice, onApplied: vi.fn(), ...more }
  const view: ReactElement = kind === 'filter' ? <FilterDropdown {...props} col={0} /> : <SortDialog {...props} />
  const at = (s: TextSource) => <TextContext.Provider value={s}>{view}</TextContext.Provider>
  const ui = render(at(source)), $ = (selector: string) => ui.container.querySelector<HTMLElement>(selector)!
  return { ui, $, notice, fixture, all: (selector: string) => [...ui.container.querySelectorAll<HTMLElement>(selector)], to: (s: TextSource) => ui.rerender(at(s)) }
}
const listed = (o: ReturnType<typeof open>) => waitFor(() => { expect(o.$('[data-value-ordinal]')).toBeTruthy(); expect(o.$('[role=progressbar]')).toBeNull() })
const ranged = (o: ReturnType<typeof open>) => waitFor(() => expect(o.$('[data-sort-level] input')).toBeTruthy())
const pick = (select: HTMLElement, value: string) => fireEvent.change(select, { target: { value } })
const options = (select: HTMLElement) => [...select.querySelectorAll('option')]
/** Every name, hint and text of a popup, in order. */
const words = (root: Element) => {
  const out: string[] = []
  const visit = (el: Element) => {
    for (const name of ['aria-label', 'title', 'placeholder']) { const v = el.getAttribute(name); if (v) out.push(`${name}=${v}`) }
    let run = ''
    for (const node of el.childNodes) { if (node.nodeType === 3) run += node.nodeValue; else if (node.nodeType === 1) { if (run) out.push(run); run = ''; visit(node as Element) } }
    if (run) out.push(run)
  }
  visit(root)
  return out
}
afterEach(() => { cleanup(); vi.restoreAllMocks() })

describe('the filter list and the sort dialog', () => {
  it('nothing in the filter list is left in English', async () => {
    const o = open('filter', MARKED, NUMBER, { applied: { range: { r0: 0, r1: 4, c0: 0, c1: 9, headerRows: 1, totalsRows: 0 }, columns: new Map() } })
    expect(unmarked(o.ui.container, NOT_OURS)).toEqual([])
    await listed(o)
    expect(unmarked(o.ui.container, NOT_OURS)).toEqual([])
    fireEvent.change(o.$('input:not([type=checkbox])'), { target: { value: '1' } })
    await listed(o)
    expect(unmarked(o.ui.container, NOT_OURS)).toEqual([])
  })

  it.each([['number', NUMBER], ['date', DATE], ['text', TEXT]] as const)('nothing in the conditions of a %s column is left in English', async (_, classification) => {
    const o = open('filter', MARKED, classification)
    await listed(o)
    pick(o.$('select'), 'custom')
    fireEvent.click(o.all('input[type=checkbox]').at(-1)!)
    expect(o.all('fieldset')).toHaveLength(2)
    const field = () => o.$('fieldset')
    for (const kind of options(field().querySelector('select')!).map((x) => x.value)) {
      pick(field().querySelector('select')!, kind)
      for (const choice of options(field().querySelectorAll('select')[1]!)) {
        expect(choice.textContent).toMatch(/^⟦.*⟧$/)
        pick(field().querySelectorAll('select')[1]!, choice.value)
        expect(unmarked(o.ui.container, NOT_OURS)).toEqual([])
      }
    }
  })

  it('nothing in the sort dialog is left in English', async () => {
    for (const table of [false, true]) {
      const o = open('sort', MARKED, NUMBER, {}, 8, table)
      expect(unmarked(o.ui.container, NOT_OURS)).toEqual([])
      await ranged(o)
      fireEvent.click(o.$('[data-add-level]'))
      fireEvent.change(o.$('[data-sort-level] input'), { target: { value: 'ZZ' } })
      expect(o.$('[role=alert]')).toBeTruthy()
      expect(unmarked(o.ui.container, NOT_OURS)).toEqual([])
      cleanup()
    }
  })

  it('a language change keeps the search, the page, the ticks and the focus of an open list', async () => {
    const o = open('filter', EN, TEXT, {}, 1000)
    await listed(o)
    const box = o.$('input:not([type=checkbox])') as HTMLInputElement
    fireEvent.change(box, { target: { value: 'e' } })
    await listed(o)
    fireEvent.click(o.all('[data-value-ordinal] input')[0]!)
    await listed(o)
    box.focus()
    const state = () => ({ search: box.value, rows: o.all('[data-value-ordinal]').map((row) => [row.dataset.valueOrdinal, row.querySelector('input')!.checked]) })
    const before = state(), reads = vi.spyOn(o.fixture.client, 'values')
    o.to(DE)
    expect(o.$('button[type=submit]').textContent).toBe(de['sheet.ok'])
    expect(o.ui.container.textContent).toContain(de['sheet.selectAllValues'])
    expect(state()).toEqual(before)
    expect(before.rows.some(([, on]) => !on)).toBe(true)
    expect(document.activeElement).toBe(box)
    expect(o.$('[role=progressbar]')).toBeNull()
    expect(reads).not.toHaveBeenCalled()
  })

  it('a language change keeps the levels and the focus of an open sort dialog', async () => {
    const o = open('sort', EN)
    await ranged(o)
    fireEvent.click(o.$('[data-add-level]'))
    pick(o.$('[data-sort-level] select'), 'desc')
    const inputs = o.all('[data-sort-level] input') as HTMLInputElement[]
    fireEvent.change(inputs[1]!, { target: { value: 'D' } })
    inputs[1]!.focus()
    o.to(DE)
    expect(o.$('h2').textContent).toBe(de['sheet.sort'])
    expect(o.all('[data-sort-level] input')).toEqual(inputs)
    expect(inputs.map((i) => i.value)).toEqual(['A', 'D'])
    expect(o.all('[data-sort-level] select').map((s) => (s as HTMLSelectElement).value)).toEqual(['desc', 'asc'])
    expect(document.activeElement).toBe(inputs[1])
  })

  it('a sort in progress is worded again when the language changes', async () => {
    const o = open('sort', EN)
    await ranged(o)
    vi.spyOn(o.fixture.client, 'sort').mockImplementation((_owner, _spec, _signal, progress) => { progress?.({ completed: 1200, total: 5000, step: 'sorting' }); return new Promise(() => {}) })
    fireEvent.submit(o.$('form'))
    await waitFor(() => expect(o.$('[role=progressbar]').textContent).toBe('Sorting view: 1200 / 5000'))
    o.to(DE)
    expect(o.$('[role=progressbar]').textContent).toBe('Ansicht wird sortiert: 1.200 / 5.000')
    expect(o.$('[role=progressbar]').getAttribute('aria-label')).toBe('Ansicht wird sortiert: 1.200 / 5.000')
  })

  it('a bad date, number and wildcard each show a German sentence', async () => {
    const cases: [ColumnClassification, string, string, string][] = [
      [DATE, '2026', 'Enter a calendar date as YYYY-MM-DD.', 'sheet.badDate'], [NUMBER, 'abc', 'Enter a finite number.', 'sheet.badNumber'], [TEXT, 'a~', '', 'sheet.badWildcard'],
    ]
    for (const [classification, typed, english, key] of cases) {
      const o = open('filter', EN, classification)
      await listed(o)
      pick(o.$('select'), 'custom')
      if (classification === TEXT) fireEvent.click(o.$('fieldset input[type=checkbox]'))
      fireEvent.change(o.$('fieldset input:not([type=checkbox])'), { target: { value: typed } })
      if (english) expect(o.$('[role=alert]').textContent).toBe(english)
      else expect(o.$('[role=alert]').textContent).toMatch(/ildcard/)
      o.to(DE)
      expect(o.$('[role=alert]').textContent).toBe((de as unknown as Record<string, () => string>)[key]!())
      cleanup()
    }
  })

  it('values in the list and a column title from the file have no language', async () => {
    const o = open('filter', DE, NUMBER, { headerText: () => 'Umsatz' })
    await listed(o)
    const rows = o.all('[data-value-ordinal] > span'), plain = rows.filter((r) => !/Fehler/.test(r.textContent!))
    expect(plain.length).toBeGreaterThan(2)
    for (const row of plain) expect(row.getAttribute('lang')).toBe('')
    expect(rows.filter((r) => /Fehler/.test(r.textContent!)).map((r) => [r.textContent, r.hasAttribute('lang')])).toEqual([['#N/A (Fehler)', false]])
    expect([o.$('h2').textContent, o.$('h2').getAttribute('lang')]).toEqual(['Umsatz', ''])
    expect(o.$('[data-officeview-ui=filter-dropdown]').getAttribute('lang')).toBe('de')
  })

  it('a refusal and a result are announced in the reader\'s language', async () => {
    const o = open('sort', DE)
    await ranged(o)
    const sort = vi.spyOn(o.fixture.client, 'sort').mockResolvedValueOnce({ kind: 'refused', refusal: { reason: 'merge', range: { r0: 0, r1: 1, c0: 0, c1: 0 } } as never })
    await act(async () => { fireEvent.submit(o.$('form')) })
    await waitFor(() => expect(o.$('[role=alert]')?.textContent).toBe((de['sheet.hasMerged'] as unknown as () => string)()))
    expect(inLanguage(EN, o.notice.mock.lastCall![0])).toBe('Operation refused: merge.')
    expect(inLanguage(DE, o.notice.mock.lastCall![0])).toBe(o.$('[role=alert]').textContent)
    sort.mockRestore()
    await act(async () => { fireEvent.submit(o.$('form')) })
    await waitFor(() => expect(inLanguage(DE, o.notice.mock.lastCall![0])).toBe(de['sheet.sorted']))
  })
})

describe('without a locale', () => {
  // Recorded before the popups could be translated.
  it('the popups read as before', async () => {
    const seen: Record<string, string[]> = {}
    let o = open('filter', EN, NUMBER)
    await listed(o)
    seen.values = words(o.ui.container)
    cleanup()
    for (const [name, classification] of [['number', NUMBER], ['date', DATE], ['text', TEXT]] as const) {
      o = open('filter', EN, classification)
      await listed(o)
      pick(o.$('select'), 'custom')
      if (name === 'number') fireEvent.click(o.all('input[type=checkbox]').at(-1)!)
      if (name === 'date') pick(o.$('fieldset select'), 'datePreset')
      seen[name] = words(o.ui.container).slice(words(o.ui.container).indexOf('aria-label=Filter method'))
      expect(o.all('[lang]')).toEqual([])
      cleanup()
    }
    o = open('sort', EN, NUMBER, {}, 8, true)
    await ranged(o)
    seen.sort = words(o.ui.container)
    expect(o.all('[lang]')).toEqual([])
    expect(seen).toMatchInlineSnapshot(`
      {
        "date": [
          "aria-label=Filter method",
          "Values and blanks",
          "Date filters",
          "Condition 1",
          "Type",
          "aria-label=Condition 1 type",
          "Calendar date",
          "Date preset",
          "Number",
          "Period",
          "aria-label=Condition 1 preset",
          "today",
          "yesterday",
          "tomorrow",
          "thisWeek",
          "thisMonth",
          "thisYear",
          "aria-label=Use two conditions",
          "Use two conditions",
          "Calendar dates in UTC; periods include times and resolve at apply time.",
          "today: 2026-10-11 through 2026-10-11 (UTC); re-resolved when applied.",
          "Cancel",
          "OK",
        ],
        "number": [
          "aria-label=Filter method",
          "Values and blanks",
          "Number filters",
          "Condition 1",
          "Type",
          "aria-label=Condition 1 type",
          "Number",
          "Operator",
          "aria-label=Condition 1 operator",
          "Equals",
          "Does not equal",
          "Greater than",
          "Greater than or equal",
          "Less than",
          "Less than or equal",
          "Between (inclusive)",
          "Value",
          "aria-label=Condition 1 first",
          "aria-label=Use two conditions",
          "Use two conditions",
          "Combine",
          "aria-label=Combine conditions",
          "All (AND)",
          "Either (OR)",
          "Condition 2",
          "Type",
          "aria-label=Condition 2 type",
          "Number",
          "Operator",
          "aria-label=Condition 2 operator",
          "Equals",
          "Does not equal",
          "Greater than",
          "Greater than or equal",
          "Less than",
          "Less than or equal",
          "Between (inclusive)",
          "Value",
          "aria-label=Condition 2 first",
          "Enter a finite number.",
          "Cancel",
          "OK",
        ],
        "sort": [
          "aria-label=Sort worksheet",
          "Sort worksheet",
          "View-only sort; formulas unchanged.",
          "Level 1",
          "aria-label=Column level 1",
          "title=Column letter",
          "placeholder=Column",
          "aria-label=Direction level 1",
          "title=Direction",
          "Ascending",
          "Descending",
          "aria-label=Move level 1 up",
          "title=Move up",
          "aria-label=Move level 1 down",
          "title=Move down",
          "aria-label=Remove level 1",
          "title=Remove level",
          "Add level",
          "aria-label=Case sensitive",
          "Case sensitive",
          "aria-label=Range has a header row",
          "Range has a header row",
          "Table metadata protects 0 header row(s) and 0 totals row(s).",
          "Cancel",
          "OK",
        ],
        "text": [
          "aria-label=Filter method",
          "Values and blanks",
          "Text / mixed filters",
          "Condition 1",
          "Type",
          "aria-label=Condition 1 type",
          "Text",
          "Number",
          "Operator",
          "aria-label=Condition 1 operator",
          "Equals",
          "Does not equal",
          "Begins with",
          "Ends with",
          "Contains",
          "Does not contain",
          "Value",
          "aria-label=Condition 1 first",
          "Use * / ? wildcards (~ escapes)",
          "aria-label=Use two conditions",
          "Use two conditions",
          "Cancel",
          "OK",
        ],
        "values": [
          "aria-label=Filter column A",
          "Column A",
          "aria-label=Close",
          "Sort ascending",
          "Sort descending",
          "Clear column",
          "Clear all filters",
          "Filter method",
          "aria-label=Filter method",
          "Values and blanks",
          "Number filters",
          "aria-label=Search all values",
          "placeholder=Search values",
          "Search with wildcards",
          "Select All",
          "Deselect All",
          "aria-label=-4",
          "title=-4",
          "-4",
          "aria-label=Inspect value 1",
          "aria-label=#N/A (error)",
          "title=#N/A (error)",
          "#N/A (error)",
          "aria-label=Inspect value 2",
          "aria-label=-1",
          "title=-1",
          "-1",
          "aria-label=Inspect value 3",
          "aria-label=0",
          "title=0",
          "0",
          "aria-label=Inspect value 4",
          "aria-label=1",
          "title=1",
          "1",
          "aria-label=Inspect value 5",
          "aria-label=2",
          "title=2",
          "2",
          "aria-label=Inspect value 6",
          "aria-label=3",
          "title=3",
          "3",
          "aria-label=Inspect value 7",
          "aria-label=(Blanks)",
          "(Blanks)",
          "Previous values",
          "Next values",
          "7 selected",
          "Cancel",
          "OK",
        ],
      }
    `)
  })
})
