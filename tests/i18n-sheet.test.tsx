import { act, cleanup, fireEvent, render, waitFor, type RenderResult } from '@testing-library/react'
import type { ReactElement } from 'react'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import RemoteSheetView from '../src/components/remote/RemoteSheetView'
import { GridHeaders, columnRuleDescription } from '../src/components/xlsx/GridHeaders'
import { GridSemantics, gridNavigationTransition } from '../src/components/xlsx/GridSemantics'
import { SheetNavigator } from '../src/components/xlsx/SheetNavigator'
import { SheetTabs } from '../src/components/xlsx/SheetTabs'
import InteractiveSheetDoc, { statusQueryNotice } from '../src/components/xlsx/InteractiveSheetDoc'
import { PIVOT_APPLIED, pivotNotice } from '../src/components/xlsx/pivot/PivotButtonLayer'
import { cfText, errorNotice, failureNotice, impossibleSizeNotice, keptSizeNotice, mayWrap, messageNotice, noticeText, plain, refusalNotice, selectionNotice, sizedNotice, type SheetNotice } from '../src/components/xlsx/sheetWords'
import { StreamWorkbook, streamShellDoc } from '../src/components/xlsx/streamWorkbook'
import { ViewerStatus } from '../src/components/xlsx/ViewerStatus'
import { marked } from '../src/debug/marked'
import { sheet } from '../src/i18n/en/sheet'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import ja from '../src/i18n/locales/ja'
import { TextContext } from '../src/i18n/react'
import { EN, say } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { StreamSessionError } from '../src/stream/remote/errors'
import type { RemoteOfficeDoc, RemoteSheetOps, RemoteSheets } from '../src/stream/remote/remote-doc'
import type { StreamSheetLayout } from '../src/stream/sheet-wire'
import type { CellRead, ColumnRule } from '../src/xlsx/view/contracts'
import { selectCell, selectHeader } from '../src/xlsx/view/selection'
import type { XlsxDocument } from '../src/xlsx/types'
import { unmarked } from './helpers/unmarked'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from './helpers/viewer-timing'
import { workbookOf } from './helpers/xlsx-find'
import { gridFixture } from './helpers/xlsx-grid-fixture'

const DE: TextSource = { tag: 'de', table: de, f: fmt('de') }
const JA: TextSource = { tag: 'ja', table: ja, f: fmt('ja') }
const MARKED: TextSource = { tag: 'de', table: marked, f: fmt('de') }
const within = (source: TextSource, ui: ReactElement) => <TextContext.Provider value={source}>{ui}</TextContext.Provider>
const status = (ui: RenderResult) => ui.container.querySelector('[data-officeview-ui="viewer-status"]')?.textContent ?? ''
const settle = () => act(async () => { await new Promise((r) => setTimeout(r, 5)) })
const book = (): XlsxDocument => workbookOf([{ sheetId: 'A', cells: [{ row: 0, col: 0, value: 'Name' }, { row: 1, col: 0, value: 'beta' }, { row: 0, col: 1, value: 'x' }] }])

/** A mounted viewer whose language can be switched. */
async function mount(source: TextSource, view: ReactElement) {
  const ui = render(within(source, view))
  await waitFor(() => expect(ui.container.querySelectorAll('[role=gridcell]').length).toBeGreaterThan(0), FIRST_PAINT_WAIT)
  await settle()
  return { ui, to: (next: TextSource) => { ui.rerender(within(next, view)) } }
}
const select = (ui: RenderResult) => {
  const grid = ui.container.querySelector('[role=grid]') as HTMLElement
  act(() => grid.focus())
  fireEvent.keyDown(grid, { key: 'Home', ctrlKey: true })
  return grid
}
const wider = (grid: HTMLElement) => act(async () => { fireEvent.keyDown(grid, { key: 'ArrowRight', altKey: true, shiftKey: true }) })
const taller = (grid: HTMLElement) => act(async () => { fireEvent.keyDown(grid, { key: 'ArrowDown', altKey: true, shiftKey: true }) })

const wire = (sheetId: string) => ({
  sheetId, viewGen: 0, defaults: { rowPx: 20, colPx: 64 }, rows: [], cols: [], collapsedRows: [], collapsedCols: [],
  merges: [], filters: [], sort: null, filterSummary: [], authorHidden: false, counts: { visibleRows: 40, totalRows: 40 }, used: { r0: 0, c0: 0, r1: 39, c1: 9 },
}) as unknown as StreamSheetLayout
function streamed(ops: Partial<RemoteSheetOps>) {
  const view = { find: vi.fn(async () => ({ hits: [], total: 0, truncated: false })), copy: vi.fn(async () => 'a'), a11y: vi.fn(async () => []), fit: vi.fn(async () => 120), resize: vi.fn(), ...ops } as unknown as RemoteSheetOps
  return { list: [{ sheetId: '0', name: 'First' }], layout: async (id: string) => wire(id), view,
    tiles: (_r: unknown, _t: unknown, signal?: AbortSignal) => new Promise((r) => signal?.addEventListener('abort', () => r({ refused: [], cancelled: true }), { once: true })) } as unknown as RemoteSheets
}
const streamView = (ops: Partial<RemoteSheetOps>) => { const sheets = streamed(ops); return <InteractiveSheetDoc doc={streamShellDoc(sheets.list)} source={new StreamWorkbook(sheets, 'ref')} allowCopy={false} /> }
const remoteView = (ops: Partial<RemoteSheetOps>) => {
  const sheets = streamed(ops)
  const manifest = {
    v: 1, docRef: 'ref', name: 'book.xlsx', kind: 'xlsx', units: { count: 1, list: [{ w: 300, h: 200 }] },
    can: { search: true, copy: true, print: false, textA11y: false, present: false, notes: false, links: false },
    caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } }, recorder: { scalesBuckets: [1, 2] }, notices: [],
    sheetMode: 'tiles', sheets: sheets.list, sheetView: 1, tiles: { px: 512, zoomSteps: [0.5, 1, 2], dprs: [1, 2], palettes: ['light', 'dark'], maxBatch: 64 },
  }
  const doc = { kind: 'remote', manifest, sheets, onManifestChange: () => () => {}, units: async () => [{ widthPx: 300, heightPx: 200 }], paint: async () => {}, ended: new Promise(() => {}) } as unknown as RemoteOfficeDoc
  return <RemoteSheetView document={doc} />
}

const clipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard'), execCommand = Object.getOwnPropertyDescriptor(document, 'execCommand'), media = window.matchMedia
beforeEach(() => {
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: async () => { throw new Error('blocked') } } })
  Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false })
})
afterEach(() => {
  cleanup(); vi.restoreAllMocks(); window.matchMedia = media
  for (const [target, key, was] of [[navigator, 'clipboard', clipboard], [document, 'execCommand', execCommand]] as const) {
    if (was) Object.defineProperty(target, key, was); else Reflect.deleteProperty(target, key)
  }
})

describe('notices on screen', FIRST_PAINT_TEST, () => {
  it('a refused resize on screen follows a language change', async () => {
    const { ui, to } = await mount(EN, streamView({ resize: vi.fn().mockRejectedValue(new StreamSessionError('view-state-limit')) }))
    await wider(select(ui))
    await waitFor(() => expect(status(ui)).toContain('Column A was not resized: this sheet already has the maximum number of resized columns. Reset sizes to start over.'))
    to(DE)
    expect(status(ui)).toContain('Spalte A')
    expect(status(ui)).not.toContain('was not resized')
    to(EN)
    expect(status(ui)).toContain('Column A was not resized')
  })

  it('a failed copy on screen follows a language change', async () => {
    const { ui, to } = await mount(EN, <InteractiveSheetDoc doc={book()} />)
    select(ui)
    await act(async () => { fireEvent.click(ui.getByRole('button', { name: 'Copy selection' })) })
    await waitFor(() => expect(status(ui)).toContain('Copy failed. Try copying again.'))
    to(DE)
    expect(status(ui)).toContain(de['sheet.copyFailed'])
    expect(status(ui)).not.toContain('Copy failed')
  })

  it('a failed copy of a streamed sheet follows a language change', async () => {
    const { ui, to } = await mount(EN, remoteView({ copy: vi.fn().mockRejectedValue(new StreamSessionError('rate-limited')) }))
    select(ui)
    await act(async () => { fireEvent.click(ui.getByRole('button', { name: 'Copy selection' })) })
    await waitFor(() => expect(status(ui)).toMatch(/Try again/))
    const english = status(ui)
    to(DE)
    const german = status(ui)
    expect(german).not.toMatch(/Try again|Too many/)
    expect(german).toMatch(/erneut/)
    to(EN)
    expect(status(ui)).toBe(english)
  })

  it('the same notice is announced once when the language changes back and forth', async () => {
    const { ui, to } = await mount(EN, <InteractiveSheetDoc doc={book()} />)
    await wider(select(ui))
    await waitFor(() => expect(status(ui)).toContain('Column A width'))
    const live = ui.container.querySelector('[data-officeview-ui="viewer-status"]')!
    const texts: string[] = []
    const watch = new MutationObserver(() => { if (texts.at(-1) !== live.textContent) texts.push(live.textContent ?? '') })
    watch.observe(live, { childList: true, characterData: true, subtree: true })
    for (const next of [DE, EN]) { to(next); await settle() }
    watch.disconnect()
    expect(texts).toHaveLength(2)
    expect(texts[0]).toContain('Breite')
    expect(texts[1]).toContain('Column A width')
    expect(ui.container.querySelector('[data-officeview-ui="viewer-status"]')).toBe(live)
  })

  it('zoom, copy and print in a narrow pane are in German', async () => {
    window.matchMedia = ((query: string) => ({ matches: query.includes('pointer: coarse'), media: query, onchange: null, addEventListener() {}, removeEventListener() {}, addListener() {}, removeListener() {}, dispatchEvent: () => false })) as never
    const { ui } = await mount(DE, <InteractiveSheetDoc doc={book()} />)
    const toolbar = ui.container.querySelector('[data-officeview-ui=sheet-toolbar]')!
    expect(toolbar.getAttribute('lang')).toBe('de')
    for (const key of ['sheet.copySelection', 'controls.print'] as const) expect(toolbar.textContent).toContain(de[key])
    const zoom = ui.getByTestId('officeview-zoom-controls')
    expect(zoom.getAttribute('aria-label')).toBe(de['controls.zoom'])
    expect([...zoom.querySelectorAll('button')].map((b) => b.getAttribute('aria-label'))).toEqual([de['controls.zoomOut'], de['controls.zoomReset'], de['controls.zoomIn']])
    expect(zoom.textContent).toBe(DE.f.percent(1))
    fireEvent.click(ui.getByRole('button', { name: de['sheet.moreActions'] as string }))
    const menu = ui.getByRole('menu')
    for (const key of ['sheet.addresses', 'sheet.displayed', 'sheet.original', 'sheet.resetSizes'] as const) expect(menu.textContent).toContain(de[key])
  })

  it('the search bar\'s note, count label and failure are in German and follow a language change', async () => {
    const find = vi.fn().mockRejectedValueOnce(new StreamSessionError('rate-limited')).mockResolvedValue({ hits: [{ sheetIndex: 0, row: 2, col: 1 }], total: 1, truncated: true })
    const { ui, to } = await mount(DE, streamView({ find }))
    const box = ui.getByRole('searchbox'), bar = () => ui.getByTestId('officeview-search-status').textContent
    fireEvent.change(box, { target: { value: 'x' } })
    await waitFor(() => expect(bar()).toBe('Suche beendet: Zu viele Anforderungen. Versuchen Sie es in Kürze erneut.'), { timeout: 5000 })
    to(EN)
    expect(bar()).toBe('search stopped: Too many requests. Try again shortly.')
    to(DE)
    fireEvent.change(box, { target: { value: 'xy' } })
    await waitFor(() => expect(status(ui)).toContain('Die ersten 5.000 Treffer werden angezeigt.'), { timeout: 5000 })
    expect(bar()).toMatch(/^1 von 1/)
    to(EN)
    expect(status(ui)).toContain('Showing the first 5,000 matches.')
  })

  it('load, saved-values and font notices are in German', async () => {
    const doc = book()
    doc.valuePolicy = 'cached'
    doc.diagnostics = [
      { kind: 'large-source', feature: 'cached-value-policy', message: 'Showing saved values; formulas are not recalculated' },
      { kind: 'x', feature: 'possibly-damaged', message: 'Some notice of the loader' },
      { kind: 'x', feature: 'large-file-compatibility', message: 'Showing saved values — 7 formulas not recalculated (file too large)', text: { id: 'errors.savedValues', args: { n: 7 } } },
    ]
    const { ui, to } = await mount(DE, <InteractiveSheetDoc doc={doc} />)
    const shown = () => ui.container.textContent!
    await waitFor(() => expect(shown()).toContain(de['sheet.savedValues']))
    expect(shown()).toContain(DE.f.num(7))
    expect(shown()).not.toContain('Showing saved values')
    expect(shown()).toContain('(Some notice of the loader)')
    to(EN)
    expect(shown()).toContain('Showing saved values; formulas are not recalculated')
    expect(shown()).toContain('Showing saved values — 7 formulas not recalculated (file too large)')
    expect(shown()).toContain('Some notice of the loader')
    expect(shown()).not.toContain('(Some notice of the loader)')
  })
})

describe('the status line', () => {
  const records = { visible: 1234, total: 5000, completeness: 'complete' as const }
  const line = (source: TextSource, el: ReactElement) => { const ui = render(within(source, el)); const text = ui.getByRole('status').textContent; cleanup(); return text }

  it('a query timeout leads the line and is not repeated, in German', () => {
    const timeout = 'Query timed out after 120 seconds. Retry or choose a smaller range.'
    const first = statusQueryNotice({ queryNotice: timeout, queryNoticeLevel: 'warning' }, undefined)
    expect(first.warnings.map((n) => [n.id, n.line(say(DE, sheet))])).toEqual([['sheet.timeout', (de['sheet.timeout'] as unknown as () => string)()]])
    expect(first.announcement).toBeNull()
    expect(first.warnings[0]!.line(say(EN, sheet))).toBe(timeout)
    expect(statusQueryNotice({ queryNotice: timeout, queryNoticeLevel: 'warning' }, 'sheet.timeout')).toEqual({ warnings: [], announcement: null })
    expect(line(DE, <ViewerStatus records={records} countMode="body" warnings={first.warnings.map((n) => n.line(say(DE, sheet)))} />)).toMatch(/^Die Abfrage wurde nach 120 Sekunden abgebrochen/)
  })

  it('lets a refusal or a failure wrap, and keeps everything else on one line', () => {
    const style = { whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis', height: 24 } as const
    const shape = (notice: SheetNotice) => {
      const ui = render(within(DE, <ViewerStatus records={records} style={style} announcement={noticeText(notice, say(DE, sheet))} wrap={mayWrap(notice)} />))
      const { whiteSpace, height, minHeight } = ui.getByRole('status').style
      cleanup()
      return [whiteSpace, height, minHeight]
    }
    const at = { column: true, name: 'B' }
    for (const notice of [keptSizeNotice(at, 'fitMemory'), impossibleSizeNotice(at, 0), messageNotice('Copy is too large. Select a smaller range.', 'resource-limit'), errorNotice(undefined, 'sheet.copyRetry'),
      plain('sheet.copyFailed'), refusalNotice({ reason: 'merge', range: { r0: 0, r1: 1, c0: 0, c1: 1 } }), failureNotice({ kind: 'incomplete' } as never)]) expect(shape(notice), notice.id).toEqual(['normal', 'auto', '24px'])
    for (const notice of [selectionNotice({ kind: 'active', at: { cell: 'B2' } }, 'x'.repeat(200)), sizedNotice(at, 80, { min: 8, max: 400 }, false), plain('sheet.copied'), plain('sheet.sorted'), plain('sheet.sizesReset'), plain('sheet.filterApplied'), plain('sheet.filterReplaced'), plain('sheet.filterSame'), plain('sheet.filterSameReplaced'), plain('sheet.filterCleared'), plain('sheet.filterClearedSaved'),
      failureNotice({ kind: 'cancelled' } as never)]) expect(shape(notice), notice.id).toEqual(['nowrap', '24px', ''])
    expect(shape(pivotNotice(PIVOT_APPLIED))).toEqual(['nowrap', '24px', ''])
  })

  it('says a timeout once when a sort is refused for it', () => {
    const queryNotice = 'Query timed out after 120 seconds. Retry or choose a smaller range.'
    const refused = refusalNotice({ reason: 'resource-limit', message: queryNotice })
    expect(statusQueryNotice({ queryNotice, queryNoticeLevel: 'warning' }, refused.id)).toEqual({ warnings: [], announcement: null })
    expect(refused.line(say(EN, sheet))).toBe(`Operation refused: ${queryNotice}`)
  })

  it('a selected cell keeps its value and rewords its format', () => {
    const notice = selectionNotice({ kind: 'active', at: { cell: 'B2' } }, (t) => `5; ${cfText(t, { kind: 'visual', bar: 72 } as never)}`)
    expect(notice.line(say(DE, sheet))).toContain('Datenbalken')
    expect(notice.line(say(JA, sheet))).toContain('データ バー')
    expect(notice.line(say(JA, sheet))).not.toContain('Datenbalken')
  })

  it('counts records as each language writes them', () => {
    const cases: [ReactElement, string, string][] = [
      [<ViewerStatus records={records} />, '1234 of 5000 records', '1.234 von 5.000 Zeilen'],
      [<ViewerStatus records={records} countMode="body" />, 'Visible body 1234 / complete body 5000', '1.234 von insgesamt 5.000 Zeilen sichtbar'],
      [<ViewerStatus records={{ ...records, completeness: 'loading' }} countMode="body" />, 'Visible body 1234 / body 5000 (loading)', '1.234 von bisher 5.000 Zeilen sichtbar (wird geladen)'],
      [<ViewerStatus records={{ ...records, completeness: 'incomplete' }} countMode="body" />, 'Visible body 1234 / body 5000 (incomplete)', '1.234 von bisher 5.000 Zeilen sichtbar (unvollständig)'],
      [<ViewerStatus records={{ visible: 3, total: 2 }} />, 'Record counts unavailable', 'Zeilenanzahl nicht verfügbar'],
    ]
    for (const [el, en, german] of cases) expect([line(EN, el), line(DE, el)]).toEqual([en, german])
  })

  it('reads a hidden cell in the language, with its value as it is', async () => {
    const stamp = { docId: 'd', sheetId: 's', valueGen: 1 }
    const reads: [CellRead, string, string][] = [
      [{ kind: 'cell', cell: { id: 0, row: 0, col: 0, styleIndex: 0, value: 'Gewinn', formula: 'A2' } } as CellRead, 'Value Gewinn; formula A2', 'Wert Gewinn; Formel A2'],
      [{ kind: 'cell', cell: { id: 0, row: 0, col: 0, styleIndex: 0, value: 'Gewinn' } } as CellRead, 'Value Gewinn', 'Wert Gewinn'],
      [{ kind: 'blank' }, 'Blank cell', 'Leere Zelle'],
    ]
    for (const [read, en, german] of reads) for (const why of ['filter-hidden', 'authored-hidden'] as const) {
      const el = <ViewerStatus records={records} inspection={{ target: { row: 0, col: 0 }, hiddenReason: why, source: { stamp, readCell: async () => read } }} />
      const ui = render(within(EN, el))
      await waitFor(() => expect(ui.getByRole('status').textContent).toBe(`1234 of 5000 records — Original cell A1; ${why === 'filter-hidden' ? 'hidden by filter' : 'authored hidden'}; read-only. ${en}`))
      ui.rerender(within(DE, el))
      expect(ui.getByRole('status').textContent).toContain(why === 'filter-hidden' ? 'durch den Filter ausgeblendet' : 'vom Autor ausgeblendet')
      expect(ui.getByRole('status').textContent).toContain(german)
      cleanup()
    }
  })

  it('a pivot notice, still a string, is announced as today', () => {
    expect(line(JA, <ViewerStatus records={{ visible: 3, total: 2 }} announcement="Pivot table changed." />)).toBe(`${ja['sheet.noCounts']} — Pivot table changed.`)
  })
})

describe('resizing', () => {
  const LIMITS = { min: 5, max: 2000 }
  const en = say(EN, sheet)
  it('each resize outcome is a whole message for a column and for a row', () => {
    const at = [{ column: true, name: 'B' }, { column: false, name: '7' }]
    const size = (px: number, fit: boolean) => at.map((a) => sizedNotice(a, px, LIMITS, fit).line(en))
    expect(size(80, false)).toEqual(['Column B width 80 pixels. View only; the file is unchanged.', 'Row 7 height 80 pixels. View only; the file is unchanged.'])
    expect(size(2000, false)[0]).toBe('Column B width 2000 pixels (maximum). View only; the file is unchanged.')
    expect(size(5, true)[1]).toBe('Row 7 height 5 pixels (minimum), fitted to content. View only; the file is unchanged.')
    const kept = (why: Parameters<typeof keptSizeNotice>[1]) => at.map((a) => keptSizeNotice(a, why).line(en))
    expect(kept('hidden')).toEqual(['Column B is hidden; it cannot be resized.', 'Row 7 is hidden; it cannot be resized.'])
    expect(kept('tooMany')).toEqual(['columns', 'rows'].map((many, i) => `${i ? 'Row 7' : 'Column B'} was not resized: this sheet already has the maximum number of resized ${many}. Reset sizes to start over.`))
    expect(kept('noMemory')[0]).toBe('Column B was not resized: not enough memory to lay the sheet out again (main memory budget).')
    expect(kept('fitMemory')[0]).toBe('Column B was not fitted: Auto-fit needs more memory than is available; resize by dragging or with the keyboard instead.')
    expect(kept('notInMode')[1]).toBe("Row 7 can't be resized in this viewing mode.")
    expect(kept('notResized')[1]).toBe('Row 7 was not resized; try again.')
    expect(kept('notFitted')[1]).toBe('Row 7 was not fitted; try again.')
    expect(impossibleSizeNotice(at[0]!, 90).line(en)).toBe("Column B was not resized: 90 pixels cannot be represented beside this sheet's sizes.")
    // Another size of the same column is another notice.
    expect(sizedNotice(at[0]!, 80, LIMITS, false).id).not.toBe(sizedNotice(at[0]!, 88, LIMITS, false).id)
  })
})

describe('without a locale', FIRST_PAINT_TEST, () => {
  // Recorded from the viewer before its notices could be translated.
  it('every notice reads as today', async () => {
    const { ui } = await mount(EN, <InteractiveSheetDoc doc={book()} title="book.xlsx" />)
    const grid = select(ui), seen: string[] = []
    const note = async (contains: string) => { await waitFor(() => expect(status(ui)).toContain(contains)); seen.push(status(ui)) }
    await wider(grid); await note('pixels')
    await taller(grid); await note('Row 1')
    fireEvent.click(ui.getByRole('button', { name: 'More sheet actions' }))
    const menu = ui.getByRole('menu').textContent
    fireEvent.click(ui.getByRole('menuitem', { name: 'Reset sizes' })); await note('restored')
    await act(async () => { fireEvent.click(ui.getByRole('button', { name: 'Copy selection' })) }); await note('Copy')
    expect({ seen, menu, name: ui.getByRole('grid').getAttribute('aria-label'), toolbar: ui.container.querySelector('[data-officeview-ui=sheet-toolbar]')!.textContent, languages: ui.container.querySelectorAll('[lang]').length })
      .toMatchInlineSnapshot(`
      {
        "languages": 0,
        "menu": "Cell addressesDisplayed cellOriginal cellReset sizesRestore this sheet's workbook column widths and row heights",
        "name": "Worksheet Sheet A",
        "seen": [
          "Visible body 2 / complete body 2 — Column A width 72 pixels. View only; the file is unchanged.",
          "Visible body 2 / complete body 2 — Row 1 height 28 pixels. View only; the file is unchanged.",
          "Visible body 2 / complete body 2 — Column widths and row heights restored to the workbook sizes.",
          "Visible body 2 / complete body 2 — Copy failed. Try copying again.",
        ],
        "toolbar": "Copy selectionPrint",
      }
    `)
    expect(ui.getByRole('region', { name: 'Spreadsheet viewer' })).toBeTruthy()
  })
})

describe('headers, tabs, Go To and the grid', () => {
  const sort = (order: 'asc' | 'desc') => ({ range: { r0: 0, r1: 9, c0: 0, c1: 3, headerRows: 1 as const, totalsRows: 0 as const }, keys: [{ col: 0, order }], caseSensitive: false })
  const filter = (rule: ColumnRule) => ({ range: { r0: 0, r1: 9, c0: 0, c1: 3, headerRows: 1 as const, totalsRows: 0 as const }, columns: new Map([[0, rule]]) })
  const actions = { onSortCycle: () => {}, onFilter: () => {}, onSortDialog: () => {} }
  const grid = (over = {}) => { const base = gridFixture(); return gridFixture({ ...actions, view: { ...base.view, sort: sort('desc') as never, filter: filter({ kind: 'number', op: 'gt', first: 5 }) as never }, ...over }) }
  const de5 = say(DE, sheet), en = say(EN, sheet)

  it('nothing in the headers and the grid is left in English', () => {
    for (const over of [{}, { touchControls: true }, { renderMode: 'coarse' as const }, { pendingSortColumn: 0 }, { cellPresentation: () => ({ text: '10', state: 'error' as const }) }]) {
      const ui = render(within(MARKED, <GridSemantics {...grid(over)} />))
      expect(unmarked(ui.container)).toEqual([])
      cleanup()
    }
  })

  it('nothing in the open actions of a narrow column on a touch screen is left in English', () => {
    const { projection, window: scroll, selection } = gridFixture(), narrow = { ...scroll, zoom: 0.4 }
    const ui = render(within(MARKED, <GridHeaders projection={projection} window={narrow} viewport={{ width: 240, height: 96 }} columns={[0]} selection={selection} sort={null} touchControls {...actions} onSelect={() => {}} />))
    fireEvent.click(ui.container.querySelector('button[data-header-lane]')!)
    expect(ui.container.querySelectorAll('[data-officeview-ui=header-lane] button')).toHaveLength(4)
    expect(unmarked(ui.container)).toEqual([])
  })

  it('nothing in the tabs and the Go To box is left in English, and sheet names have no language', () => {
    const width = vi.spyOn(HTMLElement.prototype, 'scrollWidth', 'get').mockReturnValue(900)
    const ui = render(within(MARKED, <><SheetTabs sheets={[{ id: 'a', name: '売上' }, { id: 'b', name: 'Costs' }]} activeSheetId="a" onSheetChange={() => {}} />
      <SheetNavigator documentId="d" activeSheetId="a" activeCell="A1" space="display" onNavigate={() => { throw 'no error' }} /></>))
    width.mockRestore()
    expect(ui.container.querySelectorAll('[data-officeview-ui=sheet-tabs] > button')).toHaveLength(2)
    const go = ui.container.querySelector('form')!, box = go.querySelector('input')!
    for (const text of ['nonsense', 'B2']) {
      fireEvent.change(box, { target: { value: text } })
      fireEvent.submit(go)
      expect(ui.getByRole('alert').textContent).toContain('⟦')
      expect(box.getAttribute('aria-invalid')).toBe(String(text === 'nonsense'))
      expect(unmarked(ui.container, '[role=tab]')).toEqual([])
    }
    expect([...ui.container.querySelectorAll('[role=tab]')].map((tab) => [tab.getAttribute('lang'), tab.textContent])).toEqual([['', '売上'], ['', 'Costs']])
    expect(ui.container.querySelector('[data-officeview-ui=sheet-tabs]')!.getAttribute('lang')).toBe('de')
  })

  it('a Go To error on screen follows a language change', () => {
    const box = (source: TextSource) => within(source, <SheetNavigator documentId="d" activeSheetId="a" activeCell="A1" space="display" onNavigate={() => {}} />)
    const ui = render(box(EN))
    fireEvent.change(ui.container.querySelector('input')!, { target: { value: 'nonsense' } })
    fireEvent.submit(ui.container.querySelector('form')!)
    expect(ui.getByRole('alert').textContent).toBe('Enter a valid cell address through XFD1048576.')
    ui.rerender(box(DE))
    expect(ui.getByRole('alert').textContent).toBe(de['sheet.goToInvalid'])
    expect(de['sheet.goToInvalid']).toContain('XFD1048576')
  })

  it('the size of a worksheet is written without separators', () => {
    for (const renderMode of ['detail', 'coarse'] as const) {
      const ui = render(within(DE, <GridSemantics {...grid({ renderMode })} />)), text = ui.getByRole('grid').getAttribute('aria-description')
      expect(text).toContain('1048576')
      expect(text).toContain('16384')
      expect(text).not.toMatch(/Worksheet|rows/)
      cleanup()
    }
  })

  it('an extended selection is announced as a whole German sentence', () => {
    const props = gridFixture(), { selection, projection } = props
    const say5 = (from: typeof selection, key: 'ArrowRight' | 'ArrowDown') => noticeText(gridNavigationTransition({ ...props, selection: from }, key, { extend: true }).announcement, de5)
    expect(say5(selection, 'ArrowRight')).toBe('C2, Wert 10; ursprünglich C4; A2:C2 ausgewählt')
    expect(say5(selectHeader(selection, projection, 'column', 0), 'ArrowRight')).toMatch(/; Spalten A:C ausgewählt$/)
    expect(say5(selectHeader(selection, projection, 'row', 3), 'ArrowDown')).toMatch(/; Zeilen 2:\d+ ausgewählt$/)
    const more = selectCell(selection, projection, { row: 5, col: 0 }, { toggle: true })
    expect(say5(more, 'ArrowRight')).toMatch(/ sowie 1 weiterer Bereich$/)
  })

  it('a cell reached by the keyboard is reworded in the next language, with what its format says', () => {
    const words = (t: Parameters<SheetNotice['line']>[0]) => `10; ${cfText(t, { kind: 'visual', bar: 72 } as never)}`
    const props = gridFixture({ cellPresentation: () => ({ text: words(say(DE, sheet)), words }) })
    const notice = gridNavigationTransition(props, 'ArrowRight').announcement
    expect(noticeText(notice, say(DE, sheet))).toContain('Datenbalken')
    expect(noticeText(notice, say(JA, sheet))).toContain('データ バー')
    expect(noticeText(notice, say(JA, sheet))).not.toContain('Datenbalken')
  })

  it('the grid and its cells have no language, and cell text is as it is', () => {
    const cellPresentation = () => ({ text: '売上高' })
    const texts = (source: TextSource) => { const ui = render(within(source, <GridSemantics {...gridFixture({ cellPresentation })} />)); return { ui, cells: [...ui.container.querySelectorAll('[role=gridcell]')] } }
    const before = texts(EN).cells.map((c) => c.textContent!)
    cleanup()
    const { ui, cells } = texts(DE)
    expect(cells.map((c) => c.textContent!.replace(', Wert ', ', value ').replace('ursprünglich', 'original'))).toEqual(before)
    expect(before.some((text) => text.includes('売上高'))).toBe(true)
    for (const el of [ui.getByRole('grid'), ...cells, ...cells.map((c) => c.querySelector('span')!)]) expect(el.hasAttribute('lang')).toBe(false)
    expect(ui.container.querySelector('[data-officeview-ui=grid-headers]')!.getAttribute('lang')).toBe('de')
  })

  it('a filter rule reads as today in English and as a phrase in German', () => {
    const day = { year: 2026, month: 1, day: 2 }
    const cases: [ColumnRule, string, string][] = [
      [{ kind: 'number', op: 'gt', first: 5 }, 'Greater than 5', 'Größer als 5'],
      [{ kind: 'number', op: 'between', first: 1, second: 5 }, 'Between 1 through 5', 'Zwischen 1 und 5'],
      [{ kind: 'date', op: 'before', first: day }, 'Before 2026-01-02', 'Vor 2026-01-02'],
      [{ kind: 'datePreset', preset: 'thisWeek' }, 'Date period: thisWeek', 'Zeitraum: Diese Woche'],
      [{ kind: 'compound', connective: 'and', first: { kind: 'text', op: 'begins', first: 'a', wildcards: false }, second: { kind: 'text', op: 'not-contains', first: 'b', wildcards: false } }, 'Begins with a AND Does not contain b', 'Beginnt mit a UND Enthält nicht b'],
      [{ kind: 'values', selection: { mode: 'allExcept', excluded: { count: 3 } } } as never, 'All except 3 values', 'Alle außer 3 Werten'],
      [{ kind: 'values', selection: { mode: 'include', keys: { count: 1 } } } as never, '1 included values', '1 ausgewählter Wert'],
    ]
    for (const [rule, english, german] of cases) expect([columnRuleDescription(rule, en), columnRuleDescription(rule, de5)]).toEqual([english, german])
  })

  it('without a locale the headers read as before', () => {
    const ui = render(<GridSemantics {...grid()} />), names = [...ui.container.querySelectorAll('[data-officeview-ui=grid-headers] [role=columnheader]')][1]!
    expect([names, ...names.querySelectorAll('button')].map((el) => ['aria-label', 'aria-description', 'title'].map((a) => el.getAttribute(a)))).toEqual([
      ['Column A; sort priority 1, descending', null, null],
      ['Select Column A; sort priority 1, descending', 'Greater than 5', 'Column A; sort priority 1, descending; Greater than 5'],
      ['Cycle sort column A', 'descending', 'Column A; sort priority 1, descending; descending'],
      ['Filter column A — Greater than 5', null, 'Greater than 5'],
      ['More sort options for A', null, null],
    ])
    expect(ui.getByRole('grid').getAttribute('aria-description')).toBe('Worksheet capacity 1048576 rows by 16384 columns.')
    expect(ui.container.querySelectorAll('[lang]')).toHaveLength(0)
  })
})
