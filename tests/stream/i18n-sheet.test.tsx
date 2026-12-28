import { act, cleanup, render, waitFor } from '@testing-library/react'
import { afterEach, describe, expect, it, vi } from 'vitest'
import RemoteSheetView from '../../src/components/remote/RemoteSheetView'
import { columnRuleDescription } from '../../src/components/xlsx/GridHeaders'
import { errorNotice, noticeText, refusalNotice } from '../../src/components/xlsx/sheetWords'
import { StreamWorkbook } from '../../src/components/xlsx/streamWorkbook'
import { sheet } from '../../src/i18n/en/sheet'
import { fmt } from '../../src/i18n/fmt'
import de from '../../src/i18n/locales/de'
import ja from '../../src/i18n/locales/ja'
import { TextContext } from '../../src/i18n/react'
import { EN, say } from '../../src/i18n/say'
import type { TextSource } from '../../src/i18n/types'
import { StreamSessionError } from '../../src/stream/remote/errors'
import { viewRefusal } from '../../src/stream/remote/text-wire'
import type { RemoteOfficeDoc, RemoteSheets } from '../../src/stream/remote/remote-doc'
import type { StreamSheetLayout } from '../../src/stream/sheet-wire'
import type { CacheIdentity, OperationRefusal } from '../../src/xlsx/view/contracts'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from '../helpers/viewer-timing'

const DE: TextSource = { tag: 'de', table: de, f: fmt('de') }
const JA: TextSource = { tag: 'ja', table: ja, f: fmt('ja') }
const german = (refusal: OperationRefusal) => noticeText(refusalNotice(refusal), say(DE, sheet))
const english = (refusal: OperationRefusal) => noticeText(refusalNotice(refusal), say(EN, sheet))

const layout = (over: object = {}) => ({
  sheetId: '0', viewGen: 0, defaults: { rowPx: 20, colPx: 64 }, rows: [], cols: [], collapsedRows: [], collapsedCols: [],
  merges: [], filters: [], sort: null, filterSummary: [], authorHidden: false, counts: { visibleRows: 40, totalRows: 40 }, used: { r0: 0, c0: 0, r1: 39, c1: 9 }, ...over,
}) as unknown as StreamSheetLayout
function sheets(over: object = {}, more: object = {}) {
  const tiles = vi.fn((_r: unknown, _t: unknown, signal?: AbortSignal) => new Promise((r) => signal?.addEventListener('abort', () => r({ refused: [], cancelled: true }), { once: true })))
  return { tiles, remote: { list: [{ sheetId: '0', name: 'First' }], layout: async () => layout(over), tiles, ...more } as unknown as RemoteSheets }
}
function remoteDoc(remote: RemoteSheets) {
  const manifest = {
    v: 1, docRef: 'ref', name: 'book.xlsx', kind: 'xlsx', units: { count: 1, list: [{ w: 300, h: 200 }] },
    can: { search: false, copy: false, print: false, textA11y: false, present: false, notes: false, links: false },
    caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } }, recorder: { scalesBuckets: [1, 2] }, notices: [],
    sheetMode: 'tiles', sheets: remote.list, sheetView: 1, tiles: { px: 512, zoomSteps: [0.5, 1, 2], dprs: [1, 2], palettes: ['light', 'dark'], maxBatch: 64 },
  }
  return { kind: 'remote', manifest, sheets: remote, onManifestChange: () => () => {}, units: async () => [{ widthPx: 300, heightPx: 200 }], paint: async () => {}, ended: new Promise(() => {}) } as unknown as RemoteOfficeDoc
}
const view = (source: TextSource, document: RemoteOfficeDoc) => <TextContext.Provider value={source}><RemoteSheetView document={document} /></TextContext.Provider>
afterEach(() => { cleanup(); vi.restoreAllMocks() })

describe('a streamed sheet', FIRST_PAINT_TEST, () => {
  it('says that text is off and that rows are hidden in the language, and asks for no tile again when it changes', async () => {
    const { remote, tiles } = sheets({ authorHidden: true }, { view: { find: vi.fn(), copy: vi.fn(), a11y: vi.fn(async () => []), fit: vi.fn(), resize: vi.fn() } })
    const document = remoteDoc(remote), ui = render(view(DE, document))
    const notice = () => ui.container.querySelector('[role="status"][data-officeview-notice]')!
    await waitFor(() => expect(notice()?.textContent).toContain(de['sheet.streamAuthorHidden']), FIRST_PAINT_WAIT)
    expect(notice().textContent).toContain(de['stream.textOff'])
    expect(notice().getAttribute('lang')).toBe('de')
    await waitFor(() => expect(tiles).toHaveBeenCalled(), FIRST_PAINT_WAIT)
    await act(async () => { await new Promise((r) => setTimeout(r, 50)) })
    const asked = tiles.mock.calls.length
    ui.rerender(view(JA, document))
    await act(async () => { await new Promise((r) => setTimeout(r, 50)) })
    expect(notice().textContent).toContain(ja['sheet.streamAuthorHidden'])
    expect(notice().getAttribute('lang')).toBe('ja')
    expect(tiles.mock.calls).toHaveLength(asked)
  })
})

describe('what a streamed sheet refuses', () => {
  // An order whose head does not say over which range the sheet is filtered.
  const order = { head: { sheetId: '0', viewGen: 0, counts: { visible: 40, total: 40 }, sort: null, filterSummary: [{ col: 0, kind: 'values' }] }, bands: [] }
  const book = async (over: object) => {
    const workbook = new StreamWorkbook(sheets(over, { sortOps: { filter: vi.fn(), sort: vi.fn(), order: async () => order } }).remote, 'ref')
    await workbook.activate('0')
    expect(workbook.loadState('0').completeness).toBe('complete')
    return { workbook, owner: workbook.identity('0') as CacheIdentity }
  }
  const signal = new AbortController().signal
  it.each([
    ['a filter over a range the viewer does not know', { filterSummary: [{ col: 0, kind: 'values' }] }, null, 'sheet.changed', "Operation refused: This filter's range is not known; reopen the sheet and try again."],
    ['a list of values the server has not given', {}, { range: { minRow: 0, maxRow: 3, minCol: 0, maxCol: 0 }, columns: new Map([[0, { kind: 'values', selection: { mode: 'queryPatches', base: 'all', patches: [] }, showBlanks: true }]]) }, 'sheet.valuesChanged', 'Operation refused: A values filter needs its value list on a streamed sheet.'],
  ] as const)('%s', async (_, over, spec, id, text) => {
    const { workbook, owner } = await book(over)
    const answer = await workbook.filter(owner, spec as never, [], signal)
    if (answer.kind !== 'refused') throw new Error(answer.kind)
    expect(english(answer.refusal)).toBe(text)
    expect(german(answer.refusal)).toBe((de[id] as () => string)())
  })

  it.each([
    ['ambiguous-selection', 'sheet.pickCell'], ['invalid-range', 'sheet.badRange'], ['invalid-rule', 'sheet.badRule'],
    ['unsupported', 'sheet.unsupported'], ['source-error', 'sheet.readFailed'], ['too-large', 'sheet.sheetLarge'], ['resource-limit', 'sheet.memory'],
  ] as const)('a refusal that arrives as "%s" has its own sentence', (reason, id) => {
    const refusal = viewRefusal({ reqId: 1, type: 'refused', code: 'view-refused', reason })!
    expect(german(refusal)).toBe((de[id] as () => string)())
    expect(english(refusal)).toMatch(/^Operation refused: [A-Z].*[.]$/)
  })
  it('says when too many sheets are sorted or filtered', () => {
    const notice = errorNotice(new StreamSessionError('view-state-limit'), 'sheet.sortFailed')
    expect(notice.line(say(DE, sheet))).toBe((de['sheet.manySorted'] as unknown as () => string)())
    expect(notice.line(say(EN, sheet))).toBe('view-state-limit')
  })
  it.each(['policy-refused', 'coverage-unknown', 'unsupported-op', 'filter-condition-refused', 'stale-filter-values'] as const)('shows no code for "%s"', (code) => {
    expect(errorNotice(new StreamSessionError(code), 'sheet.sortFailed').line(say(DE, sheet))).not.toContain(code)
  })
  it('names a list of values on the server without saying that all are selected', () => {
    const rule = { kind: 'values', selection: { mode: 'queryPatches', base: 'all', patches: [] }, showBlanks: true } as const
    expect(columnRuleDescription(rule, say(DE, sheet))).toBe('Nach Werten gefiltert')
    expect(columnRuleDescription(rule, say(EN, sheet))).toBe('Complete value-query selection')
  })

  it('an unknown reason from the server gives the general sentence with its detail', () => {
    const refusal = { reason: 'unsupported', message: 'Quux 17 refused' } as OperationRefusal
    expect(german(refusal)).toBe('Dieser Vorgang ist nicht möglich. (Quux 17 refused)')
    expect(english(refusal)).toBe('Operation refused: Quux 17 refused.')
  })
})
