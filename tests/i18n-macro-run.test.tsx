import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { OfficePackage } from '../src/core/zip'
import { projectReader } from '../src/core/vba/access'
import { marked } from '../src/debug/marked'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import ja from '../src/i18n/locales/ja'
import { TextContext } from '../src/i18n/react'
import { EN } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { parseXlsx } from '../src/xlsx/parse'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

vi.mock('../src/worker/vba/host', () => ({ dispatchOnce: vi.fn() }))
afterEach(() => { cleanup(); vi.restoreAllMocks() })

type Chain = ReturnType<WorkbookSnapshot['reviewChain']>
const NONE = {
  addresses: ['A1', "'My sheet'!B2"], updateSpans: undefined, outputs: undefined, references: [], lookups: [], hasIndex: false, xlookups: [],
  summaries: [], rounding: [], products: [], aggregates: [], hasTextLookup: false, textKeys: [], calculations: [], tableInputs: [], inputs: [],
  subtotalInputs: [], largeSubtotals: [], subtotalGroups: [], allRows: undefined, filtered: undefined, dependent: false, edited: [], functions: [], tableCells: 0,
}
const FULL = {
  ...NONE, references: ["'Other one'!C3"], lookups: ['MATCH', 'VLOOKUP'], hasIndex: true, xlookups: [{ cell: 'D4' }, { cell: 'D5', fallback: 0.12345 }],
  summaries: ['SUM', 'AVERAGE'], rounding: [{ fn: 'ROUND', cells: ['E1'] }, { fn: 'ROUNDUP', cells: ['E2'] }, { fn: 'ROUNDDOWN', cells: ['E3', 'E4'] }],
  products: ['F1'], aggregates: ['SUMIFS'], hasTextLookup: true, textKeys: ['G1'], calculations: ['H1:H9'], tableInputs: ['I1'], inputs: ['J1:J9'], functions: [{ module: 0, name: 'AddFee' }],
}
const ROWS = { sheet: 0, operations: ['SUM', 'COUNTA'], total: 1500 }
const CHAINS: Record<string, object> = {
  plain: NONE, full: FULL,
  average: { ...FULL, lookups: ['MATCH'], aggregates: ['AVERAGEIFS', 'COUNTIF'], textKeys: ['G1', 'G2'], functions: [{ module: 0, name: 'AddFee' }, { module: 0, name: 'Tax' }] },
  dependent: { ...NONE, dependent: true, edited: ['A2', 'A3'], hasTextLookup: true, textKeys: ['G1'] },
  table: { ...NONE, outputs: ['K1', 'K2'], dependent: true, edited: ['A2'], tableCells: 1200, inputs: ['L1:L9'], subtotalInputs: ['L1:L9'], updateSpans: ['K1:K2'],
    largeSubtotals: [{ range: 'M1:M2000', included: 1500, total: 2000 }], subtotalGroups: [['M1:M9', 'N1:N9']], allRows: { ...ROWS, name: 'Orders' } },
  filtered: { ...NONE, dependent: true, edited: ['A2'], subtotalInputs: ['L1'], filtered: { ...ROWS, visible: 1200 } },
  filteredSum: { ...NONE, dependent: true, filtered: { ...ROWS, operations: ['SUM'], visible: 1200 } },
}

const MARKED: TextSource = { tag: 'qps', table: marked, f: fmt('en-US') }
async function review(chain: object, text: TextSource = EN, Panel = MacroSheet) {
  vi.spyOn(WorkbookSnapshot.prototype, 'reviewChain').mockReturnValue(chain as Chain)
  const doc = await parseXlsx(await OfficePackage.load(await buildVbaCase(VBA_CASES.find((c) => c.id === 'F13-ordinary')!)))
  const read = projectReader(doc)!
  const show = (source: TextSource) => <TextContext.Provider value={source}><Panel doc={doc} read={read} title="Invoice.xlsm">
    {(_, move) => <><button onClick={() => move(0, 1, 4)}>total</button><button onClick={() => move(0, 1, 0)}>units</button></>}
  </Panel></TextContext.Provider>
  const ui = render(show(text))
  const panel = ui.container.querySelector('section')!
  fireEvent.click(ui.getByText('total'))
  fireEvent.click(panel.querySelector('button')!)
  await vi.waitFor(() => expect(panel.querySelector('select')).toBeTruthy())
  const before = panel.textContent
  fireEvent.click(panel.querySelector('button')!)
  return { ui, panel, before, say: (source: TextSource) => ui.rerender(show(source)) }
}

/** Text outside the brackets of the test language, without the names that come from the file. */
function unmarked(panel: Element): string {
  const copy = panel.cloneNode(true) as Element
  copy.querySelectorAll('[lang=""]').forEach((node) => node.remove())
  return copy.textContent!.replace(/⟦[^⟧]*⟧/g, '').replace(/[\s·]/g, '')
}

it.each(Object.keys(CHAINS))('every sentence about a %s calculation comes from a message', async (name) => {
  const { panel } = await review(CHAINS[name], MARKED)
  expect(panel.textContent).toContain('⟧')
  expect(unmarked(panel)).toBe('')
  for (const node of panel.querySelectorAll('[aria-label],[title],[placeholder]'))
    for (const name of ['aria-label', 'title']) if (node.hasAttribute(name)) expect(node.getAttribute(name)).toMatch(/^⟦.*⟧$/)
  expect(panel.textContent).not.toContain('\uE000')
})

it('keeps the order and direction of cell addresses, and changes language with the review open', async () => {
  const { panel, say } = await review(CHAINS.full, { tag: 'ja', table: ja, f: fmt('ja') })
  expect(panel.lang).toBe('ja')
  expect(panel.textContent).toContain('この表示で次の数式セルをまとめて更新します: A1, \'My sheet\'!B2。')
  expect(panel.textContent).toContain('D5 の XLOOKUP は、完全に一致する最初の項目を使用します。検索値が見つからない場合は 0.12345 を返します。')
  expect(panel.textContent).toContain('先頭の 0 はそのまま扱います。文字列の入力: G1。')
  expect([...panel.querySelectorAll('bdi[dir="ltr"]')].map((node) => node.textContent)).toContain("'My sheet'!B2")
  say({ tag: 'de', table: de, f: fmt('de') })
  expect(panel.textContent).toContain('Kette einmal berechnen')
  expect(panel.textContent).toContain("Aktualisiert in dieser Ansicht zusammen diese Formelzellen: A1, 'My sheet'!B2.")
})

it('says a fault in words, with its technical name', async () => {
  const { ui, panel, say } = await review(CHAINS.plain)
  vi.mocked(WorkbookSnapshot.prototype.reviewChain).mockImplementation(() => { throw new Error('MacroLimitError (cells)') })
  fireEvent.click(ui.getByText('units'))
  fireEvent.click(ui.getByText('total'))
  fireEvent.click(ui.getByText('Review formula chain'))
  const status = panel.querySelector('[role="status"]')!
  expect(status.textContent).toBe('MacroLimitError (cells)')
  say({ tag: 'de', table: de, f: fmt('de') })
  expect(status.textContent).toBe('Der Makrovorgang konnte nicht abgeschlossen werden. (MacroLimitError (cells))')
})

it.each([
  ['MacroUnsupportedError', 'sort header', 'Header:=xlYes', '見出し'],
  ['MacroUnsupportedError', 'filter criterion', 'plain text', '文字列'],
  ['MacroLimitError', 'writes', '1,000 distinct cells', '1,000 個'],
  ['MacroLimitError', 'work budget', 'computation limit', '計算量'],
])('explains %s (%s) while keeping the source location', async (code, reason, hint, translated) => {
  const { ui, panel, say } = await review(CHAINS.plain)
  const detail = `${code} (${reason}, module 1, bytes 14–20)`
  vi.mocked(WorkbookSnapshot.prototype.reviewChain).mockImplementation(() => { throw new Error(detail) })
  fireEvent.click(ui.getByText('units'))
  fireEvent.click(ui.getByText('total'))
  fireEvent.click(ui.getByText('Review formula chain'))
  const status = panel.querySelector('[role="status"]')!
  expect(status.textContent).toContain(hint)
  expect(status.textContent).toContain(detail)
  say({ tag: 'ja', table: ja, f: fmt('ja') })
  expect(status.textContent).toContain(detail)
  expect(status.textContent).toContain(translated)
})
