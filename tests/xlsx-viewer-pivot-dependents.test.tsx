// The interactive viewer's dependent values on one pivot (Task 31, spec §7.5, §7.10; rulings S3-T, S3-Z, S3-AL,
// S3-AM): the real wiring (InteractiveSheetDoc installPivot) on the GETPIVOTDATA seed.
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { afterEach, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor, within } from '@testing-library/react'
import InteractiveSheetDoc from '../src/components/xlsx/InteractiveSheetDoc'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import type { XlsxDocument } from '../src/xlsx/types'
import { evaluateWorkbookFormulas } from '../src/xlsx/formula/workbook'
import { createObjectWorkbookSource } from '../src/xlsx/view/source'
import { markSavedValuesOnly } from '../src/xlsx/formula/value-policy'
import { chartWorkbook } from './helpers/xlsx-chart-fixture'
import { patchedSeed } from './helpers/xlsx-pivots-dependent-patched'

/** The recompute the viewer runs, passed through; `failNext` makes the next one throw (an unexpected engine failure). */
const recompute = vi.hoisted(() => ({ failNext: false }))
vi.mock('../src/xlsx/formula/workbook', async importOriginal => {
  const actual = await importOriginal<typeof import('../src/xlsx/formula/workbook')>()
  return { ...actual, recomputeDependents: (...args: Parameters<typeof actual.recomputeDependents>) => {
    if (recompute.failNext) { recompute.failNext = false; throw new Error('the recompute failed') }
    return actual.recomputeDependents(...args)
  } }
})

const SEED = resolve(__dirname, 'fixtures/xlsx-pivots/recipes/getpivotdata-seed.xlsx')
const load = async () => parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(SEED))))
const value = (doc: XlsxDocument, ref: string) => doc.sheets.find(s => s.name === 'Formulas')!.rows.flatMap(r => r.cells).find(c => c.ref === ref)!.value
const statusText = (container: HTMLElement) => [...container.querySelectorAll('[role=status]')].map(node => node.textContent ?? '').join(' ')
afterEach(() => { cleanup(); vi.unstubAllGlobals(); recompute.failNext = false })

async function hideWest(doc: XlsxDocument) {
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  fireEvent.click(ui.getByRole('button', { name: 'Filter and sort Region' }))
  const list = await ui.findByRole('dialog', { name: 'Region' })
  fireEvent.click(within(list).getByRole('checkbox', { name: 'West' }))
  fireEvent.click(within(list).getByRole('button', { name: 'OK' }))
  await waitFor(() => expect(ui.queryByRole('button', { name: /West \(Region\)/ })).toBeNull(), { timeout: 10_000 })
  return ui
}

it('GETPIVOTDATA on the committed layout updates in the viewer', async () => {
  const doc = await load()
  await hideWest(doc)
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  expect(value(doc, 'B6')).toBe('#REF!')
}, 30_000)

it('=SUM(Pivot!B6:B8) follows a collapse (Excel gpd-collapse-item saves 20019.48)', async () => {
  const doc = await load()
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  fireEvent.click(await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 }))
  await ui.findByRole('button', { name: 'Expand East (Region)' }, { timeout: 10_000 })
  await waitFor(() => expect(value(doc, 'B3')).toBe('#REF!'), { timeout: 10_000 }) // the recompute ran (GETPIVOTDATA)
  expect(value(doc, 'B12')).toBeCloseTo(20019.48, 6)
  expect(value(doc, 'B11')).toBeCloseTo(11204.24, 6)
}, 30_000)

it('a same-sheet GETPIVOTDATA (unqualified anchor) keeps evaluating after a collapse', async () => {
  const doc = await load()
  const pivot = doc.sheets.find(s => s.name === 'Pivot')!
  pivot.rows.find(r => r.index === 0)?.cells.push({ ref: 'K1', col: 10, row: 0, value: 222603.36000000004, formula: 'GETPIVOTDATA("Sum of Sales",$A$3)', styleIndex: 0, hasCachedValue: true } as never)
    ?? pivot.rows.unshift({ index: 0, cells: [{ ref: 'K1', col: 10, row: 0, value: 222603.36000000004, formula: 'GETPIVOTDATA("Sum of Sales",$A$3)', styleIndex: 0, hasCachedValue: true } as never] })
  // This test adds a formula to an already evaluated parse. Rebuild the
  // evaluator's runtime index before mounting, as callers must after edits.
  evaluateWorkbookFormulas(doc, { forceRecalc: true })
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  fireEvent.click(await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 }))
  await ui.findByRole('button', { name: 'Expand East (Region)' }, { timeout: 10_000 })
  await waitFor(() => expect(value(doc, 'B3')).toBe('#REF!'), { timeout: 10_000 })
  const k1 = pivot.rows.flatMap(r => r.cells).find(c => c.ref === 'K1')!
  expect(k1.value).toBeCloseTo(222603.36, 6) // Excel: the grand total is still visible
}, 30_000)

it('after a reset the GETPIVOTDATA cells read the saved layout again', async () => {
  const doc = await load()
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  fireEvent.click(await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 }))
  await ui.findByRole('button', { name: 'Expand East (Region)' }, { timeout: 10_000 })
  await waitFor(() => expect(value(doc, 'B3')).toBe('#REF!'), { timeout: 10_000 })
  fireEvent.click(ui.getByRole('button', { name: 'Filter and sort Region' }))
  const menu = await ui.findByRole('dialog', { name: 'Region' })
  fireEvent.click(within(menu).getByRole('button', { name: 'Reset to saved view' }))
  await waitFor(() => expect(value(doc, 'B3')).toBeCloseTo(9585.23, 6), { timeout: 10_000 })
  expect(value(doc, 'B9')).toBe('#REF!')
}, 30_000)

it('unmounting gives the host document its saved formula values back, like its saved pivot definitions', async () => {
  const doc = await load()
  const ui = await hideWest(doc)
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  ui.unmount()
  expect(value(doc, 'B1')).toBeCloseTo(222603.36, 6)
  expect(value(doc, 'B6')).toBeCloseTo(61499.16, 6)
}, 30_000)

// ---- print (Ruling S3-AL, spec §7.10): the pivot prints as saved, and so does everything that reads it -------------
const CHART_ON_B1 = '<chartSpace><chart><plotArea><barChart><barDir val="col"/><grouping val="clustered"/><ser><idx val="0"/><val><numRef><f>Formulas!$B$1</f><numCache><ptCount val="1"/><pt idx="0"><v>222603.36</v></pt></numCache></numRef></val></ser></barChart><catAx/><valAx/></plotArea></chart></chartSpace>'
/** The seed with a plain (non-pivot) chart on Formulas!B1, the GETPIVOTDATA grand total: Task 31 refills it. */
async function withDependentChart(doc: XlsxDocument) {
  const charted = await parseXlsx(await chartWorkbook(CHART_ON_B1))
  const node = charted.sheets[0]!.drawings!.find(d => d.content?.kind === 'xlsxChart')!
  const formulas = doc.sheets.find(s => s.name === 'Formulas')!
  formulas.drawings = [...(formulas.drawings ?? []), node]
  if (node.content?.kind !== 'xlsxChart' || !node.content.chart) throw new Error('fixture chart missing')
  return { node, saved: node.content.chart }
}
function printing(doc: XlsxDocument) {
  const printed: XlsxDocument[] = []
  const printLoader = async (printDoc: XlsxDocument) => { printed.push(printDoc); return Object.assign([], { dispose() {}, refusedImages: [] }) as never }
  vi.stubGlobal('print', () => {})
  const ui = render(<InteractiveSheetDoc doc={doc} printLoader={printLoader} />)
  const print = async () => {
    const count = printed.length
    fireEvent.keyDown(ui.getByRole('region', { name: 'Spreadsheet viewer' }), { key: 'p', ctrlKey: true })
    await waitFor(() => expect(printed).toHaveLength(count + 1))
    return printed.at(-1)!
  }
  return { ui, print, note: () => ui.getByTestId('officeview-sheet-print-pages').querySelector('p')?.textContent ?? '' }
}
const filterRegion = async (ui: ReturnType<typeof render>, item: string) => {
  fireEvent.click(ui.getByRole('button', { name: 'Filter and sort Region' }))
  const list = await ui.findByRole('dialog', { name: 'Region' })
  fireEvent.click(within(list).getByRole('checkbox', { name: item }))
  fireEvent.click(within(list).getByRole('button', { name: 'OK' }))
}

it('a printout after a pivot change shows the saved pivot and the saved values of the formulas and charts that read it', async () => {
  const doc = await load()
  const savedB1 = value(doc, 'B1') as number   // =GETPIVOTDATA grand total, saved 222603.36
  const savedDef = doc.sheets.find(s => s.name === 'Pivot')!.pivotTables![0]!
  const { node, saved: savedChart } = await withDependentChart(doc)
  const { ui, print, note } = printing(doc)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  await filterRegion(ui, 'West')
  // The recompute ran (the live grand total without West) and refilled the chart that reads it.
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  await waitFor(() => expect(node.content?.kind === 'xlsxChart' && node.content.chart).not.toBe(savedChart), { timeout: 10_000 })
  const printed = await print()
  expect(printed.sheets.find(s => s.name === 'Pivot')!.pivotTables![0]).toBe(savedDef)
  expect(value(printed, 'B1')).toBeCloseTo(savedB1, 6)
  expect(value(printed, 'B6')).toBeCloseTo(61499.16, 6)   // West's own GETPIVOTDATA: saved, not #REF!
  const printedChart = printed.sheets.find(s => s.name === 'Formulas')!.drawings!.find(d => d.content?.kind === 'xlsxChart')!
  expect(printedChart.content?.kind === 'xlsxChart' && printedChart.content.chart).toBe(savedChart)
  await waitFor(() => expect(note()).toBe('Printing shows the pivot, and the values that depend on it, as saved.'))
  // The viewer keeps showing the live values: print reads copies.
  expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6)
  expect(node.content?.kind === 'xlsxChart' && node.content.chart).not.toBe(savedChart)
}, 30_000)

it('a printout and the unmount show a dependent spill as saved, whether the change grew it or shrank it', async () => {
  const doc = await load()
  const formulas = doc.sheets.find(s => s.name === 'Formulas')!
  // D1 spills 2 rows while the saved grand total (B1) is over 200,000, else 3; E1 spills 3 rows, else 1.
  formulas.rows.find(r => r.index === 0)!.cells.push(
    { ref: 'D1', col: 3, row: 0, value: null, formula: 'SEQUENCE(IF(B1>200000,2,3),1)', dynamicArray: true, styleIndex: 0 } as never,
    { ref: 'E1', col: 4, row: 0, value: null, formula: 'SEQUENCE(IF(B1>200000,3,1),1)', dynamicArray: true, styleIndex: 0 } as never)
  formulas.rows.forEach(row => row.cells.sort((a, b) => a.col - b.col))
  evaluateWorkbookFormulas(doc, { forceRecalc: true })
  const columnOf = (sheet: XlsxDocument['sheets'][number], col: number) => sheet.rows.flatMap(row => row.cells.filter(cell => cell.col === col && cell.value !== null).map(cell => [cell.ref, cell.value]))
  const savedD = columnOf(formulas, 3), savedE = columnOf(formulas, 4)
  expect(savedD).toEqual([['D1', 1], ['D2', 2]])
  expect(savedE).toEqual([['E1', 1], ['E2', 2], ['E3', 3]])
  const { ui, print } = printing(doc)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  await filterRegion(ui, 'West')
  await waitFor(() => expect(columnOf(formulas, 3)).toEqual([['D1', 1], ['D2', 2], ['D3', 3]]), { timeout: 10_000 })
  expect(columnOf(formulas, 4)).toEqual([['E1', 1]])
  const printed = (await print()).sheets.find(s => s.name === 'Formulas')!
  expect(columnOf(printed, 3)).toEqual(savedD)
  expect(columnOf(printed, 4)).toEqual(savedE)
  ui.unmount()
  expect(columnOf(formulas, 3)).toEqual(savedD)
  expect(columnOf(formulas, 4)).toEqual(savedE)
}, 30_000)

it('a dependent spill growing into rows the sheet did not have is read, found and copied there; shrunk back, the rows read empty', async () => {
  const doc = await load()
  const formulas = doc.sheets.find(s => s.name === 'Formulas')!
  const last = Math.max(...formulas.rows.map(row => row.index))
  // F<last> spills 1 row while the saved grand total (B1) is over 200,000, else 3: two rows past the sheet's last.
  formulas.rows.find(r => r.index === last)!.cells.push({ ref: `F${last + 1}`, col: 5, row: last, value: null, formula: 'SEQUENCE(IF(B1>200000,1,3),1,1000)', dynamicArray: true, styleIndex: 0 } as never)
  evaluateWorkbookFormulas(doc, { forceRecalc: true })
  const source = createObjectWorkbookSource(doc, 'spill-rows')
  const sheetId = String(formulas.sheetId)
  const read = async (row: number) => {
    const store = source.store(sheetId)
    const got = await store.readCell({ row, col: 5 }, { signal: new AbortController().signal, stamp: store.stamp })
    return got.kind === 'cell' ? got.cell.value : got.kind
  }
  const write = vi.fn(async (_text: string) => {})
  Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { writeText: write } })
  const ui = render(<InteractiveSheetDoc doc={doc} source={source} showSearch />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  // Formulas visited first: its store (and its row inventory) exists before the change.
  pickSheet(ui, 'Formulas')
  expect(await read(last + 2)).not.toBe(1002)
  pickSheet(ui, 'Pivot')
  await filterRegion(await ui.findByRole('button', { name: 'Filter and sort Region' }, { timeout: 10_000 }).then(() => ui), 'West')
  await waitFor(() => expect(formulas.rows.some(row => row.index === last + 2)).toBe(true), { timeout: 10_000 })
  pickSheet(ui, 'Formulas')
  expect([await read(last), await read(last + 1), await read(last + 2)]).toEqual([1000, 1001, 1002])
  const search = ui.getByRole('searchbox', { name: 'Search document' })
  const count = () => ui.getByTestId('officeview-search-status').textContent ?? ''
  fireEvent.change(search, { target: { value: '1002' } })
  await waitFor(() => expect(count()).toMatch(/1 of 1/), { timeout: 10_000 })
  fireEvent.change(search, { target: { value: '' } })
  goTo(ui, `F${last + 1}`)
  const grid = ui.getByRole('grid')
  act(() => grid.focus())
  fireEvent.keyDown(grid, { key: 'ArrowDown', shiftKey: true }); fireEvent.keyDown(grid, { key: 'ArrowDown', shiftKey: true })
  await waitFor(() => expect(grid.getAttribute('aria-activedescendant')).toBeTruthy())
  fireEvent.keyDown(grid, { key: 'c', ctrlKey: true })
  await waitFor(() => expect(write).toHaveBeenCalled(), { timeout: 10_000 })
  expect(write.mock.calls.at(-1)![0].split(/\r?\n/).filter(Boolean)).toEqual(['1000', '1001', '1002'])
  // Back to the saved view: the spill shrinks to one cell and its rows go.
  pickSheet(ui, 'Pivot')
  fireEvent.click(await ui.findByRole('button', { name: 'Filter and sort Region' }, { timeout: 10_000 }))
  fireEvent.click(within(await ui.findByRole('dialog', { name: 'Region' })).getByRole('button', { name: 'Reset to saved view' }))
  await waitFor(() => expect(formulas.rows.some(row => row.index === last + 2)).toBe(false), { timeout: 10_000 })
  pickSheet(ui, 'Formulas')
  expect([await read(last), await read(last + 1), await read(last + 2)]).toEqual([1000, 'blank', 'blank'])
  fireEvent.change(search, { target: { value: '1002' } })
  await waitFor(() => expect(count()).toMatch(/no matches/), { timeout: 10_000 })
}, 60_000)

it('a printout after every pivot is back to its saved view prints the document as it is, with no note', async () => {
  const doc = await load()
  const { ui, print, note } = printing(doc)
  fireEvent.click(await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 }))
  await ui.findByRole('button', { name: 'Expand East (Region)' }, { timeout: 10_000 })
  await waitFor(() => expect(value(doc, 'B3')).toBe('#REF!'), { timeout: 10_000 })
  expect(await print()).not.toBe(doc)
  await waitFor(() => expect(note()).toBe('Printing shows the pivot, and the values that depend on it, as saved.'))
  fireEvent.click(ui.getByRole('button', { name: 'Filter and sort Region' }))
  fireEvent.click(within(await ui.findByRole('dialog', { name: 'Region' })).getByRole('button', { name: 'Reset to saved view' }))
  await waitFor(() => expect(value(doc, 'B3')).toBeCloseTo(9585.23, 6), { timeout: 10_000 })
  expect(await print()).toBe(doc)
  expect(note()).toBe('')
}, 30_000)

// ---- the reader sheets' values move with the recompute: value-keyed consumers on them see the live values --------
const pickSheet = (ui: ReturnType<typeof render>, name: string) => {
  const picker = ui.getByRole('combobox', { name: 'Worksheet' }) as HTMLSelectElement
  fireEvent.change(picker, { target: { value: [...picker.options].find(option => option.textContent === name)!.value } })
}
const goTo = (ui: ReturnType<typeof render>, at: string) => {
  fireEvent.change(ui.getByRole('textbox', { name: 'Go To cell' }), { target: { value: at } })
  fireEvent.click(ui.getByRole('button', { name: 'Go To' }))
}

it('a filter list on a reader sheet built before a pivot change lists the recomputed values', async () => {
  const doc = await load()
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  // The Formulas sheet's controls (its value lanes) are built once, before the change.
  pickSheet(ui, 'Formulas'); goTo(ui, 'B1')
  fireEvent.click(await ui.findByRole('button', { name: /Filter column B/ }, { timeout: 10_000 }))
  await ui.findByRole('checkbox', { name: /222,?603\.36/ }, { timeout: 10_000 })
  fireEvent.click(ui.getByRole('button', { name: 'Cancel' }))
  pickSheet(ui, 'Pivot')
  await filterRegion(await ui.findByRole('button', { name: 'Filter and sort Region' }, { timeout: 10_000 }).then(() => ui), 'West')
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  pickSheet(ui, 'Formulas'); goTo(ui, 'B1')
  fireEvent.click(await ui.findByRole('button', { name: /Filter column B/ }, { timeout: 10_000 }))
  await ui.findByRole('checkbox', { name: /161,?104\.2/ }, { timeout: 10_000 })
  expect(ui.queryByRole('checkbox', { name: /222,?603\.36/ })).toBeNull()
}, 60_000)

it('a search running when a pivot changes finds the recomputed values, as a new search does', async () => {
  const doc = await load()
  const ui = render(<InteractiveSheetDoc doc={doc} showSearch />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  const search = ui.getByRole('searchbox', { name: 'Search document' }) as HTMLInputElement
  const count = () => ui.getByTestId('officeview-search-status').textContent ?? ''
  fireEvent.change(search, { target: { value: '161104.2' } })
  await waitFor(() => expect(count()).toMatch(/no matches/), { timeout: 10_000 })
  await filterRegion(ui, 'West')
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  await waitFor(() => expect(count()).toMatch(/ of /), { timeout: 10_000 })
  const running = count()
  fireEvent.change(search, { target: { value: '' } })
  fireEvent.change(search, { target: { value: '161104.2' } })
  await waitFor(() => expect(count()).toMatch(/ of /), { timeout: 10_000 })
  expect(running).toBe(count())
}, 60_000)

// ---- the per-cell stale indicator (Ruling S3-AM, spec §7.5): a subtle mark with a tooltip, also told to AT ---------
it('a formula a pivot change leaves stale carries a corner mark with a tooltip and the same text in its cell description', async () => {
  const doc = await patchedSeed([{ row: 1, col: 'D', formula: 'GETPIVOTDATA("Sum of Sales",Pivot!$A$3,"Channel","Web")', cached: 5 }])
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  await filterRegion(ui, 'West')
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  pickSheet(ui, 'Formulas')
  const gridcell = (row: number, col: number) => ui.container.querySelector(`[role=row][aria-rowindex="${row + 2}"] [role=gridcell][aria-colindex="${col + 2}"]`)
  const marks = () => [...ui.container.querySelectorAll<HTMLElement>('[data-officeview-ui="stale-mark"]')]
  // D1 (an unmeasured GETPIVOTDATA shape, S3-T) keeps its saved value and is marked; B1, recomputed, is not.
  await waitFor(() => expect(gridcell(0, 3)?.getAttribute('aria-description')).toMatch(/Shows its saved value: it reads a changed pivot table/), { timeout: 10_000 })
  expect(gridcell(0, 1)?.getAttribute('aria-description') ?? '').not.toMatch(/changed pivot table/)
  expect(marks()).toHaveLength(1)
  expect(marks()[0]!.title).toBe(gridcell(0, 3)!.getAttribute('aria-description'))
  expect(marks()[0]!.getAttribute('aria-hidden')).toBe('true')
  // Over the paper, so a canvas token: the chrome accent is near-white in dark mode (restyle stage 2).
  expect(marks()[0]!.style.background).toBe('var(--ov-color-find-active)')
  // Back to the saved view, the mark goes with the notice.
  pickSheet(ui, 'Pivot')
  fireEvent.click(await ui.findByRole('button', { name: 'Filter and sort Region' }, { timeout: 10_000 }))
  fireEvent.click(within(await ui.findByRole('dialog', { name: 'Region' })).getByRole('button', { name: 'Reset to saved view' }))
  pickSheet(ui, 'Formulas')
  await waitFor(() => expect(marks()).toHaveLength(0), { timeout: 10_000 })
  expect(gridcell(0, 3)?.getAttribute('aria-description') ?? '').not.toMatch(/changed pivot table/)
}, 60_000)

it('a saved-values-only workbook keeps its formulas as saved after a pivot change, with the sheet notice and no false error', async () => {
  const doc = await load()
  markSavedValuesOnly(doc)
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  await filterRegion(ui, 'West')
  await waitFor(() => expect(statusText(ui.container)).toMatch(/Pivot table changed \(view only; the file is unchanged\)\./), { timeout: 10_000 })
  await new Promise(resolve => setTimeout(resolve, 200))
  expect(statusText(ui.container)).not.toMatch(/Some formulas that depend on this pivot/)
  expect(value(doc, 'B1')).toBeCloseTo(222603.36, 6)
  // The pivot's sheet says so once, as the paged path does (S3-S): the workbook has formulas outside its pivots.
  expect(statusText(ui.container)).toMatch(/Formulas outside this pivot still show saved values \(this workbook shows saved formula values only\)\./)
}, 60_000)

// ---- readers the engine cannot follow, and reads across sheets ---------------------------------------------------
async function hideItem(doc: XlsxDocument, item: string) {
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  fireEvent.click(ui.getByRole('button', { name: 'Filter and sort Region' }))
  const list = await ui.findByRole('dialog', { name: 'Region' })
  fireEvent.click(within(list).getByRole('checkbox', { name: item }))
  fireEvent.click(within(list).getByRole('button', { name: 'OK' }))
  await waitFor(() => expect(value(doc, 'B1')).not.toBe(222603.36000000004), { timeout: 10_000 })
  return ui
}

async function showFormulaSheet(ui: ReturnType<typeof render>) {
  const selector = ui.getByRole('combobox', { name: 'Worksheet' }) as HTMLSelectElement
  fireEvent.change(selector, { target: { value: '3' } })
  await waitFor(() => expect(selector.value).toBe('3'))
}

it('a cell on another sheet at coordinates inside the pivot rectangle reads its own sheet, not the pivot overlay', async () => {
  // Formulas!K1 = Pivot!B6 + Data!E6 (Data!E6 is an input cell; (row 5, col 4) is inside the pivot's A3:I24).
  const doc = await patchedSeed([{ row: 1, formula: 'Pivot!B6+Data!E6', cached: 0 }])
  const dataE6 = doc.sheets.find(s => s.name === 'Data')!.rows.flatMap(r => r.cells).find(c => c.ref === 'E6')!.value as number
  await hideItem(doc, 'East')
  await waitFor(() => expect(value(doc, 'B11')).not.toBe(11204.24), { timeout: 10_000 })
  expect(value(doc, 'K1')).toBeCloseTo((value(doc, 'B11') as number) + dataE6, 6)
}, 30_000)

it('S3-T: an unmeasured GETPIVOTDATA keeps its saved value with the notice, until the reset', async () => {
  const doc = await patchedSeed([{ row: 1, formula: 'GETPIVOTDATA("Sum of Sales",Pivot!$A$3,"Channel","Web")', cached: 5 }])
  const ui = await hideItem(doc, 'West')
  await waitFor(() => expect(value(doc, 'B1')).toBeCloseTo(161104.2, 6), { timeout: 10_000 })
  expect(value(doc, 'K1')).toBe(5) // retained, as S3-T requires
  await showFormulaSheet(ui)
  await waitFor(() => expect(statusText(ui.container)).toMatch(/saved values/i)) // ... and flagged stale, as S3-T requires
  fireEvent.change(ui.getByRole('combobox', { name: 'Worksheet' }), { target: { value: '2' } })
  await waitFor(() => expect((ui.getByRole('combobox', { name: 'Worksheet' }) as HTMLSelectElement).value).toBe('2'))
  fireEvent.click(ui.getByRole('button', { name: 'Filter and sort Region' }))
  const region = await ui.findByRole('dialog', { name: 'Region' })
  fireEvent.click(within(region).getByRole('button', { name: 'Reset to saved view' }))
  await waitFor(() => expect(statusText(ui.container)).not.toMatch(/saved values/i))
}, 30_000)

it('S3-Z: an INDIRECT into the pivot keeps its saved value with the notice', async () => {
  const doc = await patchedSeed([{ row: 1, formula: 'INDIRECT("Pivot!B6")', cached: 11204.24 }])
  const ui = await hideItem(doc, 'East')
  await waitFor(() => expect(value(doc, 'B11')).not.toBe(11204.24), { timeout: 10_000 }) // =Pivot!B6 followed
  await showFormulaSheet(ui)
  await waitFor(() => expect(/saved values/i.test(statusText(ui.container))).toBe(true))
  expect(value(doc, 'K1')).toBe(11204.24)
}, 30_000)

// ---- a commit after the load-time evaluation ----------------------------------------------------------------------
it('a cell the host added after the load does not stop a commit from recomputing its dependents', async () => {
  const doc = await patchedSeed([])
  // A change in a sheet's row or cell count after the last full evaluation (here: a blank cell), not announced.
  doc.sheets.find(s => s.name === 'Data')!.rows[0]!.cells.push({ ref: 'Z1', col: 25, row: 0, value: null, styleIndex: 0 } as never)
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  fireEvent.click(await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 }))
  await ui.findByRole('button', { name: 'Expand East (Region)' }, { timeout: 10_000 })
  await waitFor(() => expect(value(doc, 'B3')).toBe('#REF!'), { timeout: 10_000 }) // Excel gpd-collapse-item
  expect(statusText(ui.container)).not.toMatch(/may still show saved values/i)
}, 30_000)

it('a dependent recompute that fails leaves the change installed and says some formulas may still show saved values', async () => {
  const doc = await patchedSeed([])
  const ui = render(<InteractiveSheetDoc doc={doc} />)
  const collapse = await ui.findByRole('button', { name: 'Collapse East (Region)' }, { timeout: 10_000 })
  recompute.failNext = true
  fireEvent.click(collapse)
  await ui.findByRole('button', { name: 'Expand East (Region)' }, { timeout: 10_000 })
  await waitFor(() => expect(statusText(ui.container)).toMatch(/Some formulas that depend on this pivot may still show saved values\./), { timeout: 10_000 })
  expect(recompute.failNext).toBe(false)
  expect(value(doc, 'B3')).toBeCloseTo(9585.23, 6)   // its saved value, as the notice says
}, 30_000)
