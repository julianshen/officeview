import { afterEach, expect, it, vi, type Mock } from 'vitest'
import { act, cleanup, fireEvent, render, type RenderResult } from '@testing-library/react'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { parseXmlOrdered } from '../src/core/xml'
import { MAX_PROJECT } from '../src/core/vba/compound'
import type { ProjectReader } from '../src/core/vba/access'
import { OfficePackage } from '../src/core/zip'
import { bindButtons } from '../src/xlsx/vba/bindings'
import { parseXlsx } from '../src/xlsx/parse'
import type { ScrollWindow } from '../src/xlsx/view/contracts'
import type { ViewportSize } from '../src/xlsx/view/scrollWindow'
import { fixture, metadata } from './helpers/vba-fixture'
import { businessWorkbook } from './helpers/vba-workbook'

afterEach(cleanup)

const code = 'Sub Total()\r\nCells(1,1).Value = 7\r\nEnd Sub\r\nSub Clear()\r\nCells(1,1).Value = 9\r\nEnd Sub\r\nFunction Tax(ByVal n As Double) As Double\r\nTax = n * 3\r\nEnd Function'
const project = (text: string, identity = 'Module=Book') => fixture(metadata.replace('Document=Book/&H00000000', identity), 3, 1252, text)
const genuine = project(code)
const locked = fixture('', 3, 1252, code)
const ambiguous = project(code, 'Module=Book\r\nClass=Book')
const duplicated = project(code.replace('End Sub\r\nFunction Tax', 'End Sub\r\nPublic Function Clear() As Boolean\r\nClear = True\r\nEnd Function\r\nFunction Tax'))
const unavailable = /Unavailable\. Check workbook restrictions/
const unsupported = 'MacroUnsupportedError (missing or ambiguous button binding)'
const viewport: ViewportSize = { width: 800, height: 600 }
const scroll: ScrollWindow = { logicalOrigin: { x: 0, y: 0 }, physicalPosition: { x: 0, y: 0 }, physicalExtent: { width: 800, height: 600 }, zoom: 1, deviceScale: 1 }

function deferred<T>() {
  let resolve!: (value: T) => void
  let reject!: (reason: unknown) => void
  const promise = new Promise<T>((done, fail) => { resolve = done; reject = fail })
  return { promise, resolve, reject }
}
const settle = () => act(async () => { await Promise.resolve() })
const review = (ui: RenderResult, label: string) => ui.getByRole('button', { name: 'Review macro for ' + label })
const consent = (ui: RenderResult, name: string) => ui.getByText((_, element) => element?.tagName === 'P' && element.textContent === 'Budget.xlsm · Data · ' + name)
const superseded = (ui: RenderResult) => {
  fireEvent.click(ui.getByText('Choose a macro'))
  fireEvent.click(ui.getByText('B1 10'))
  fireEvent.click(ui.getByText('Choose a macro'))
}

async function mount(read: Mock<ProjectReader>, extraButtons = false) {
  const doc = await parseXlsx(await OfficePackage.load(await businessWorkbook()))
  if (extraButtons) for (const [id, name] of [['Audit', '[0]!Tax'], ['Mismatch', 'Other.Clear']])
    bindButtons(doc.sheets[0], parseXmlOrdered(`<xml xmlns="urn:schemas-microsoft-com:vml"><shape id="${id}" style="position:absolute;margin-left:10pt;margin-top:100pt;width:60pt;height:20pt"><ClientData xmlns="urn:schemas-microsoft-com:office:excel" ObjectType="Button"><FmlaMacro>${name}</FmlaMacro></ClientData></shape></xml>`))
  const ui = render(<MacroSheet doc={doc} read={read} title="Budget.xlsm">
    {(model, cursor, layer) => <>{layer?.(0, scroll, viewport)}
      <button onClick={() => cursor(0, 0, 1)}>B1 {model.sheets[0].rows[0].cells[1].value}</button></>}
  </MacroSheet>)
  expect(read).not.toHaveBeenCalled()
  expect(review(ui, 'Submit')).toBeTruthy()
  return ui
}

it.each<[string, string, string[]]>([
  ['navigation', 'B1 10', ['Book.Total', 'Book.Clear', 'Book.Tax']],
  ['cancellation', 'Cancel', ['Book.Total', 'Book.Clear']],
])('grants nothing from a discovery read that settles after %s and honours only a fresh request', async (_, interrupt, offered) => {
  const stale = deferred<Uint8Array>(), fresh = deferred<Uint8Array>()
  const read = vi.fn<ProjectReader>().mockReturnValueOnce(stale.promise).mockReturnValueOnce(fresh.promise)
  const ui = await mount(read)
  fireEvent.click(review(ui, 'New order'))
  expect(read).toHaveBeenCalledTimes(1)
  expect(read).toHaveBeenCalledWith(MAX_PROJECT)
  fireEvent.click(review(ui, 'Submit'))
  expect(read).toHaveBeenCalledTimes(1)
  fireEvent.click(ui.getByText(interrupt))
  const settled = ui.getByRole('status').textContent
  stale.resolve(genuine)
  await settle()
  expect(ui.getByRole('status').textContent).toBe(settled)
  expect(ui.queryByRole('combobox')).toBeNull()
  expect(ui.queryByText('Run once')).toBeNull()
  fireEvent.click(ui.getByText('Choose a macro'))
  expect(read).toHaveBeenCalledTimes(2)
  fresh.resolve(genuine)
  const select = await ui.findByRole('combobox')
  if (!(select instanceof HTMLSelectElement)) throw new Error('Missing procedure list')
  expect([...select.options].map(option => option.textContent)).toEqual(['Choose a procedure or select a formula cell', ...offered])
  expect(select.value).toBe('')
  expect(ui.queryByText('Run once')).toBeNull()
})

it('keeps the newest project verdict when an older read settles late in either direction', async () => {
  const older = deferred<Uint8Array>(), newer = deferred<Uint8Array>()
  const refused = await mount(vi.fn<ProjectReader>().mockReturnValueOnce(older.promise).mockReturnValueOnce(newer.promise))
  superseded(refused)
  newer.resolve(ambiguous)
  await refused.findByText(unavailable)
  older.resolve(genuine)
  await settle()
  expect(refused.getByText(unavailable)).toBeTruthy()
  expect(refused.queryByRole('combobox')).toBeNull()
  expect(refused.queryByText('Run once')).toBeNull()
  refused.unmount()

  const late = deferred<Uint8Array>(), current = deferred<Uint8Array>()
  const granted = await mount(vi.fn<ProjectReader>().mockReturnValueOnce(late.promise).mockReturnValueOnce(current.promise))
  superseded(granted)
  current.resolve(genuine)
  await granted.findByRole('combobox')
  late.reject(new Error('Project locked or protection unknown.'))
  await settle()
  expect(granted.getByRole('combobox')).toBeTruthy()
  expect(granted.queryByText(unavailable)).toBeNull()
  expect(granted.queryByText('Run once')).toBeNull()
})

it.each<[string, Uint8Array]>([['locked', locked], ['ambiguous identity', ambiguous]])('withholds button consent from a %s project', async (_, bytes) => {
  for (const label of ['Submit', 'New order']) {
    const read = vi.fn<ProjectReader>().mockResolvedValue(bytes)
    const ui = await mount(read)
    fireEvent.click(review(ui, label))
    await ui.findByText(unavailable)
    expect(read).toHaveBeenCalledTimes(1)
    expect(ui.queryByRole('combobox')).toBeNull()
    expect(ui.queryByText('Run once')).toBeNull()
    expect(ui.getByText('Choose a macro')).toBeTruthy()
    ui.unmount()
  }
})

it('selects through a button only an unambiguous local Sub and withdraws it on navigation', async () => {
  const read = vi.fn<ProjectReader>().mockResolvedValue(genuine)
  const ui = await mount(read, true)
  fireEvent.click(review(ui, 'New order'))
  await ui.findByText('Run once')
  expect(consent(ui, 'Book.Clear')).toBeTruthy()
  fireEvent.click(ui.getByText('B1 10'))
  expect(ui.queryByText('Run once')).toBeNull()
  for (const label of ['Mismatch', 'Audit']) {
    fireEvent.click(review(ui, label))
    await ui.findByText(unsupported)
    expect(ui.queryByText('Run once')).toBeNull()
    expect(ui.getByRole('combobox')).toHaveProperty('value', '')
    fireEvent.click(review(ui, 'Submit'))
    await ui.findByText('Run once')
    expect(consent(ui, 'Book.Total')).toBeTruthy()
    expect(ui.queryByText(unsupported)).toBeNull()
  }
  expect(read).toHaveBeenCalledTimes(1)
  ui.unmount()
  const twin = await mount(vi.fn<ProjectReader>().mockResolvedValue(duplicated), true)
  fireEvent.click(review(twin, 'New order'))
  await twin.findByText(unsupported)
  expect(twin.queryByText('Run once')).toBeNull()
  expect(twin.getByRole('combobox')).toHaveProperty('value', '')
})

it('offers a formula function declared As Integer only after project discovery', async () => {
  const read = vi.fn<ProjectReader>().mockResolvedValue(project(code.replace(/As Double/g, 'As Integer')))
  const ui = await mount(read)
  fireEvent.click(ui.getByText('B1 10'))
  fireEvent.click(ui.getByText('Choose a macro'))
  expect(await ui.findByRole('option', { name: 'Book.Tax' })).toBeTruthy()
  expect(ui.queryByText('Run once')).toBeNull()
})
