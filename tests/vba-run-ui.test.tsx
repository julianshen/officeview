import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { fmt } from '../src/i18n/fmt'
import ja from '../src/i18n/locales/ja'
import { TextContext } from '../src/i18n/react'
import { EN } from '../src/i18n/say'
import { OfficePackage } from '../src/core/zip'
import { projectReader } from '../src/core/vba/access'
import { parseXlsx } from '../src/xlsx/parse'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { fixture, metadata } from './helpers/vba-fixture'

afterEach(cleanup)
const source = 'Sub Total()\r\nCells(1,1).Value = 3\r\nEnd Sub\r\nFunction Tax(ByVal n As Double) As Double\r\nTax = n * 2\r\nEnd Function'
async function mount(locked = false, moduleText = source) {
  const data = await asVariant(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 5 }, { ref: 'B1', formula: 'Tax(A1)', v: 10 }] }] }]),
    'xlsm', { signed: true, parts: { 'xl/vbaProject.bin': fixture(locked ? '' : metadata.replace('Document=Book/&H00000000', 'Module=Book'), 3, 1252, moduleText) } })
  const doc = await parseXlsx(await OfficePackage.load(data))
  const read = vi.fn(projectReader(doc)!)
  const ui = render(<MacroSheet doc={doc} read={read} title="Budget.xlsm">
    {(model, cursor) => <button onClick={() => cursor(0, 0, 1)}>B1 {model.sheets[0].rows[0].cells[1].value}</button>}
  </MacroSheet>)
  expect(read).not.toHaveBeenCalled()
  expect(ui.queryByText('Run once')).toBeNull()
  expect(ui.getByText(/Signature present, unverified/)).toBeTruthy()
  fireEvent.click(ui.getByText('Choose a macro'))
  return ui
}
it('only offers confirmed runs, invalidates stale choices and rejects synthetic clicks', async () => {
  const ui = await mount()
  const select = await ui.findByRole('combobox')
  expect(ui.queryByText('Book.Tax')).toBeNull()
  fireEvent.change(select, { target: { value: '0' } })
  expect(ui.getByText(/Budget.xlsm/)).toBeTruthy()
  expect(ui.getByText('Run once')).toBeTruthy()
  fireEvent.click(ui.getByText('B1 10'))
  expect(ui.queryByText('Run once')).toBeNull()
  fireEvent.change(select, { target: { value: '1' } })
  fireEvent.click(ui.getByText('Calculate this cell once'))
  await ui.findByText('MacroConsentError')
  expect(ui.getByText('B1 10')).toBeTruthy()
  expect(ui.queryByText('Reset to saved values')).toBeNull()
})
it('withholds controls from locked and indeterminate projects', async () => {
  const ui = await mount(true)
  await ui.findByText(/Unavailable/)
  expect(ui.queryByRole('combobox')).toBeNull()
})

it('discovers Variant functions with quoted parentheses but excludes parameterized Subs', async () => {
  const ui = await mount(false, [
    'Sub Bad(Optional ByVal note As String = "(none)")', 'End Sub',
    'Function Tax(ByVal n As Double, Optional ByVal note As String = "a""(b)") As Variant',
    'Tax = n', 'End Function',
  ].join('\r\n'))
  await ui.findByRole('combobox')
  fireEvent.click(ui.getByText('B1 10'))
  expect(await ui.findByText('Book.Tax')).toBeTruthy()
  expect(ui.queryByText('Book.Bad')).toBeNull()
  expect(ui.queryByText('Calculate this cell once')).toBeNull()
})

it.each(['ByRef n As Double', 'n As Double', 'ByVal n As Double, ByRef output As Double'])(
  'does not offer a reference parameter to a worksheet formula (%s)', async params => {
    const ui = await mount(false, [
      'Sub Safe()', 'End Sub',
      'Function Tax(' + params + ') As Double', 'Tax = n', 'End Function',
    ].join('\r\n'))
    await ui.findByRole('combobox')
    fireEvent.click(ui.getByText('B1 10'))
    expect(ui.getByText('Book.Safe')).toBeTruthy()
    expect(ui.queryByText('Book.Tax')).toBeNull()
  })

it('keeps argument boundaries, spaces and invisible characters legible before confirmation', async () => {
  const text = 'North  Branch\u200b, "West"\u202e'
  const bytes = await asVariant(await buildXlsx([{ name: 'Order  Lines', rows: [{ r: 1, cells: [
    { ref: 'A1', t: 'str', v: text },
    { ref: 'B1', formula: 'JoinText(A1,"North Branch","\\u200b","מחיר")', t: 'str', v: '0\u00a07' },
  ] }] }]), 'xlsm', { parts: { 'xl/vbaProject.bin': fixture(metadata.replace('Document=Book/&H00000000', 'Module=Book'),
    3, 1252, 'Function JoinText(ByVal a As String, ByVal b As String, ByVal c As String, ByVal d As String) As String\r\nJoinText = a & b & c & d\r\nEnd Function') } })
  const doc = await parseXlsx(await OfficePackage.load(bytes))
  const view = <MacroSheet doc={doc} read={projectReader(doc)!} title="North  Branch.xlsm">
    {(_, move) => <button onClick={() => move(0, 0, 1)}>Select B1</button>}
  </MacroSheet>
  const ui = render(<TextContext.Provider value={EN}>{view}</TextContext.Provider>)
  fireEvent.click(ui.getByText('Choose a macro'))
  const select = await ui.findByRole('combobox')
  fireEvent.click(ui.getByText('Select B1'))
  fireEvent.change(select, { target: { value: '0' } })
  expect(ui.getByText('Calculate this cell once')).toBeTruthy()
  const call = ui.getByText(/^Call:/).closest('p')!
  const args = Array.from(call.querySelectorAll('bdi'))
  expect(args.map(a => a.textContent)).toEqual([
    '"North  Branch\\u200b, \\"West\\"\\u202e"', '"North Branch"', '"\\\\u200b"', '"מחיר"',
  ])
  expect(args.map(a => JSON.parse(a.textContent!))).toEqual([text, 'North Branch', '\\u200b', 'מחיר'])
  expect(ui.getByText(/^Saved value:/).closest('p')!.textContent).toBe('Saved value: "0\\u00a07"')
  for (const entry of [...args, ui.getByText('Order Lines'), ui.getByText('North Branch.xlsm')])
    expect(getComputedStyle(entry).whiteSpace).toBe('pre-wrap')
  const callText = call.textContent!.slice('Call: '.length)
  ui.rerender(<TextContext.Provider value={{ tag: 'ja', table: ja, f: fmt('ja') }}>{view}</TextContext.Provider>)
  expect(ui.getByText(/^呼び出し:/).closest('p')!.textContent).toBe('呼び出し: ' + callText)
  expect(ui.getByText(/^保存された値:/).closest('p')!.textContent).toBe('保存された値: "0\\u00a07"')
  expect(ui.getByText('このセルを 1 回だけ計算')).toBeTruthy()
  expect(doc.sheets[0].rows[0].cells[0].value).toBe(text)
})
