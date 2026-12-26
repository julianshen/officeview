import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { OfficePackage } from '../src/core/zip'
import { projectReader } from '../src/core/vba/access'
import { parseXlsx } from '../src/xlsx/parse'
import { dispatchOnce } from '../src/worker/vba/host'
import { ChainOp, Wire } from '../src/worker/vba/wire'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

vi.mock('../src/worker/vba/host', () => ({ dispatchOnce: vi.fn() }))
afterEach(() => { cleanup(); vi.resetAllMocks() })

const sample = VBA_CASES.find(i => i.id === 'F15-ordinary')!
const choices = [{ name: sample.entry, fn: true, index: 0, rangeArgs: [true, false] }]
const target = { sheet: 0, row: 1, col: 2 }
async function open(arg: string) {
  const bytes = await buildVbaCase({
    ...sample, formulas: { ...sample.formulas, C2: 'NetDeposits(' + arg + ',B2)' },
    definedNames: [['Deposits', 'Data!$A$2:$A$4']],
  })
  return parseXlsx(await OfficePackage.load(bytes))
}

it.each([['A2', 'A2'], ['Deposits', 'A2:A4'], ['$A$4:$A$2', 'A2:A4']])(
  'requires review of %s as a read-only input, including a single cell', async (arg, address) => {
    const doc = await open(arg)
    const ui = render(<MacroSheet doc={doc} title="Batch" read={projectReader(doc)!}>
      {(_, move) => <button onClick={() => move(0, 1, 2)}>Select C2</button>}
    </MacroSheet>)
    const click = (name: string) => fireEvent.click(ui.getByRole('button', { name }))
    click('Select C2')
    click('Choose a macro')
    fireEvent.click(await ui.findByRole('button', { name: 'Review formula chain' }))
    expect(ui.getByText(/Read-only inputs/).textContent).toContain('Read-only inputs: ' + address + '.')
    expect(ui.queryByText('Calculate this cell once')).toBeNull()
    expect(ui.queryByRole('option', { name: 'Book.NetDeposits' })).toBeNull()
    expect(ui.getByText('Calculate chain once')).toBeTruthy()
    click('Select C2')
    expect(ui.queryByText('Calculate chain once')).toBeNull()
    expect(dispatchOnce).not.toHaveBeenCalled()
  },
)

it('sends current numbers and shape only, recomputes prerequisites and leaves input addresses host-side', async () => {
  const doc = await open('Deposits')
  const cells = doc.sheets[0].rows
  cells.find(r => r.index === 2)!.cells[0].formula = 'A2*2'
  const snapshot = new WorkbookSnapshot(doc)
  const overlay = new Map([['0/1/0', { sheet: 0, row: 1, col: 0, value: 4 }]])
  const review = snapshot.reviewChain(target, overlay, choices)
  expect(review.inputs).toEqual(['A2:A4'])
  expect(review.addresses).toEqual(['A3', 'C2'])
  const w = new Wire(new Uint8Array(512))
  review.encode(w)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint()]).toEqual([2, 3])
  expect([r.uint(), r.value(), r.uint(), r.value(), r.uint()]).toEqual([ChainOp.Number, 4, ChainOp.Number, 2, ChainOp.Multiply])
  expect(r.uint()).toBe(6)
  expect([r.uint(), r.value(), r.uint(), r.uint(), r.uint(), r.value()]).toEqual([ChainOp.Number, 4, ChainOp.Ref, 0, ChainOp.Number, 49])
  expect([r.uint(), r.uint(), r.uint(), r.uint(), r.value()]).toEqual([ChainOp.Range, 3, 1, ChainOp.Number, 20])
  expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([ChainOp.Call, 0, sample.entry, 2])
  r.done()
})

it('keeps the raw amount when a range input has currency formatting', async () => {
  const doc = await open('A2')
  const amount = doc.sheets[0].rows.find(r => r.index === 1)!.cells[0]
  amount.style = { ...amount.style!, numFmtId: 164, formatCode: '"$"#,##0.00' }
  amount.value = 1.234567
  const review = new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)
  const w = new Wire(new Uint8Array(512))
  review.encode(w)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint(), r.uint(), r.value()]).toEqual([1, 4, ChainOp.Number, 1.234567])
  expect([r.uint(), r.uint(), r.uint()]).toEqual([ChainOp.Range, 1, 1])
})

it('refuses a date-styled cell in the input and a stale scalar signature', async () => {
  const doc = await open('A2:A4')
  expect(() => new WorkbookSnapshot(doc).reviewChain(target, new Map(), [{ ...choices[0], rangeArgs: [] }])).toThrow('MacroUnsupportedError')
  const last = doc.sheets[0].rows.find(r => r.index === 3)!.cells[0]
  last.style = { ...last.style!, numFmtId: 14, formatCode: undefined }
  expect(() => new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)).toThrow('date cell')
})
