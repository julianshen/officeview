import { afterEach, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import JSZip from 'jszip'
import MacroSheet from '../src/components/xlsx/MacroSheet'
import { OfficePackage } from '../src/core/zip'
import { projectReader } from '../src/core/vba/access'
import { parseXlsx } from '../src/xlsx/parse'
import { dispatchOnce } from '../src/worker/vba/host'
import { ChainOp, Wire, type Value } from '../src/worker/vba/wire'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

vi.mock('../src/worker/vba/host', () => ({ dispatchOnce: vi.fn() }))
afterEach(() => { cleanup(); vi.resetAllMocks() })
const sample = VBA_CASES.find(i => i.id === 'F16-ordinary')!
const choices = [{ name: sample.entry, fn: true, index: 0, rangeArgs: [true] }]
const target = { sheet: 0, row: 1, col: 3 }
async function open(formula = sample.formulas.C2, name = 'Order Lines', edit?: (xml: string) => string) {
  const bytes = await buildVbaCase({ ...sample, formulas: { ...sample.formulas, C2: formula },
    lines: { ...sample.lines!, name } })
  if (!edit) return parseXlsx(await OfficePackage.load(bytes))
  const zip = await JSZip.loadAsync(bytes)
  const part = 'xl/workbook.xml'
  zip.file(part, edit(await zip.file(part)!.async('string')))
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(4096))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function reply(...values: Value[]) {
  return wire(w => {
    w.write(values.length)
    for (const value of values) w.scalar(value)
  })
}

it('uses current inputs and publishes a single complete overlay across both sheets', async () => {
  const doc = await open()
  const snapshot = new WorkbookSnapshot(doc)
  const previous: Overlay = new Map([['0/1/0', { ...target, col: 0, value: 20 }]])
  const plan = snapshot.reviewChain(target, previous, choices)
  expect(plan.references).toEqual(["'Data'!A2:A3", "'Order Lines'!B2:B3"])
  expect(plan.addresses).toEqual(["'Order Lines'!A2", "'Order Lines'!A3", "'Data'!C2", "'Data'!D2"])
  const r = wire(plan.encode)
  expect(r.uint()).toBe(4)
  for (const [price, qty] of [[20, 2], [10, 3]]) {
    expect([r.uint(), r.uint(), r.value(), r.uint(), r.value(), r.uint()])
      .toEqual([3, ChainOp.Number, price, ChainOp.Number, qty, ChainOp.Multiply])
  }
  expect([r.uint(), r.uint(), r.uint(), r.uint(), r.uint(), r.uint(), r.uint(), r.uint()])
    .toEqual([4, ChainOp.Ref, 0, ChainOp.Ref, 1, ChainOp.Range, 2, 1])
  expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([ChainOp.Call, 0, 'LineTotal', 1])
  expect([r.uint(), r.uint(), r.uint(), r.uint(), r.value(), r.uint()])
    .toEqual([3, ChainOp.Ref, 2, ChainOp.Number, 5, ChainOp.FinalAdd])
  r.done()
  for (const broken of [reply(40, 30, 70), reply(40, 30, 70, 'bad'), reply(40, 30, 70, 75, 80)])
    expect(() => plan.accept(broken)).toThrow()
  const { overlay } = plan.accept(reply(40, 30, 70, 75))
  expect([...overlay].map(([k, v]) => [k, v.value])).toEqual([
    ['0/1/0', 20], ['1/1/0', 40], ['1/2/0', 30], ['0/1/2', 70], ['0/1/3', 75],
  ])
  expect(previous.size).toBe(1)
  expect(doc.sheets[1].rows[0].cells[0].value).toBe(-2)
})

it('shows both sheets before confirmation and drops consent on navigation', async () => {
  const doc = await open()
  const ui = render(<MacroSheet doc={doc} read={projectReader(doc)!}>
    {(_, move) => <><button onClick={() => move(0, 1, 3)}>Output</button>
      <button onClick={() => move(1, 1, 0)}>Other sheet</button></>}
  </MacroSheet>)
  const click = (name: string) => fireEvent.click(ui.getByRole('button', { name }))
  click('Output')
  click('Choose a macro')
  fireEvent.click(await ui.findByRole('button', { name: 'Review formula chain' }))
  const text = ui.getByLabelText('Manual Excel macros').textContent
  expect(text).toContain("Output 'Data'!D2")
  expect(text).toContain("'Order Lines'!A2, 'Order Lines'!A3, 'Data'!C2, 'Data'!D2")
  expect(text).toContain("Cross-sheet references: 'Data'!A2:A3, 'Order Lines'!B2:B3")
  const addresses = [...ui.getByLabelText('Manual Excel macros').querySelectorAll('bdi[dir="ltr"]')]
  expect(addresses.map(el => el.textContent)).toContain("'Order Lines'!B2:B3")
  expect(addresses.every(el => (el as HTMLElement).style.whiteSpace === 'pre-wrap')).toBe(true)
  expect(ui.getByText('Calculate chain once')).toBeTruthy()
  click('Other sheet')
  expect(ui.queryByText('Calculate chain once')).toBeNull()
  expect(dispatchOnce).not.toHaveBeenCalled()
})

it('quotes apostrophes and qualifies outputs even with no cross-sheet numeric leaves', async () => {
  const doc = await open("LineTotal('Buyer''s Costs'!A2:A3)", "Buyer's Costs")
  for (const row of doc.sheets[1].rows) row.cells[0].formula = '3*2'
  const plan = new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)
  expect(plan.references).toEqual([])
  expect(plan.addresses[0]).toBe("'Buyer''s Costs'!A2")
  expect(plan.addresses.at(-1)).toBe("'Data'!D2")
})

it.each(['[Other.xlsx]Orders!A2', "'Order Lines'!A2:Data!A3", 'Unknown!A1', "'Data:Order Lines'!A2", 'Data!D2'])(
  'refuses %s before dispatch', async ref => {
    const doc = await open('LineTotal(' + ref + ')')
    expect(() => new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)).toThrow('MacroUnsupportedError')
  },
)

it.each(['name="Order Lines" xmlns="urn:foreign"', 'xmlns:x="urn:other" x:name="Order Lines"',
  'name="Order Lines" xmlns:x="urn:other" x:state="visible"'])('rejects uncertain sheet evidence %s', async attrs => {
  const doc = await open(undefined, undefined, xml => xml.replace('name="Order Lines"', attrs))
  expect(() => new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)).toThrow()
})

it.each(['\u034f', '\u3164', '\u2800', '\u00ad', '\u200b', '\u200c', '\u200d', '\u2060', '\ufeff', '\u00a0', '\u202e'])(
  'withholds sheets with invisible separators or controls (%j)', async sep => {
    const name = 'Order' + sep + 'Lines'
    const doc = await open("LineTotal('" + name + "'!B2:B3)", name)
    expect(() => new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)).toThrow('sheet reference')
  },
)

it('compresses horizontal reads without losing repeated spaces', async () => {
  const doc = await open("LineTotal('Order  Lines'!A2:B2)", 'Order  Lines')
  doc.sheets[1].rows[0].cells[0].formula = undefined
  const plan = new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)
  expect(plan.references).toEqual(["'Order  Lines'!A2:B2"])
})

it('keeps separated inputs distinct even on the same row', async () => {
  const doc = await open("LineTotal('Order Lines'!A2)+'Order Lines'!C2")
  for (const c of doc.sheets[1].rows[0].cells) c.formula = undefined
  const plan = new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)
  expect(plan.references).toEqual(["'Order Lines'!A2", "'Order Lines'!C2"])
})
