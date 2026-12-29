import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { ChainOp, Wire, type Value } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { planChain } from '../src/xlsx/vba/chain'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { addr, makeWorkbook, sheetMap } from './helpers/vba-lookup-plan'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

const sheet = 1
const filter = { sheet: 0, top: 0, bottom: 3, left: 0, right: 1, hidden: [2] }
function plan(formula: string, precedent = 'SUBTOTAL(9,B2:B4)') {
  const get = makeWorkbook({
    0: { B2: { value: 10 }, B3: { value: 999 }, B4: { value: 20 }, E1: { value: -1, formula: precedent } },
    1: { A3: { value: 3 }, B3: { value: -2, formula } },
    2: { A1: { value: 30 } },
  })
  return planChain({ ...addr('B3'), sheet }, cell => {
    if (!cell.sheet && cell.row === 2) throw Error('hidden row was read')
    return get(cell)
  }, () => undefined, undefined, undefined, sheetMap({ "Jim's Data": 0, Dashboard: 1, Other: 2 }),
  undefined, true, [], filter)
}

const remote = "SUBTOTAL(109,'Jim''s Data'!$B$2:$B$4)"
it('uses the source sheet for values and hidden rows, even when the dashboard row has the same index', () => {
  const result = plan(remote + '+A3')
  expect(result.externalInputs).toEqual([addr('B2'), addr('B4')])
  expect(result.cells[0].ops).toEqual([
    { kind: 'number', value: 10 }, { kind: 'ignored' }, { kind: 'number', value: 20 },
    { kind: 'range', first: addr('B2'), last: addr('B4') }, { kind: 'subtotal', code: 109 },
    { kind: 'number', value: 3 }, { kind: '+', final: true },
  ])
})
it('tracks filtered precedents, cycle checks and scoped hidden reads across sheets', () => {
  expect(plan("'Jim''s Data'!E1+A3").cells.map(c => c.cell)).toEqual([addr('E1'), { ...addr('B3'), sheet }])
  expect(() => plan("'Jim''s Data'!E1", 'Dashboard!B3')).toThrow('formula cycle')
  expect(() => plan("'Jim''s Data'!E1", 'B2*2')).toThrow('no filtered subtotal')
  expect(() => plan(remote + "+'Jim''s Data'!B3")).toThrow('filtered input')
  expect(() => plan(remote + '+Other!A1')).toThrow('filtered input')
})
it.each(['B2:B4', 'Other!B2:B4', "'Jim''s Data'!B1:B4", "'Jim''s Data'!B2:B3",
  "'Jim''s Data'!C2:C4", "'[Orders.xlsx]Data'!B2:B4", "'Jim''s Data'!B2:Dashboard!B4",
])('rejects an unverified or mismatched subtotal input %s', field => {
  expect(() => plan('SUBTOTAL(9,' + field + ')')).toThrow('MacroUnsupportedError')
})

function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(2048))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
const reply = (...values: Value[]) => wire(w => { w.write(values.length); for (const value of values) w.scalar(value) })
async function setup(hidden = [2], name = "Owner's Report", table = true) {
  const input = { B3: -2, C3: -3, D3: -4, E3: -5 }
  const bytes = await buildVbaCase({
    ...VBA_CASES.find(c => c.id === (table ? 'B16-ordinary' : 'B8-ordinary'))!,
    input: { A1: 'Amount', B1: 'Posted', A2: 1, B2: 11, A3: 2, B3: 999, A4: 1, B4: 19, E1: -1 },
    formulas: { E1: 'SUBTOTAL(9,B2:B4)' },
    lines: { name, input, formulas: { B3: 'SUBTOTAL(109,Orders[Posted])', C3: 'Data!E1*2',
      D3: 'SUBTOTAL(9,Data!B2:B4)', E3: 'Data!B2' }, outputs: [], expected: {} },
  })
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(bytes)))
  const { overlay } = snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(1); w.write(1); w.scalar(21)
    for (const n of [1,0,0,0,3,1,hidden.length,...hidden]) w.write(n)
  }), new Map())
  return { snapshot, overlay }
}
it('discloses both tabs and visible inputs and publishes all prerequisites in one transaction', async () => {
  const { snapshot, overlay } = await setup()
  const review = snapshot.reviewBatch(sheet, 'B3:D3', overlay)
  expect(review.inputs).toEqual(["'Data'!B2:B4"])
  expect(review.tableInputs).toEqual(["Orders[Posted] ('Data'!B2:B4)"])
  expect(review.references).toEqual(["'Data'!B2", "'Data'!B4"])
  expect(review.edited).toEqual(["'Data'!B2"])
  const names = ['B3','C3','D3'].map(c => "'Owner''s Report'!" + c)
  expect(review.outputs).toEqual(names)
  expect(review.addresses).toEqual([names[0], "'Data'!E1", ...names.slice(1)])
  expect(() => review.accept(reply(40,40,80,null))).toThrow()
  expect(overlay.size).toBe(1)
  const next = review.accept(reply(40,40,80,40)).overlay
  expect(next.size).toBe(5)
  expect(next.get('0/0/4')?.value).toBe(40)
  expect(next.get('1/2/2')?.value).toBe(80)
  expect(snapshot.filter(next)?.hidden).toEqual([2])
  expect(snapshot.clearFilter(next)).toEqual(overlay)
  expect(() => snapshot.reviewBatch(sheet,'B3:E3',next)).toThrow('no filtered subtotal')
  expect(() => snapshot.reviewChain({ ...addr('B3'), sheet },next,[])).toThrow('MacroProtectionError')
})
it('qualifies even an entirely hidden remote table and sends no values for hidden rows', async () => {
  const { snapshot, overlay } = await setup([1,2,3])
  const review = snapshot.reviewDependent({ ...addr('B3'), sheet },overlay)
  expect(review.addresses).toEqual(["'Owner''s Report'!B3"])
  expect(review.references).toEqual([])
  expect(review.inputs).toEqual(["'Data'!B2:B4"])
  const w = wire(review.encode)
  expect(Array.from({length: 10}, () => w.uint())).toEqual([
    1,5,ChainOp.Ignored,ChainOp.Ignored,ChainOp.Ignored,ChainOp.Range,3,1,ChainOp.Subtotal,109])
  w.done()
})
it('withholds table operations when sheet identities cannot be verified', async () => {
  await expect(setup([], 'Report\u200b')).rejects.toThrow('MacroProtectionError')
})
it('keeps same-sheet review on plain sheets when cross-sheet identities are unavailable', async () => {
  const { snapshot, overlay } = await setup([], 'Report\u200b', false)
  expect(() => snapshot.reviewDependent(addr('D3', sheet), overlay)).toThrow('sheet reference')
  expect(snapshot.reviewDependent(addr('E1'),overlay).addresses).toEqual(['E1'])
})

it('publishes calculated inputs only with the complete dashboard and restores the pre-filter view', async () => {
  const bytes = await buildVbaCase({
    ...VBA_CASES.find(c => c.id === 'B8-ordinary')!,
    input: { A1: 'Price', B1: 'Qty', C1: 'Total', A2: 1, B2: 3, C2: -1,
      A3: 500, B3: 9, C3: -2, A4: 8, B4: 5, C4: -3 },
    formulas: { C2: 'A2*B2', C3: '1/0', C4: 'A4*B4' },
    lines: { name: 'Dashboard', input: { A3: -21, B3: -22 },
      formulas: { A3: 'SUBTOTAL(109,Data!C2:C4)', B3: 'SUBTOTAL(101,Data!C2:C4)' },
      outputs: [], expected: {} },
  })
  const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(bytes)))
  const { overlay } = snapshot.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(1); w.write(0); w.scalar(2)
    for (const n of [1,0,0,0,3,2,1,2]) w.write(n)
  }), new Map())
  const review = snapshot.reviewBatch(sheet, 'A3:B3', overlay)
  expect(review.subtotalInputs).toEqual(["'Data'!C2", "'Data'!C4"])
  expect(review.references).toEqual(["'Data'!A2:B2", "'Data'!A4:B4"])
  expect(review.edited).toEqual(["'Data'!A2"])
  expect(review.addresses).toEqual([...review.subtotalInputs, "'Dashboard'!A3", "'Dashboard'!B3"])
  expect(review.outputs).toEqual(["'Dashboard'!A3", "'Dashboard'!B3"])
  expect(review.functions).toEqual([])
  for (const bad of [reply(6,40,46), reply(6,40,46,null), reply(6,40,46,23,0)])
    expect(() => review.accept(bad)).toThrow()
  expect(overlay.size).toBe(1)
  const next = review.accept(reply(6,40,46,23)).overlay
  expect([...next.values()].map(c => c.value)).toEqual([2,6,40,46,23])
  expect(next.has('0/2/2')).toBe(false)
  const again = snapshot.reviewDependent(addr('A3', sheet), next)
  expect(again.addresses).toEqual([...review.subtotalInputs, "'Dashboard'!A3"])
  const repeated = again.accept(reply(6,40,46)).overlay
  expect(snapshot.clearFilter(repeated)).toEqual(overlay)
})
