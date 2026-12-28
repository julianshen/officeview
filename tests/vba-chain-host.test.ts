import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { sheetCellCount, ChainOp, Wire, WRITTEN_TEXT, type Value } from '../src/worker/vba/wire'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

const fee = VBA_CASES.find(c => c.id === 'F13-ordinary')!
const target = { sheet: 0, row: 1, col: 4 }
const choices = [{ name: fee.entry, index: 0, fn: true }]
const previous: Overlay = new Map([['0/1/0', { ...target, col: 0, value: 20 }]])
async function workbook(settings = '') {
  const bytes = await buildVbaCase(fee)
  if (!settings) return parseXlsx(await OfficePackage.load(bytes))
  const zip = await JSZip.loadAsync(bytes)
  const part = 'xl/workbook.xml'
  const xml = await zip.file(part)!.async('string')
  zip.file(part, xml.replace('</workbook>', settings + '</workbook>'))
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(4096))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function reply(values: Value[], count = values.length) {
  return wire(w => {
    w.write(count)
    for (const v of values) w.scalar(v)
  })
}
describe('worksheet chain consent and output validation', () => {
  it('takes inputs from the overlay, recomputes stale formulas and publishes only the reviewed targets', async () => {
    const doc = await workbook()
    const snapshot = new WorkbookSnapshot(doc)
    const plan = snapshot.reviewChain(target, previous, choices)
    expect(plan.addresses).toEqual(['C2', 'D2', 'E2'])
    const r = wire(plan.encode)
    expect([r.uint(), r.uint()]).toEqual([3, 3])
    expect([r.uint(), r.value(), r.uint(), r.value(), r.uint()]).toEqual([ChainOp.Number, 20, ChainOp.Number, 10, ChainOp.Multiply])
    expect([r.uint(), r.uint(), r.uint(), r.uint(), r.uint(), r.text(), r.uint()]).toEqual([2, ChainOp.Ref, 0, ChainOp.Call, 0, 'AddFee', 1])
    expect([r.uint(), r.uint(), r.uint(), r.uint(), r.uint(), r.uint()]).toEqual([3, ChainOp.Ref, 0, ChainOp.Ref, 1, ChainOp.Add])
    r.done()
    const result = plan.accept(reply([200, 20, 220]))
    const view = snapshot.view(result.overlay)
    const row = view.sheets[0].rows[1].cells
    expect(row.map(c => c.value)).toEqual([20, 10, 200, 20, 220, 7, -99])
    expect(row[4].formula).toBe('SUM(C2:D2)')
    expect(doc.sheets[0].rows[1].cells.map(c => c.value)).toEqual([12, 10, -1, -1, -1, 7, -99])
    expect(previous.size).toBe(1)
    // Stale intermediate results can never become literal inputs.
    expect(snapshot.reviewChain(target, result.overlay, choices).addresses).toEqual(plan.addresses)
  })

  it.each(['MinIfs', 'MAXIFS', 'AverageIf', 'AverageIfs', 'Index', 'XLookup', 'SumProduct', 'Round', 'RoundUp', 'RoundDown', 'Average', 'Min', 'Max', 'Count'])('never dispatches %s as a direct VBA call', async name => {
    const doc = await workbook()
    doc.sheets[0].rows[1].cells[4].formula = name + '(A2,B2,10)'
    expect(new WorkbookSnapshot(doc).formula(target, previous)).toBeUndefined()
  })

  it('keeps saved text out of summary payloads and refuses ambiguous text from a Sub until reset', async () => {
    const item = VBA_CASES.find(c => c.id === 'F25-sparse')!
    const snapshot = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await buildVbaCase(item))))
    const review = (overlay: Overlay) => snapshot.reviewChain({ ...target, col: 5 }, overlay, [{ ...choices[0], name: item.entry }])
    const write = (previous: Overlay, value: Value) => snapshot.accept(wire(w => {
      w.write(0); w.scalar(null); w.write(1)
      w.write(0); w.write(1); w.write(0); w.scalar(value)
    }), previous).overlay
    function records(overlay: Overlay) {
      const sub = wire(w => snapshot.encode(w, overlay, 0))
      expect([sub.uint(), sub.uint(), sub.text()]).toEqual([1, 0, 'Data'])
      const cells = Array.from({ length: sheetCellCount(sub.uint()) }, () => [sub.uint(), sub.uint(), sub.uint(), sub.value()])
      sub.done()
      return cells
    }
    const overlay = write(new Map(), '7')
    expect(() => review(overlay)).toThrow('summary text')
    expect(records(overlay)).toContainEqual([2, 1, WRITTEN_TEXT, '7'])
    expect(records(overlay)).toContainEqual([4, 1, 0, 'pending'])
    for (const v of [7, null]) {
      const updated = write(overlay, v)
      expect(records(updated)).toContainEqual([2, 1, 0, v])
      expect(review(updated).inputs).toEqual(['A2:A5'])
    }
    const plan = review(new Map())
    expect(plan.inputs).toEqual(['A2:A5'])
    const r = wire(plan.encode)
    expect(r.uint()).toBe(5)
    for (let mode = 0; mode < 4; mode++) {
      expect([r.uint(), r.uint(), r.value()]).toEqual([6, ChainOp.Number, 0])
      expect([r.uint(), r.uint(), r.uint(), r.value()]).toEqual([ChainOp.Ignored, ChainOp.Ignored, ChainOp.Number, 10])
      expect([r.uint(), r.uint(), r.uint()]).toEqual([ChainOp.Range, 4, 1])
      expect([r.uint(), r.uint(), r.uint()]).toEqual([ChainOp.Summary, mode, 1])
    }
    expect(r.uint()).toBe(5)
    for (let i = 0; i < 4; i++) expect([r.uint(), r.uint()]).toEqual([ChainOp.Ref, i])
    expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([ChainOp.Call, 0, 'Report', 4])
    r.done()
  })

  it('identifies rounding modes by cell and preserves nested call order on the wire', async () => {
    const doc = await workbook()
    doc.sheets[0].rows[1].cells[4].formula = 'AddFee(ROUND(ROUNDUP(A2,2),1)+ROUNDDOWN(B2,0))'
    const plan = new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)
    expect(plan.rounding).toEqual([
      { fn: 'ROUNDUP', cells: ['E2'] }, { fn: 'ROUND', cells: ['E2'] }, { fn: 'ROUNDDOWN', cells: ['E2'] },
    ])
    const r = wire(plan.encode)
    expect([r.uint(), r.uint()]).toEqual([1, 10])
    for (const [inputs, mode] of [[[12, 2], 1], [[1], 0], [[10, 0], 2]] as const) {
      for (const value of inputs) expect([r.uint(), r.value()]).toEqual([ChainOp.Number, value])
      expect([r.uint(), r.uint()]).toEqual([ChainOp.Rounding, mode])
    }
    expect([r.uint(), r.uint(), r.uint(), r.text(), r.uint()]).toEqual([ChainOp.Add, ChainOp.Call, 0, 'AddFee', 1])
    r.done()
  })

  it('keeps each XLOOKUP miss policy with its own call in the review and the wire', async () => {
    const doc = await workbook()
    doc.sheets[0].rows[1].cells[4].formula =
      'AddFee(XLOOKUP(12,A2:A2,B2:B2)+_xlfn.XLOOKUP(13,A2:A2,B2:B2,0)+XLOOKUP(14,A2:A2,B2:B2,-1.25))'
    const plan = new WorkbookSnapshot(doc).reviewChain(target, new Map(), choices)
    expect(plan.xlookups).toEqual([{ cell: 'E2' }, { cell: 'E2', fallback: 0 }, { cell: 'E2', fallback: -1.25 }])
    expect(plan.inputs).toEqual(['A2', 'B2'])
    const r = wire(plan.encode)
    expect([r.uint(), r.uint()]).toEqual([1, 21])
    for (const [i, fallback] of [null, 0, -1.25].entries()) {
      expect([r.uint(), r.value()]).toEqual([ChainOp.Number, 12 + i])
      for (const input of [12, 10]) {
        expect([r.uint(), r.value(), r.uint(), r.uint(), r.uint()]).toEqual([ChainOp.Number, input, ChainOp.Range, 1, 1])
      }
      expect([r.uint(), r.value()]).toEqual([ChainOp.XLookup, fallback])
      if (i) expect(r.uint()).toBe(ChainOp.Add)
    }
    expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([ChainOp.Call, 0, 'AddFee', 1])
    r.done()
  })

  it('reads text keys from the reviewed overlay and still accepts only numeric results', async () => {
    const item = VBA_CASES.find(c => c.id === 'F19-ordinary')!
    const doc = await parseXlsx(await OfficePackage.load(await buildVbaCase(item)))
    const snapshot = new WorkbookSnapshot(doc)
    const key = { sheet: 0, row: 1, col: 2 }
    const overlay = new Map([['0/1/2', { ...key, value: 'sKu-2' }]])
    const review = () => snapshot.reviewChain({ ...target, col: 5 }, overlay, [{ index: 0, name: item.entry, fn: true }])
    const plan = review()
    expect(plan.hasTextLookup).toBe(true)
    expect(plan.textKeys).toEqual(['C2'])
    expect(plan.inputs).toEqual(['A2:A5', 'A2:B5'])
    const r = wire(plan.encode)
    expect([r.uint(), r.uint(), r.uint(), r.text()]).toEqual([3, 7, ChainOp.LookupText, 'sKu-2'])
    for (const key of ['SKU-1', 'SKU-2', 'SKU-3', 'SKU-4'])
      expect([r.uint(), r.text()]).toEqual([ChainOp.LookupText, key])
    expect([r.uint(), r.uint(), r.uint(), r.uint()]).toEqual([ChainOp.Range, 4, 1, ChainOp.Match])
    expect([r.uint(), r.uint(), r.text()]).toEqual([11, ChainOp.LookupText, 'sKu-2'])
    expect(() => plan.accept(reply([2, 20, '20']))).toThrow('MacroProtectionError')
    expect(overlay.size).toBe(1)
    expect(plan.accept(reply([2, 20, 20])).overlay.size).toBe(4)
    expect(overlay.size).toBe(1)
    overlay.set('0/1/2', { ...key, value: 'sku-*' })
    expect(review).toThrow('MacroUnsupportedError (lookup text)')
  })

  it('rejects partial, oversized, nonnumeric or trailing results without disturbing earlier actions', async () => {
    const snapshot = new WorkbookSnapshot(await workbook())
    const plan = snapshot.reviewChain(target, previous, choices)
    for (const w of [reply([1, 2]), reply([1, 2], 3), reply([1, 2, 3, 4]), reply([1, 2, 3, 4], 3),
      reply([1, 2, null]), reply([1, 2, true]), reply([1, 2, '3'])]) expect(() => plan.accept(w)).toThrow()
    expect(snapshot.view(previous).sheets[0].rows[1].cells.map(c => c.value)).toEqual([20, 10, -1, -1, -1, 7, -99])
  })

  it('checks even the last date-styled result before publishing anything', async () => {
    const doc = await workbook()
    const last = doc.sheets[0].rows[1].cells[4]
    last.style = { ...last.style!, numFmtId: 14, formatCode: undefined }
    last.value = 1
    const plan = new WorkbookSnapshot(doc).reviewChain(target, previous, choices)
    for (const invalid of [60, 220.5]) expect(() => plan.accept(reply([200, 20, invalid]))).toThrow('MacroProtectionError')
    expect(last.value).toBe(1)
    expect(previous.size).toBe(1)
  })

  it('refuses a missing, ambiguous, non-function or volatile entry', async () => {
    const doc = await workbook()
    const snapshot = new WorkbookSnapshot(doc)
    for (const options of [[], choices.concat(choices), [{ ...choices[0], fn: false }]])
      expect(() => snapshot.reviewChain(target, previous, options)).toThrow('MacroUnsupportedError')
    const cell = doc.sheets[0].rows[1].cells[3]
    cell.ca = true
    expect(() => snapshot.reviewChain(target, previous, choices)).toThrow('volatile formula')
    cell.ca = false
    cell.formula = 'RAND()'
    expect(() => snapshot.reviewChain(target, previous, [{ name: 'Rand', index: 0, fn: true }])).toThrow('volatile formula')
  })

  it.each(['0', 'false', 'invalid'])('refuses imprecise or unknown calculation settings %s', async flag => {
    const snapshot = new WorkbookSnapshot(await workbook('<calcPr fullPrecision="' + flag + '"/>'))
    expect(() => snapshot.reviewChain(target, previous, choices)).toThrow('workbook precision')
  })
  it.each([
    '<calcPr xmlns:x="urn:other" x:fullPrecision="1"/>',
    '<calcPr fullPrecision="1"/><calcPr fullPrecision="1"/>',
    '<extra><calcPr fullPrecision="1"/></extra>',
  ])('keeps direct actions independent of ambiguous precision metadata %s', async settings => {
    const doc = await workbook(settings)
    doc.sheets[0].rows[1].cells[3].formula = 'AddFee(A2)'
    const snapshot = new WorkbookSnapshot(doc)
    expect(() => snapshot.reviewChain(target, previous, choices)).toThrow('workbook precision')
    expect(snapshot.formula({ ...target, col: 3 }, previous)).toMatchObject({ name: 'AddFee', args: [20] })
  })
  it.each(['1', 'true'])('accepts explicit full precision %s', async flag => {
    const snapshot = new WorkbookSnapshot(await workbook('<calcPr fullPrecision="' + flag + '"/>'))
    expect(snapshot.reviewChain(target, previous, choices).addresses).toHaveLength(3)
  })
})
