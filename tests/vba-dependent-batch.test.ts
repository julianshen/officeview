import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { ChainOp, Wire, type Value } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { batchTargets, planChain } from '../src/xlsx/vba/chain'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'

const book = buildXlsx([
  { name: 'Data', rows: [{ r: 1, cells: [
    { ref: 'A1', v: 4 }, { ref: 'B1', v: -1, formula: 'A1*2' },
    { ref: 'C1', v: -2, formula: 'B1+1' }, { ref: 'D1', v: -3, formula: 'B1-1' },
    { ref: 'E1', v: -4, formula: 'A1/2' }, { ref: 'F1', v: 7, formula: '2+5' },
    { ref: 'G1', v: 8, formula: 'Fee(A1)' }, { ref: 'H1', v: 9, formula: 'RAND()+A1' },
    { ref: 'I1', v: 10, formula: "'Order Lines'!B1+A1" }, { ref: 'J1', v: 11, formula: 'K1+A1' },
    { ref: 'K1', v: 12, formula: 'J1' }, { ref: 'L1', v: 13, formula: 'F1+A1' },
  ] }] },
  { name: 'Order Lines', rows: [{ r: 1, cells: [{ ref: 'A1', v: 5 },
    { ref: 'B1', v: -1, formula: 'A1+Data!A1' }] }] },
]).then(b => asVariant(b, 'xlsm'))

function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(4096))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
function results(...values: Value[]) {
  return wire(w => { w.write(values.length); for (const value of values) w.scalar(value) })
}
async function fixture() {
  const snap = new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await book)))
  const { overlay } = snap.accept(wire(w => {
    w.write(0); w.scalar(null); w.write(1)
    w.write(0); w.write(0); w.write(0); w.scalar(8)
  }), new Map())
  return { snap, overlay, review: (text: string) => snap.reviewBatch(0, text, overlay) }
}

describe('dependent formula batches', () => {
  it('encodes shared prerequisites once and names every requested output in topological order', async () => {
    const { snap, overlay, review } = await fixture()
    const plan = review(' $c$1:D1, e1 ')
    expect(plan).toMatchObject({ dependent: true, addresses: ['B1','C1','D1','E1'],
      outputs: ['C1','D1','E1'], edited: ['A1'], functions: [] })
    const r = wire(plan.encode)
    expect([r.uint(), r.uint(), r.uint(), r.uint(), r.uint()]).toEqual([4,3,1,2,3])
    expect([r.uint(), r.uint(), r.value()]).toEqual([3, ChainOp.Number, 8])
    const next = plan.accept(results(16,17,15,4)).overlay
    expect(snap.view(next).sheets[0].rows[0].cells.slice(0,6).map(c => c.value)).toEqual([8,16,17,15,4,7])
    expect(overlay.size).toBe(1)
    expect(review('C1,B1').outputs).toEqual(['B1','C1'])
    // A cached formula result in the overlay never becomes a new source edit.
    expect(() => snap.reviewBatch(0,'B1,C1',new Map([...next].filter(([, cell]) => cell.col !== 0)))).toThrow('no edited input')
  })
  it('discloses cross-sheet inputs and refuses bad final values or trailing bytes atomically', async () => {
    const { overlay, review } = await fixture()
    const plan = review('E1,I1')
    expect(plan).toMatchObject({
      outputs: ["'Data'!E1", "'Data'!I1"], addresses: ["'Data'!E1", "'Order Lines'!B1", "'Data'!I1"],
      edited: ["'Data'!A1"], references: ["'Data'!A1", "'Order Lines'!A1"],
    })
    for (const reply of [results(4,13), results(4,13,21,22), results(4,13,'21'), results(4,13,null),
      results(4,13,false), wire(w => { w.write(3); w.scalar(4); w.scalar(13); w.scalar(21); w.write(0) })]) {
      expect(() => plan.accept(reply)).toThrow()
      expect(overlay.size).toBe(1)
    }
  })
  it.each([
    ['C1,F1','no edited input'], ['L1,F1','no edited input'], ['C1,G1','function'],
    ['C1,H1','volatile formula'], ['C1,J1','formula cycle'], ['A1,B1','target formula'],
    ['C1:D1,$D$1','duplicate output'], ['B1,XFD1048576','target formula'],
  ])('rejects the complete review for %s', async (list, reason) => {
    const { review } = await fixture()
    expect(() => review(list)).toThrow(reason)
  })
  it.each(['','A1','A1,','C1:B1','A1:B1:B2','Data!A1,B1','A1:A0','A1:XFE2','A1,+B1',
    'B1,B1048577','A1:XFD1048576','A1:A128,B1',' '.repeat(2048)+'B1,C1'])('bounds the output list (%#)', text => {
    expect(() => batchTargets(0,text)).toThrow()
  })
  it('counts cached precedents and their nested expressions at every reference depth', () => {
    function plan(list: string, leaf: string) {
      const [first, ...rest] = batchTargets(0, list)
      return planChain(first!, cell => cell.col ? { value: 0, formula: cell.row ? 'B' + cell.row : leaf }
        : { value: 1, edited: true }, () => undefined, undefined, undefined, undefined, undefined, true, rest)
    }
    for (const list of ['B1,B32', 'B32,B1']) {
      expect(plan(list, 'A1').cells).toHaveLength(32)
      for (const leaf of ['(A1)', '-A1', 'SUM(A1:A1)'])
        expect(() => plan(list, leaf)).toThrow('recursion depth')
    }
    for (const list of ['B1,B33', 'B33,B1', 'B1:B33'])
      expect(() => plan(list, 'A1')).toThrow('recursion depth')
  })
  it('shares one formula and call budget across independent roots', () => {
    const plan = (n: number, formula: string) => {
      const [first,...rest] = batchTargets(0,'B1:B'+n)
      return planChain(first!, cell => cell.col ? { value: 0, formula } : { value: 1, edited: true },
        () => undefined, undefined, undefined, undefined, undefined, true, rest)
    }
    expect(plan(128, 'A1').cells).toHaveLength(128)
    expect(plan(32, 'ROUND(A1,1)').cells).toHaveLength(32)
    expect(() => plan(33, 'ROUND(A1,1)')).toThrow('calls')
    expect(() => plan(128, 'A1+1+1+1+1+1+1+1+1')).toThrow('total ops')
  })
})
