import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { Parser } from '../src/worker/vba/parser'
import { ChainOp, MOVED_TEXT, WRITTEN_TEXT, ROW_OPERATIONS_DISABLED, SORT_UNSAFE, Wire } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'

const parse = (method: string) => new Parser().module(new TextEncoder().encode('Sub Main()\n' + method + '\nEnd Sub'))
describe('statement-only worksheet arguments', () => {
  it.each([
    'Call Range("A1:B4").Sort(Range("A2"), xlAscending, Header:=xlYes)',
    'Range("A1:B4").Sort Key1:=Range("A2"), Order1:=xlDescending, Header:=xlNo',
    'Call Range("A1:B4").AutoFilter(Field:=2, Criteria1:="Paid")',
    'Range("A1:C5").Sort Key1:=Range("A2"), Order1:=xlAscending, Key2:=Range("B2"), Order2:=xlDescending, Header:=xlYes',
    'Call Range("A1:C5").Sort(Range("A2"), xlAscending, Key2:=Range("B2"), Order2:=xlDescending, Key3:=Range("C2"), Order3:=xlAscending, Header:=xlNo)',
    'Range("A1:B4").AutoFilter Field:=1, Criteria1:="Paid", Operator:=xlOr, Criteria2:="Due"',
    'ActiveSheet.ShowAllData',
    'With Range("A1:B4")\n.AutoFilter 1, "Paid"\nEnd With',
  ])('accepts %s', source => expect(() => parse(source)).not.toThrow())
  it.each([
    'Call F(name:=1)', 'x = F(name:=2)', 'Call Range("A1:B4").Sort(Range("A2"), xlAscending, xlYes)',
    'Range("A1:B4").Sort Range("A2"), xlAscending, Key2:=Range("B2")',
    'Call Range("A1:B4").Sort(Key1:=Range("A2"), xlAscending)',
    'Call Range("A1:B4").AutoFilter(Field:=2, Field:=1)',
    'Call Range("A1:B4").AutoFilter(1, Criteria1:=)', 'Call Range("A1:B4").AutoFilter(1, F(arg:=1))',
    'Range("A1:B4").AutoFilter Criteria1:="Paid", Field:=1',
    'Range("A1:B4").AutoFilter Field:=1, Criteria1:="Paid", Criteria2:="Due"',
    'Range("A1:B4").Sort Key1:=Range("A1"), Order1:=xlAscending, Order2:=xlDescending, Header:=xlYes',
    'Range("A1:B4").Sort Range("A1"), xlAscending, Key2:=Range("B1"), Order2:=xlAscending, Key2:=Range("B1"), Order2:=xlDescending, Header:=xlNo',
  ])('refuses %s', source => expect(() => parse(source)).toThrow())
})

const bytes = buildXlsx([{ name: 'Data', rows: [
  { r: 1, cells: [{ ref: 'A1', v: 'Amount' }] },
  { r: 2, cells: [{ ref: 'A2', v: 8 }, { ref: 'B2', v: -1, formula: 'A2*2' },
    { ref: 'C2', v: -2, formula: 'B2+1' }, { ref: 'D2', v: 4, formula: 'Fee(A2)' }] },
  { r: 4, cells: [{ ref: 'A4', v: 5 }, { ref: 'B4', v: -1, formula: 'A4*2' }] },
] }]).then(book => asVariant(book, 'xlsm'))
async function snapshot(extra = '') {
  const zip = await JSZip.loadAsync(await bytes)
  const path = 'xl/worksheets/sheet1.xml'
  zip.file(path, (await zip.file(path)!.async('string')).replace('</worksheet>', extra + '</worksheet>'))
  return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))))
}
function wire(fill: (w: Wire) => void) {
  const w = new Wire(new Uint8Array(2048))
  fill(w)
  w.finish()
  return new Wire(w.bytes, true)
}
const patch = (suffix: number[] = [], write = false) => wire(w => {
  w.write(0); w.scalar(null); w.write(Number(write))
  if (write) { w.write(0); w.write(1); w.write(0); w.scalar(12) }
  for (const number of suffix) w.write(number)
})
const rect = [1, 0, 0, 0, 3, 0]
const target = { sheet: 0, row: 1, col: 2 }
describe('filter overlays', () => {
  it.each([true, false])('hides rows including gaps, blocks further runs and resets (write=%s)', async write => {
    const snap = await snapshot()
    const { overlay } = snap.accept(patch([...rect, 2, 1, 2], write), new Map())
    expect(overlay.size).toBe(Number(write))
    const view = snap.view(overlay).sheets[0]
    expect(view.rows.filter(r => r.hidden).map(r => r.index)).toEqual([1, 2])
    expect(view.rows[1].cells[0].value).toBe(write ? 12 : 8)
    expect(snap.doc.sheets[0].rows.some(r => r.hidden)).toBe(false)
    expect(() => wire(w => snap.encode(w, overlay, 0))).toThrow('MacroProtectionError')
    expect(() => snap.reviewDependent(target, overlay)).toThrow('MacroProtectionError')
    expect(() => snap.accept(patch(), overlay)).toThrow('MacroProtectionError')
    // Clearing the filter keeps edits, and cannot change an already published view.
    const cleared = snap.clearFilter(overlay)
    expect(snap.filter(cleared)).toBeUndefined()
    expect(snap.filter(overlay)?.hidden).toEqual([1, 2])
    expect(snap.view(cleared).sheets[0].rows.some(row => row.hidden)).toBe(false)
    expect(snap.view(cleared).sheets[0].rows[1].cells[0].value).toBe(write ? 12 : 8)
    expect(() => wire(w => snap.encode(w, cleared, 0))).not.toThrow()
    expect(snap.clearFilter(cleared)).toBe(cleared)
    expect(snap.view(new Map())).toBe(snap.doc)
  })
  it('rejects malformed or oversized filters without committing a preceding edit', async () => {
    const snap = await snapshot(), empty = new Map()
    for (const bad of [[0], [2], [1, 5, 0, 0, 2, 0, 0], [1, 0, 0, 0, 4096, 0, 0], [1, 0, 0, 0, 1000, 7, 0],
      [1, 0, 0, 2, 3, 1, 0], [1, 0, 3, 0, 3, 0, 0], [1, 0, 0, 16384, 2, 16384, 0],
      [...rect, 1, 0], [...rect, 1, 4], [...rect, 2, 1, 1], [...rect, 2, 2, 1], [...rect, 0, 1], [...rect, 1]])
      expect(() => snap.accept(patch(bad, true), empty)).toThrow()
    expect(empty.size).toBe(0)
    expect(snap.doc.sheets[0].rows[1].cells[0].value).toBe(8)
  })
  it('distinguishes plain cells from styled cells and sheets with existing filters', async () => {
    const snap = await snapshot()
    const header = snap.doc.sheets[0].rows[0].cells[0]
    header.styleIndex = 2
    const r = wire(w => snap.encode(w, new Map(), 0))
    expect([r.uint(), r.uint(), r.text(), r.uint()]).toEqual([1, 0, 'Data', 7])
    expect([r.uint(), r.uint(), r.uint()]).toEqual([1, 1, SORT_UNSAFE])
    const filtered = await snapshot('<autoFilter ref="A1:A4"/>')
    const input = wire(w => filtered.encode(w, new Map(), 0))
    expect([input.uint(), input.uint(), input.text(), input.uint()]).toEqual([1, 0, 'Data', ROW_OPERATIONS_DISABLED + 7])
    expect(() => filtered.accept(patch([...rect, 0]), new Map())).toThrow('MacroProtectionError')
  })
})
it('reviews only a selected dependent closure, then validates the exact numeric reply before publishing', async () => {
  const snap = await snapshot()
  const { overlay } = snap.accept(patch([], true), new Map())
  expect(() => snap.reviewChain(target, overlay, [])).toThrow('no UDF')
  expect(() => snap.reviewDependent({ ...target, col: 3 }, overlay)).toThrow('function')
  expect(() => snap.reviewDependent({ ...target, row: 3, col: 1 }, overlay)).toThrow('no edited input')
  const plan = snap.reviewDependent(target, overlay)
  expect(plan).toMatchObject({ dependent: true, functions: [], addresses: ['B2', 'C2'], edited: ['A2'] })
  const stream = wire(plan.encode)
  expect([stream.uint(), stream.uint(), stream.uint(), stream.value()]).toEqual([2, 3, ChainOp.Number, 12])
  expect(() => plan.accept(wire(w => { w.write(2); w.scalar(24); w.scalar('25') }))).toThrow()
  expect(overlay.size).toBe(1)
  const next = plan.accept(wire(w => { w.write(2); w.scalar(24); w.scalar(25) })).overlay
  expect(snap.view(next).sheets[0].rows[1].cells.map(c => c.value)).toEqual([12, 24, 25, 4])
  expect(snap.view(overlay).sheets[0].rows[1].cells.map(c => c.value)).toEqual([12, -1, -2, 4])
})

describe('saved text moved by a sort', () => {
  const moves = (rows: [number, string, number?][]) => wire(w => {
    w.write(0); w.scalar(null); w.write(rows.length)
    for (const [row, text, from] of rows) {
      if (from !== undefined) { w.write(MOVED_TEXT); w.write(from) }
      w.write(0); w.write(row); w.write(0); w.scalar(text)
    }
  })
  async function labels() {
    const data = await asVariant(await buildXlsx([{ name: 'Data', rows: [
      { r: 1, cells: [{ ref: 'A1', v: 'West' }] },
      { r: 2, cells: [{ ref: 'A2', v: 'East' }] },
    ] }]), 'xlsm')
    return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(data)))
  }
  it('preserves origin over multiple runs but clears it on an ordinary overwrite', async () => {
    const snap = await labels()
    const first = snap.accept(moves([[0, 'East', 1], [1, 'West', 0]]), new Map()).overlay
    const next = snap.accept(moves([[0, 'West', 1], [1, 'East', 0]]), first).overlay
    const edited = snap.accept(moves([[1, 'East']]), next).overlay
    const r = wire(w => snap.encode(w, edited, 0))
    r.uint(); r.uint(); r.text(); r.uint()
    for (const expected of [0, WRITTEN_TEXT]) {
      r.uint(); r.uint()
      expect(r.uint() & WRITTEN_TEXT).toBe(expected)
      r.value()
    }
    r.done()
    expect(() => snap.accept(moves([[0, 'East', 1], [1, 'West', 0]]), edited)).toThrow('MacroProtectionError')
  })
  it('rejects fabricated, reused and undisturbed source rows before publishing', async () => {
    const snap = await labels()
    const old = new Map()
    for (const patches of [
      moves([[0, 'West', 1], [1, 'West', 0]]),
      moves([[0, 'West', 0], [1, 'West', 0]]),
      moves([[0, 'East', 1]]),
      moves([[0, 'West', 1048576]]),
    ]) expect(() => snap.accept(patches, old)).toThrow('MacroProtectionError')
    expect(old.size).toBe(0)
  })
})
