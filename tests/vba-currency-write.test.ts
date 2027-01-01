// A Currency written through Range.Value gives a General cell Excel's default
// currency format (measured in Excel for Mac 16.118, validation V58). The
// worker reports the cell, and the host keeps the format for later runs.
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant } from '../src/testdata/macro-fixtures'
import { parseXlsx } from '../src/xlsx/parse'
import { cellAmount } from '../src/worker/vba/currency'
import { WorkbookSnapshot, WRITTEN_CURRENCY_FORMAT, type Overlay } from '../src/xlsx/vba/overlay'
import { CURRENCY_CELL, CURRENCY_FORMAT, MOVED_TEXT, NUMBER_FORMAT, SORT_UNSAFE, sheetCellCount, Wire, type Value } from '../src/worker/vba/wire'

// A1 is General, B1 has the number format 0.00, C1 holds text and D1 a date.
async function load() {
  const zip = await JSZip.loadAsync(await asVariant(await buildXlsx([{
    name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: -1 }, { ref: 'B1', v: -1 }, { ref: 'C1', v: 'note' }, { ref: 'D1', v: 46000 }] }],
  }]), 'xlsm'))
  const styles = await zip.file('xl/styles.xml')!.async('string'), at = styles.indexOf('</cellXfs>')
  expect(styles.slice(styles.indexOf('<cellXfs'), at).split('<xf ').length - 1).toBe(3)
  const xf = (id: number) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
  zip.file('xl/styles.xml', styles.slice(0, at) + xf(2) + xf(14) + styles.slice(at))
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  zip.file('xl/worksheets/sheet1.xml', sheet.replace(/<c r="B1"(?: s="\d+")?/, '<c r="B1" s="3"').replace(/<c r="D1"(?: s="\d+")?/, '<c r="D1" s="4"'))
  return new WorkbookSnapshot(await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))))
}
type Patch = { col: number; value: Value; row?: number; currency?: boolean; from?: number }
function reply(patches: Patch[]) {
  const w = new Wire(new Uint8Array(1024))
  w.write(0)
  w.scalar(null)
  w.write(patches.length)
  for (const { row = 0, col, value, currency, from } of patches) {
    if (currency) w.write(CURRENCY_FORMAT)
    if (from !== undefined) { w.write(MOVED_TEXT); w.write(from) }
    w.write(0); w.write(row); w.write(col); w.scalar(value)
  }
  w.finish()
  return new Wire(w.bytes, true)
}
function flags(snapshot: WorkbookSnapshot, overlay: Overlay) {
  const w = new Wire(new Uint8Array(4096))
  snapshot.encode(w, overlay, 0)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint(), r.text()]).toEqual([1, 0, 'Data'])
  return Object.fromEntries(Array.from({ length: sheetCellCount(r.uint()) }, () => {
    const row = r.uint(), col = r.uint(), word = r.uint()
    r.value()
    return [String.fromCharCode(64 + col) + row, word]
  }))
}
const style = (snapshot: WorkbookSnapshot, overlay: Overlay, ref: string) =>
  snapshot.view(overlay).sheets[0].rows.flatMap(row => row.cells).find(cell => cell.ref === ref)?.style

describe('the amount a Currency leaves in a cell', () => {
  it.each([[71250n, 71300n], [-71250n, -71300n], [71350n, 71400n], [71249n, 71200n], [71251n, 71300n],
    [50n, 100n], [49n, 0n], [-49n, 0n], [12345678950n, 12345679000n], [1000000n, 1000000n],
  ])('rounds %s ten-thousandths to %s', (units, stored) => {
    expect(cellAmount(units)).toBe(stored)
  })
})

describe('the currency format a macro write leaves behind', () => {
  it('formats a General cell and a new cell, and tells the next run', async () => {
    const snapshot = await load()
    expect(flags(snapshot, new Map())).toEqual({ A1: 0, B1: NUMBER_FORMAT | SORT_UNSAFE, C1: 0, D1: 4 | NUMBER_FORMAT | SORT_UNSAFE })
    const { overlay } = snapshot.accept(reply([{ col: 0, value: 7.13, currency: true }, { row: 4, col: 0, value: -7, currency: true }]), new Map())
    for (const ref of ['A1', 'A5']) expect(style(snapshot, overlay, ref)).toMatchObject({ numFmtId: 7, formatCode: WRITTEN_CURRENCY_FORMAT })
    expect(style(snapshot, overlay, 'B1')).toMatchObject({ numFmtId: 2 })
    expect(snapshot.view(new Map()).sheets[0].rows[0].cells[0].style?.formatCode).toBeUndefined()
    const next = flags(snapshot, overlay)
    expect(next.A1).toBe(CURRENCY_CELL | NUMBER_FORMAT | SORT_UNSAFE)
    expect(next.A5).toBe(CURRENCY_CELL | NUMBER_FORMAT | SORT_UNSAFE)
  })

  it('keeps the format when a later run stores another value or clears the cell', async () => {
    const snapshot = await load()
    const first = snapshot.accept(reply([{ col: 0, value: 7.13, currency: true }]), new Map()).overlay
    for (const value of [1.5, 'text', null]) {
      const { overlay } = snapshot.accept(reply([{ col: 0, value }]), first)
      expect(overlay.get('0/0/0')).toMatchObject({ value, currency: true })
      expect(style(snapshot, overlay, 'A1')).toMatchObject({ formatCode: WRITTEN_CURRENCY_FORMAT })
      expect(flags(snapshot, overlay).A1 & (CURRENCY_CELL | NUMBER_FORMAT)).toBe(CURRENCY_CELL | NUMBER_FORMAT)
    }
  })

  it('accepts a plain write without the format', async () => {
    const snapshot = await load()
    const { overlay } = snapshot.accept(reply([{ col: 0, value: 7.125 }, { col: 1, value: 7.13 }]), new Map())
    expect(overlay.get('0/0/0')?.currency).toBeUndefined()
    expect(style(snapshot, overlay, 'A1')?.formatCode).toBeUndefined()
    expect(flags(snapshot, overlay)).toMatchObject({ A1: 0, B1: NUMBER_FORMAT | SORT_UNSAFE })
  })

  it('refuses the format on a cell that is not General, twice on one cell, or with moved text', async () => {
    const snapshot = await load()
    const refuses = (patches: Patch[], overlay: Overlay = new Map()) =>
      expect(() => snapshot.accept(reply(patches), overlay)).toThrow('MacroProtectionError')
    refuses([{ col: 1, value: 7.13, currency: true }])
    refuses([{ col: 3, value: 46001, currency: true }])
    refuses([{ row: 1, col: 2, value: 'note', currency: true, from: 0 }, { col: 2, value: null }])
    const { overlay } = snapshot.accept(reply([{ col: 0, value: 7.13, currency: true }]), new Map())
    refuses([{ col: 0, value: 8, currency: true }], overlay)
  })
})
