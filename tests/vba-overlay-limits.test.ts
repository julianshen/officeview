import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant } from '../src/testdata/macro-fixtures'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { Wire, type Value } from '../src/worker/vba/wire'

const CELLS = 10_000, BYTES = 2_097_152
// One sheet named Data: 8 workbook bytes, 8 sheet bytes and the name.
const HEADER = 20
const book = async () => asVariant(await buildXlsx([{
  name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 5 }, { ref: 'B1', v: 10, formula: 'Tax(A1)' }] }],
}]), 'xlsm')
const load = async (data: Uint8Array) => parseXlsx(await OfficePackage.load(data))
function reply(result: Value, changes: [number, number, number, Value][]) {
  const w = new Wire(new Uint8Array(64 * 1024))
  w.write(0)
  w.scalar(result)
  w.write(changes.length)
  for (const [s, r, c, v] of changes) { w.write(s); w.write(r); w.write(c); w.scalar(v) }
  w.finish()
  return new Wire(w.bytes, true)
}
const encode = (snapshot: WorkbookSnapshot, overlay: Overlay) => snapshot.encode(new Wire(new Uint8Array(BYTES * 2)), overlay, 0)

/** The admitted workbook with its one row replaced by a single column of values. */
async function column(values: Value[]) {
  const doc = await load(await book())
  doc.sheets[0].rows = values.map((value, row) => ({ index: row, cells: [{ row, col: 0, ref: `A${row + 1}`, value, styleIndex: 0 }] }))
  return new WorkbookSnapshot(doc)
}

describe('macro overlay limits cover the combined snapshot', () => {
  it('counts source cells and new cells together, and a replacement once', async () => {
    const snapshot = await column(Array(CELLS).fill(1))
    const { overlay } = snapshot.accept(reply(null, [[0, 0, 0, 2], [0, CELLS - 1, 0, 3]]), new Map())
    expect(() => encode(snapshot, overlay)).not.toThrow()
    // Replacing the same cell again still leaves the workbook at the limit.
    expect(() => snapshot.accept(reply(null, [[0, 0, 0, 4]]), overlay)).not.toThrow()
    expect(() => snapshot.accept(reply(null, [[0, 0, 1, 1]]), overlay)).toThrow('MacroLimitError')
    expect([...overlay.values()].map(change => change.value)).toEqual([2, 3])
  })

  it('accepts the last free cell and refuses the next one', async () => {
    const snapshot = await column(Array(CELLS - 1).fill(1))
    const { overlay } = snapshot.accept(reply(null, [[0, 0, 1, 1]]), new Map())
    expect(() => encode(snapshot, overlay)).not.toThrow()
    expect(() => snapshot.accept(reply(null, [[0, 0, 2, 1]]), overlay)).toThrow('MacroLimitError')
  })

  it('counts unchanged source text and the sheet header toward the byte limit', async () => {
    const text = 'x'.repeat(32_768), count = 63
    const snapshot = await column(Array(count).fill(text))
    const free = BYTES - HEADER - count * (20 + text.length) - 20
    const { overlay } = snapshot.accept(reply(null, [[0, 0, 1, 'y'.repeat(free)]]), new Map())
    expect(() => encode(snapshot, overlay)).not.toThrow()
    expect(() => snapshot.accept(reply(null, [[0, 0, 1, 'y'.repeat(free + 1)]]), new Map())).toThrow('MacroLimitError')
    // A shorter replacement gives its bytes back.
    const smaller = snapshot.accept(reply(null, [[0, 0, 0, 'x'], [0, 0, 1, 'y'.repeat(free + 1)]]), new Map())
    expect(() => encode(snapshot, smaller.overlay)).not.toThrow()
  })

  it('applies the byte limit to a formula result', async () => {
    const doc = await load(await book())
    const row = doc.sheets[0].rows[0]
    const text = 'x'.repeat(32_768), count = 63
    doc.sheets[0].rows = [row, ...Array.from({ length: count }, (_, i) => ({
      index: i + 1, cells: [{ row: i + 1, col: 0, ref: `A${i + 2}`, value: text, styleIndex: 0 }],
    }))]
    const snapshot = new WorkbookSnapshot(doc), target = { sheet: 0, row: 0, col: 1 }
    const free = BYTES - HEADER - count * (20 + text.length) - 28 - 20
    const { overlay } = snapshot.accept(reply('y'.repeat(free), []), new Map(), target)
    expect(() => encode(snapshot, overlay)).not.toThrow()
    expect(() => snapshot.accept(reply('y'.repeat(free + 1), []), new Map(), target)).toThrow('MacroLimitError')
  })
})

describe('cells a macro creates', () => {
  it('take the resolved default style, while existing cells keep theirs', async () => {
    const zip = await JSZip.loadAsync(await book())
    const path = 'xl/styles.xml'
    const styles = new DOMParser().parseFromString(await zip.file(path)!.async('string'), 'application/xml')
    const xfs = styles.getElementsByTagName('cellXfs')[0]
    const plain = xfs.getElementsByTagName('xf')[0]
    const other = plain.cloneNode(true) as Element
    plain.setAttribute('numFmtId', '10')
    plain.setAttribute('applyNumberFormat', '1')
    other.setAttribute('numFmtId', '2')
    other.setAttribute('applyNumberFormat', '1')
    xfs.appendChild(other)
    const last = xfs.getElementsByTagName('xf').length - 1
    xfs.setAttribute('count', String(last + 1))
    zip.file(path, new XMLSerializer().serializeToString(styles))
    const sheet = 'xl/worksheets/sheet1.xml'
    const xml = await zip.file(sheet)!.async('string')
    zip.file(sheet, xml.replace(/<c r="A1"(?: s="\d+")?/, `<c r="A1" s="${last}"`).replace(/<c r="B1"(?: s="\d+")?/, '<c r="B1" s="0"'))
    const doc = await load(await zip.generateAsync({ type: 'uint8array' }))
    const [kept, authored] = doc.sheets[0].rows[0].cells
    expect([authored.style?.numFmtId, kept.style?.numFmtId]).toEqual([10, 2])
    const snapshot = new WorkbookSnapshot(doc)
    const { overlay } = snapshot.accept(reply(null, [[0, 0, 0, 7], [0, 0, 2, 0.5], [0, 4, 0, 0.25]]), new Map())
    const { rows } = snapshot.view(overlay).sheets[0]
    expect(rows[0].cells[0]).toMatchObject({ value: 7, styleIndex: last, style: kept.style })
    for (const cell of [rows[0].cells[2], rows[1].cells[0]]) {
      expect(cell.styleIndex).toBe(0)
      expect(cell.style).toEqual(authored.style)
    }
    expect(doc.sheets[0].rows[0].cells).toHaveLength(2)
  })
})
