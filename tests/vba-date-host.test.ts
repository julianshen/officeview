import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant } from '../src/testdata/macro-fixtures'
import { parseXlsx } from '../src/xlsx/parse'
import { eligible } from '../src/xlsx/vba/admission'
import { WorkbookSnapshot, type Overlay } from '../src/xlsx/vba/overlay'
import { sheetCellCount, SORT_UNSAFE, NUMBER_FORMAT, CURRENCY_CELL, DATE_CELL, Wire, type Value } from '../src/worker/vba/wire'
import { buildVbaCase, VBA_CASES } from './helpers/vba-cases'

const DAY = 46_000
const target = { sheet: 0, row: 0, col: 1 }
interface Options { format?: string; id?: number; pr?: string; value?: number }

// A1 and the formula in B1 share the tested style, C1 is a plain number.
async function load({ format, id = format === undefined ? 14 : 164, pr = '', value = DAY }: Options = {}) {
  const zip = await JSZip.loadAsync(await asVariant(await buildXlsx([{
    name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: value }, { ref: 'B1', v: value, formula: 'Due(A1)' }, { ref: 'C1', v: 7 }] }],
  }]), 'xlsm'))
  const edit = async (path: string, change: (xml: string) => string) => {
    const xml = await zip.file(path)!.async('string'), next = change(xml)
    zip.file(path, next)
    return next !== xml
  }
  const escaped = format?.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;')
  expect(await edit('xl/styles.xml', xml => {
    const at = xml.indexOf('</cellXfs>'), start = xml.indexOf('<cellXfs')
    const count = xml.slice(start, at).split('<xf ').length - 1
    expect(count).toBe(3)
    const styled = xml.slice(0, at) + `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` + xml.slice(at)
    const formats = escaped === undefined ? '' : `<numFmts count="1"><numFmt numFmtId="${id}" formatCode="${escaped}"/></numFmts>`
    return styled.replace(/<numFmts[\s\S]*?<\/numFmts>/, '').replace(/(<styleSheet[^>]*>)/, `$1${formats}`)
  })).toBe(true)
  expect(await edit('xl/worksheets/sheet1.xml', xml => xml.replace(/<c r="(A1|B1)"(?: s="\d+")?/g, '<c r="$1" s="3"'))).toBe(true)
  if (pr) expect(await edit('xl/workbook.xml', xml => xml.replace(/<workbookPr[^>]*\/>/g, '').replace('<sheets>', pr + '<sheets>'))).toBe(true)
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
function reply(result: Value, changes: [number, number, Value][] = []) {
  const w = new Wire(new Uint8Array(1024))
  w.write(0)
  w.scalar(result)
  w.write(changes.length)
  for (const [r, c, v] of changes) { w.write(0); w.write(r); w.write(c); w.scalar(v) }
  w.finish()
  return new Wire(w.bytes, true)
}
function cells(snapshot: WorkbookSnapshot, overlay: Overlay = new Map()) {
  const w = new Wire(new Uint8Array(4096))
  snapshot.encode(w, overlay, 0)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint(), r.text()]).toEqual([1, 0, 'Data'])
  const out = Array.from({ length: sheetCellCount(r.uint()) }, () => [r.uint(), r.uint(), r.uint() & ~(SORT_UNSAFE | NUMBER_FORMAT), r.value()])
  r.done()
  return out
}
const refuses = (run: () => unknown) => expect(run).toThrow('MacroProtectionError')

describe('date cells in a macro snapshot', () => {
  it.each<Options>([
    ...[14, 15, 16, 17].map(id => ({ id })),
    ...['yyyy-mm-dd', 'yyyy\\-mm\\-dd;@', 'YYYY/MM/DD', '[$-409]mmmm d, yyyy', '[$-409]mmmm\\ d\\,\\ yyyy;@', '[$-en-GB]dd.mm.yy', 'dddd, mmmm dd, yyyy', 'mmmmm', 'd-mmm']
      .map(format => ({ format })),
  ])('accepts the whole-day format %j', async options => {
    expect(cells(new WorkbookSnapshot(await load(options)))).toEqual([[1, 1, 4, DAY], [1, 2, 5, DAY], [1, 3, 0, 7]])
  })

  it.each<Options>([
    ...[18, 19, 20, 21, 22, 27, 36, 45, 46, 47, 50, 58].map(id => ({ id })),
    ...['0_"h:mm"', '0_"yyyy-mm-dd"', '0_";h:mm"', '0*"yyyy-mm-dd"', '[a"]h:mm"', '[a"]yyyy-mm-dd"', '0;0_"h:mm"'].map(format => ({ format })),
    ...['h:mm', 'yyyy-mm-dd hh:mm', 'm/d/yyyy h:mm AM/PM', '[h]:mm', '[$-F400]h:mm:ss', '[$-F800]dddd, mmmm dd, yyyy', '[$-D070000]d/mm/yyyy', '[$-411]ge.m.d',
      'e/m/d', 'yyyyy', 'ddddd', 'mmmmmm', 'yyyy"T"mm', 'yyyy;0', '0;yyyy-mm-dd', '0;-0;h:mm', '0;"a;b"yyyy', '0;\\;yyyy', '[Red]yyyy-mm-dd', '[>1]yyyy-mm-dd;0', 'yyyy-mm-dd;;', 'yyyy_-', 'yyyy*-', 'yyyy-mm-dd@']
      .map(format => ({ format })),
  ])('refuses the format %j', async options => {
    const doc = await load(options)
    expect(eligible(doc)).toBe(true)
    refuses(() => new WorkbookSnapshot(doc))
  })

  it('treats an authored code for a built-in ID as the format', async () => {
    const timed = await load({ id: 14, format: 'h:mm' })
    for (const format of ['0.00', '-']) {
      const numeric = await load({ id: 14, format })
      refuses(() => new WorkbookSnapshot(numeric))
    }
    expect(cells(new WorkbookSnapshot(await load({ format: '0"; yd";-0' })))[0]).toEqual([1, 1, 0, DAY])
    refuses(() => new WorkbookSnapshot(timed))
  })

  it('scans at most the 255 units the parser keeps of a format code', async () => {
    const longest = await load({ format: 'yyyy' + '-'.repeat(251) })
    expect(cells(new WorkbookSnapshot(longest))[0]).toEqual([1, 1, 4, DAY])
    // The viewer shows a longer code as General, so the cell is a plain number.
    const general = await load({ format: 'yyyy' + '-'.repeat(252) })
    expect(general.sheets[0].rows[0].cells[0].style).toMatchObject({ numFmtId: 0, formatCode: undefined })
    expect(cells(new WorkbookSnapshot(general))[0]).toEqual([1, 1, 0, DAY])
  })

  it('refuses a date default style, which every new cell would take', async () => {
    const doc = await load()
    doc.cellStyles = [{ ...doc.cellStyles![0], numFmtId: 14 }]
    refuses(() => new WorkbookSnapshot(doc))
  })

  it('exposes the date system and validates saved serials against it', async () => {
    const saved = async (value: number, date1904: boolean) => new WorkbookSnapshot(await load({ value, pr: `<workbookPr date1904="${Number(date1904)}"/>` }))
    expect((await saved(DAY, false)).date1904).toBe(false)
    expect((await saved(0, true)).date1904).toBe(true)
    await saved(1, false)
    await saved(61, false)
    await saved(60, true)
    await saved(2_958_465, false)
    await saved(2_957_003, true)
    for (const [value, date1904] of [[0, false], [60, false], [-1, false], [-1, true], [1.5, false], [2_958_466, false], [2_957_004, true]] as const) {
      await expect(saved(value, date1904), `${value} ${date1904}`).rejects.toThrow('MacroProtectionError')
    }
  })

  it('keeps text, Booleans and blanks in date cells', async () => {
    const doc = await load(), cell = doc.sheets[0].rows[0].cells[0]
    for (const value of ['Due', true, null]) {
      cell.value = value
      expect(cells(new WorkbookSnapshot(doc))[0]).toEqual([1, 1, 4, value])
    }
  })

  it('keeps read-only and unavailable states beside the date flag', async () => {
    const doc = await load(), cell = doc.sheets[0].rows[0].cells[1]
    Object.assign(cell, { value: '#VALUE!', valueIsError: true })
    const snapshot = new WorkbookSnapshot(doc)
    expect(cells(snapshot)[1]).toEqual([1, 2, 6, null])
    const { overlay } = snapshot.accept(reply(DAY + 1), new Map(), target)
    expect(cells(snapshot, overlay)[1]).toEqual([1, 2, 5, DAY + 1])
    refuses(() => snapshot.accept(reply(null, [[0, 1, DAY]]), overlay))
  })
})

describe('date results from a macro', () => {
  it('publishes a valid write, keeps its style and passes it to a formula', async () => {
    const doc = await load(), snapshot = new WorkbookSnapshot(doc)
    const { overlay } = snapshot.accept(reply(null, [[0, 0, DAY + 30], [4, 0, 60.5]]), new Map())
    const { rows } = snapshot.view(overlay).sheets[0]
    expect(rows[0].cells[0]).toMatchObject({ value: DAY + 30, style: { numFmtId: 14 } })
    expect(rows[1].cells[0].value).toBe(60.5)
    expect(cells(snapshot, overlay)).toContainEqual([1, 1, 4, DAY + 30])
    expect(cells(snapshot, overlay)).toContainEqual([5, 1, 0, 60.5])
    expect(snapshot.formula(target, overlay)?.args).toEqual([DAY + 30])
  })

  it.each([60, 0, -1, DAY + 0.5, 2_958_466])('refuses the serial %s in a Sub write and a formula result', async serial => {
    const snapshot = new WorkbookSnapshot(await load())
    const { overlay } = snapshot.accept(reply(null, [[0, 0, DAY + 1]]), new Map())
    refuses(() => snapshot.accept(reply(null, [[0, 2, 8], [0, 0, serial]]), overlay))
    refuses(() => snapshot.accept(reply(serial), overlay, target))
    expect([...overlay.values()].map(change => change.value)).toEqual([DAY + 1])
  })

  it('uses the 1904 system for writes and formula results', async () => {
    const snapshot = new WorkbookSnapshot(await load({ pr: '<workbookPr date1904="true"/>' }))
    const { overlay } = snapshot.accept(reply(null, [[0, 0, 0]]), new Map())
    expect(snapshot.accept(reply(60), overlay, target).overlay.size).toBe(2)
    refuses(() => snapshot.accept(reply(2_957_004), overlay, target))
  })
})

it.each(VBA_CASES.filter(item => item.dateCells?.length))('admits the date case $id', async item => {
  const doc = await parseXlsx(await OfficePackage.load(await buildVbaCase(item)))
  expect(eligible(doc)).toBe(true)
  const snapshot = new WorkbookSnapshot(doc)
  expect(snapshot.date1904).toBe(!!item.date1904)
  const w = new Wire(new Uint8Array(4096))
  snapshot.encode(w, new Map(), 0)
  w.finish()
  const r = new Wire(w.bytes, true), dates: string[] = []
  r.uint(); r.uint(); r.text()
  for (let n = sheetCellCount(r.uint()); n; n--) {
    const row = r.uint(), col = r.uint()
    if (r.uint() & DATE_CELL) dates.push(String.fromCharCode(64 + col) + row)
    r.value()
  }
  expect(dates.sort()).toEqual([...item.dateCells!].sort())
})

describe('workbook date system admission', () => {
  it.each([
    ['<x:workbookPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" date1904="1"/>', '1904'],
    ['<!-- <workbookPr date1904="1"/> --><workbookPr/>', '1900'],
    ['<workbookPr date1904="1"/><extLst><ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}" ' +
      'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">' +
      '<x15:workbookPr chartTrackingRefBase="1"/></ext></extLst>', '1904'],
    ['<workbookPr/>', '1900'], ['<workbookPr date1904="0"/>', '1900'], ['<workbookPr date1904="false"/>', '1900'],
    ['<workbookPr date1904="1"/>', '1904'], ['<workbookPr codeName="Book" date1904="true"></workbookPr>', '1904'],
  ])('admits %s', async (pr, system) => {
    const doc = await load({ pr })
    expect([eligible(doc), doc.semantics?.dateSystem]).toEqual([true, system])
  })

  it('refuses a workbook part above the check limit', async () => {
    const doc = await load({ pr: `<!--${'x'.repeat(1024 * 1024)}--><workbookPr/>` })
    expect(doc.sheets).toHaveLength(1)
    expect(eligible(doc)).toBe(false)
  })

  it.each([
    '<workbookPr codeName="A>B" xmlns="urn:other" date1904="1"/>',
    '<workbookPr/><workbookPr date1904="1"/>',
    '<workbookPr date1904="1"/><workbookPr date1904="1"/>',
    '<workbookPr date1904="TRUE"/>',
    '<workbookPr date1904="TRUE"/><?x date1904="0"?>',
    '<workbookPr date1904=""/>',
    '<workbookPr date1904="on"/>',
    '<workbookPr date1904=" 1"/>',
    '<x:workbookPr xmlns:x="urn:other" date1904="1"/>',
    '<workbookPr xmlns="urn:other" date1904="1"/>',
    '<workbookPr xmlns:x="urn:other" x:date1904="1"/>',
    '<workbookPr xmlns:x="urn:other" date1904="0" x:date1904="1"/>',
    '<x:workbookPr xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" date1904="1"/><workbookPr/>',
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback><workbookPr date1904="1"/></mc:Fallback></mc:AlternateContent>',
  ])('keeps viewing but refuses macros for %s', async pr => {
    const doc = await load({ pr })
    expect(doc.sheets).toHaveLength(1)
    expect(eligible(doc)).toBe(false)
  })
})

it.each<Options>([{ id: 7 }, { format: '[$€-407]0.00' }])('preserves raw currency values and protection for %j', async options => {
  const snapshot = new WorkbookSnapshot(await load({ ...options, value: 1.23456 }))
  expect(cells(snapshot)).toEqual([[1, 1, CURRENCY_CELL, 1.23456], [1, 2, CURRENCY_CELL | 1, 1.23456], [1, 3, 0, 7]])
})
