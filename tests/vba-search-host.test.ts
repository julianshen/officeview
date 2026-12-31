import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'
import { sheetCellCount, SORT_UNSAFE, NUMBER_FORMAT, CURRENCY_CELL, DEFAULT_CURRENCY, DEFAULT_FORMATTED_TEXT, DEFAULT_NUMBER_FORMAT, FORMATTED_TEXT, Wire } from '../src/worker/vba/wire'
import { VBA_CASES, buildVbaCase } from './helpers/vba-cases'

const bytes = buildVbaCase(VBA_CASES.find(item => item.id === 'B17-ordinary')!)

async function pack(code: string | number, asDefault = false) {
  const zip = await JSZip.loadAsync(await bytes)
  const styles = await zip.file('xl/styles.xml')!.async('string')
  const id = typeof code === 'number' ? code : 164
  const formats = typeof code === 'number' ? '' : '<numFmts count="1"><numFmt numFmtId="164" formatCode="' + code + '"/></numFmts>'
  zip.file('xl/styles.xml', styles.replace(/<numFmts[\s\S]*?<\/numFmts>/, '')
    .replace(/(<styleSheet[^>]*>)/, '$1' + formats)
    .replace(asDefault ? /(<cellXfs[^>]*>\s*<xf numFmtId=")0"/ : /(<xf numFmtId=")2"/, (_, prefix) => prefix + id + '"'))
  const path = 'xl/worksheets/sheet1.xml'
  const xml = await zip.file(path)!.async('string')
  zip.file(path, xml.replace('<c r="A2"', '<c r="A2" s="2"'))
  const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  const w = new Wire(new Uint8Array(4096))
  new WorkbookSnapshot(doc).encode(w, new Map(), 0)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect(r.uint()).toBe(1)
  const active = r.uint()
  expect(r.text()).toBe('Data')
  const cells = Array.from({ length: sheetCellCount(r.uint()) }, () => [r.uint(), r.uint(), r.uint() & ~(SORT_UNSAFE | NUMBER_FORMAT), r.value()])
  r.done()
  return { active, cells }
}

it.each([41, 42, 43, 44, ';;;', '&quot;x&quot;@', '0;0;0;&quot;x&quot;@'])('flags custom text display %s independently of write protection', async code => {
  const { active, cells } = await pack(code)
  expect(active).toBe(0)
  const format = code === 42 || code === 44 ? FORMATTED_TEXT | CURRENCY_CELL : FORMATTED_TEXT
  expect(cells).toContainEqual([2, 1, format, 'AX'])
  expect(cells).toContainEqual([3, 1, 0, 'BY'])
})

it.each([0, 49, '@', '0.00'])('leaves plain text searchable under %s', async code => {
  expect((await pack(code)).cells).toContainEqual([2, 1, 0, 'AX'])
})

it('communicates the default style for cells first written during a run', async () => {
  const { active, cells } = await pack(';;;', true)
  expect(active).toBe(DEFAULT_FORMATTED_TEXT | DEFAULT_NUMBER_FORMAT)
  expect(cells).toContainEqual([2, 1, 0, 'AX'])
  expect(cells).toContainEqual([3, 1, FORMATTED_TEXT, 'BY'])
})

it('distinguishes an accounting default from an explicitly numeric style', async () => {
  const { active, cells } = await pack(44, true)
  expect(active).toBe(DEFAULT_FORMATTED_TEXT | DEFAULT_CURRENCY | DEFAULT_NUMBER_FORMAT)
  expect(cells).toContainEqual([2, 1, 0, 'AX'])
  expect(cells).toContainEqual([3, 1, FORMATTED_TEXT | CURRENCY_CELL, 'BY'])
})
