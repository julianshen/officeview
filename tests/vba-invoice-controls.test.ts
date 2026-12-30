import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { invoiceBook, readInvoice } from '../scripts/vba-calculated-grid'
import { fields } from './helpers/vba-invoice-layout'

it('starts a five-row invoice with no hidden rows or seeded calculations', async () => {
  const bytes = await invoiceBook()
  expect(await readInvoice(bytes, false)).toEqual({ visible: [2,3,4,5,6], lines: [], results: [] })
  await expect(readInvoice(bytes, true)).rejects.toThrow('missing cache')
})

it.each([
  ['tables/table1', fields[1], '1'],
  ['worksheets/sheet1', fields[2], '1'],
  ['worksheets/sheet1', '<v>0.15</v>', '<v>0.5</v>'],
  ['worksheets/sheet1', '<row r="3"', '<row r="3" hidden="1"'],
  ['worksheets/sheet2', '</f>', '</f><v>0</v>'],
])('rejects a modified invoice at %s %s', async (part, from, to) => {
  const zip = await JSZip.loadAsync(await invoiceBook())
  const path = 'xl/' + part + '.xml'
  const xml = await zip.file(path)!.async('string')
  expect(xml).toContain(from)
  zip.file(path, xml.replace(from, to))
  await expect(readInvoice(await zip.generateAsync({type: 'uint8array'}), false)).rejects.toThrow()
})
