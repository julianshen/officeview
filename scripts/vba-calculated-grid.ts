import assert from 'node:assert/strict'
import JSZip from 'jszip'
import { attrs, getChildren, parseXml, textOf } from '../src/core/xml'
import { controlSheets, readControlSheets, type GridCell } from './vba-control-book'

export const formula = 'Orders[[#This Row],[Price]]*Orders[[#This Row],[Quantity]]'
const titles = ['Status', 'Price', 'Quantity', 'Total']
const rows = [['Unpaid', 12.5, 2], ['Paid', 999, 9], ['Unpaid', -2, 3], ['Unpaid', 0, 4]]
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const table = 'xl/tables/table1.xml'
const sheet = 'xl/worksheets/sheet1.xml'
function grids() {
  const Data: GridCell[] = titles.map((literal, i) => ({ ref: 'ABCD'[i] + '1', literal }))
  Data.push({ ref: 'Z1', formula: '37+5' })
  rows.forEach((line, i) => {
    line.forEach((literal, j) => Data.push({ ref: 'ABC'[j] + (i + 2), literal }))
    Data.push({ ref: 'D' + (i + 2), formula })
  })
  const Dashboard = ['SUBTOTAL(109,Orders[Total])', 'SUBTOTAL(102,Orders[Total])', 'A1*2']
    .map((formula, i) => ({ ref: 'ABC'[i] + '1', formula }))
  return { Data, Dashboard }
}

export async function calculatedBook() {
  const zip = await JSZip.loadAsync(await controlSheets(grids()))
  const set = (path: string, xml: string) => zip.file(path, xml, { date: new Date(Date.UTC(2026, 0, 1)), createFolders: false })
  const types = '[Content_Types].xml'
  set(types, (await zip.file(types)!.async('string')).replace('</Types>',
    '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'))
  set(sheet, (await zip.file(sheet)!.async('string')).replace('</worksheet>',
    '<tableParts xmlns:r="' + rel + '" count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'))
  set('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + rel + '/table" Target="../tables/table1.xml"/></Relationships>')
  set(table, '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Orders" displayName="Orders" ref="A1:D5" totalsRowShown="0">' +
    '<autoFilter ref="A1:D5"/><tableColumns count="4">' + titles.map((title, i) =>
      '<tableColumn id="' + (i + 1) + '" name="' + title + '">' +
      (i === 3 ? '<calculatedColumnFormula>' + formula + '</calculatedColumnFormula>' : '') + '</tableColumn>').join('') +
    '</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>')
  return zip.generateAsync({ type: 'uint8array' })
}

export async function readCalculated(bytes: Uint8Array, saved: boolean) {
  const [products, results] = await readControlSheets(grids(), bytes, saved)
  const zip = await JSZip.loadAsync(bytes)
  const data = parseXml(await zip.file(sheet)!.async('string'))
  const t = parseXml(await zip.file(table)!.async('string'))
  assert.equal(attrs(t).displayName, 'Orders')
  assert.equal(attrs(t).ref, 'A1:D5')
  const columns = getChildren(getChildren(t, 'tableColumns')[0], 'tableColumn')
  assert.deepEqual(columns.map(c => attrs(c).name), titles)
  assert.deepEqual(columns.map(c => getChildren(c, 'calculatedColumnFormula').map(textOf)), [[], [], [], [formula]])
  const hidden = getChildren(getChildren(data, 'sheetData')[0], 'row')
    .filter(row => ['true', '1'].includes(attrs(row).hidden)).map(row => Number(attrs(row).r))
  assert.deepEqual(hidden, saved ? [3] : [])
  const filters = getChildren(t, 'autoFilter')
  assert.equal(filters.length, 1)
  assert.equal(attrs(filters[0]).ref, 'A1:D5')
  const fields = getChildren(filters[0], 'filterColumn')
  assert.deepEqual(fields.map(c => attrs(c).colId), saved ? ['0'] : [])
  if (saved) assert.deepEqual(getChildren(getChildren(fields[0], 'filters')[0], 'filter').map(f => attrs(f).val), ['Unpaid'])
  return { visible: rows.map((_, i) => i + 2).filter(r => !hidden.includes(r)), products, results }
}
