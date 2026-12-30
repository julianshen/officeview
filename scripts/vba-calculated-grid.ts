import * as invoice from '../tests/helpers/vba-invoice-layout'
import { dashboardFormulas } from '../tests/helpers/vba-multi-layout'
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
// Additional controls for multiple references. Shipping is blank on row 4.
// Credits include zero, and Code includes a Boolean, text and a blank.
const more = [[3,111,null,1.5],[2,900,0,-1],['x','hidden',false,null]]
function grids(multi: boolean) {
  const Data: GridCell[] = titles.map((literal, i) => ({ ref: 'ABCD'[i] + '1', literal }))
  Data.push({ ref: 'Z1', formula: '37+5' })
  rows.forEach((line, i) => {
    line.forEach((literal, j) => Data.push({ ref: 'ABC'[j] + (i + 2), literal }))
    Data.push({ ref: 'D' + (i + 2), formula })
  })
  if (multi) {
    more.forEach((values, i) => {
      Data.push({ ref: 'EFG'[i] + '1', literal: ['Shipping','Credits','Code'][i] })
      values.forEach((literal, j) => {
        if (literal !== null) Data.push({ ref: 'EFG'[i] + (j + 2), literal })
      })
    })
    return { Data, Dashboard: dashboardFormulas() }
  }
  const Dashboard = ['SUBTOTAL(109,Orders[Total])', 'SUBTOTAL(102,Orders[Total])', 'A1*2']
    .map((formula, i) => ({ ref: 'ABC'[i] + '1', formula }))
  return { Data, Dashboard }
}

function orders(multi: boolean) {
  return {
    sheets: grids(multi),
    headers: multi ? [...titles, 'Shipping','Credits','Code'] : titles,
    extent: multi ? 'A1:G5' : 'A1:D5',
    formulas: new Map([[3, formula]]),
    rowCount: rows.length,
  }
}
function invoices(scale?: invoice.InvoiceScale) {
  const layout = invoice.invoiceLayout(scale)
  const Data: GridCell[] = invoice.headers.map((literal, i) => ({ ref: 'ABCDEFGH'[i] + '1', literal }))
  Data.push({ ref: 'Z1', formula: '37+5' })
  layout.rows.forEach((line, i) => {
    line.forEach((literal, j) => Data.push({ ref: 'ABCDE'[j] + (i + 2), literal }))
    invoice.fields.forEach((formula, j) => Data.push({ ref: 'FGH'[j] + (i + 2), formula }))
  })
  const Dashboard = Object.entries(layout.dashboard).map(([ref, formula]) => ({ ref, formula }))
  return { sheets: { Data, Dashboard }, headers: invoice.headers, extent: 'A1:H' + (layout.rows.length + 1),
    formulas: new Map(invoice.fields.map((formula, i) => [5 + i, formula])), rowCount: layout.rows.length }
}

export const calculatedBook = (multi = false) => build(orders(multi))
export const invoiceBook = (scale?: invoice.InvoiceScale) => build(invoices(scale))
type Layout = ReturnType<typeof orders> | ReturnType<typeof invoices>

async function build({ sheets, extent, headers, formulas }: Layout) {
  const zip = await JSZip.loadAsync(await controlSheets(sheets))
  const set = (path: string, xml: string) => zip.file(path, xml, { date: new Date(Date.UTC(2026, 0, 1)), createFolders: false })
  const types = '[Content_Types].xml'
  set(types, (await zip.file(types)!.async('string')).replace('</Types>',
    '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'))
  set(sheet, (await zip.file(sheet)!.async('string')).replace('</worksheet>',
    '<tableParts xmlns:r="' + rel + '" count="1"><tablePart r:id="rId1"/></tableParts></worksheet>'))
  set('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + rel + '/table" Target="../tables/table1.xml"/></Relationships>')
  set(table, '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Orders" displayName="Orders" ref="' + extent + '" totalsRowShown="0">' +
    '<autoFilter ref="' + extent + '"/><tableColumns count="' + headers.length + '">' + headers.map((title, i) =>
      '<tableColumn id="' + (i + 1) + '" name="' + title + '">' +
      (formulas.has(i) ? '<calculatedColumnFormula>' + formulas.get(i) + '</calculatedColumnFormula>' : '') + '</tableColumn>').join('') +
    '</tableColumns><tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/></table>')
  return zip.generateAsync({ type: 'uint8array' })
}

export async function readCalculated(bytes: Uint8Array, saved: boolean, multi = false) {
  const { visible, lines: products, results } = await readTable(orders(multi), bytes, saved)
  return { visible, products, results }
}
export const readInvoice = (bytes: Uint8Array, saved: boolean, scale?: invoice.InvoiceScale, filtered = saved) =>
  readTable(invoices(scale), bytes, saved, filtered)

async function readTable({ sheets, extent, headers, formulas, rowCount }: Layout, bytes: Uint8Array, saved: boolean, filtered = saved) {
  const [lines, results] = await readControlSheets(sheets, bytes, saved)
  const zip = await JSZip.loadAsync(bytes)
  const data = parseXml(await zip.file(sheet)!.async('string'))
  const t = parseXml(await zip.file(table)!.async('string'))
  assert.equal(attrs(t).displayName, 'Orders')
  assert.equal(attrs(t).ref, extent)
  const columns = getChildren(getChildren(t, 'tableColumns')[0], 'tableColumn')
  assert.deepEqual(columns.map(c => attrs(c).name), headers)
  assert.deepEqual(columns.map(c => getChildren(c, 'calculatedColumnFormula').map(textOf)), headers.map((_, i) => formulas.has(i) ? [formulas.get(i)] : []))
  const hidden = getChildren(getChildren(data, 'sheetData')[0], 'row')
    .filter(row => ['true', '1'].includes(attrs(row).hidden)).map(row => Number(attrs(row).r))
  const paid = sheets.Data.filter(c => c.ref.startsWith('A') && c.literal === 'Paid').map(c => Number(c.ref.slice(1)))
  assert.deepEqual(hidden, filtered ? paid : [])
  const filters = getChildren(t, 'autoFilter')
  assert.equal(filters.length, 1)
  assert.equal(attrs(filters[0]).ref, extent)
  const fields = getChildren(filters[0], 'filterColumn')
  assert.deepEqual(fields.map(c => attrs(c).colId), filtered ? ['0'] : [])
  if (filtered) assert.deepEqual(getChildren(getChildren(fields[0], 'filters')[0], 'filter').map(f => attrs(f).val), ['Unpaid'])
  return { visible: Array.from({ length: rowCount }, (_, i) => i + 2).filter(r => !hidden.includes(r)), lines, results }
}
