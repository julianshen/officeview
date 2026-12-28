// Generate only the reviewed worksheet. Never pass viewer or user bytes to Excel.
import JSZip from 'jszip'
import { readFileSync } from 'node:fs'
import { attrs, getChildren, parseXml } from '../src/core/xml'
import { digest } from './excel-precision-grid'
import { controlBook, readControlBook, type GridCell } from './vba-control-book'

const manifest = readFileSync('scripts/vba-subtotal-cases.json')
export const manifestSha256 = digest(manifest)
if (manifestSha256 !== '733e47ad9e7fb2ff3442be4091afda35535b4ec76e41bd6a601a40df7abef27f') throw Error('unexpected controls')
export const spec: typeof import('./vba-subtotal-cases.json') = JSON.parse(manifest.toString())
const part = 'xl/worksheets/sheet1.xml'
function grid() {
  const cells: GridCell[] = [{ ref: 'Z1', formula: '37+5' }]
  spec.rows.forEach((row, i) => row.forEach((literal, j) => {
    if (literal !== null) cells.push({ ref: 'AB'[j] + (i + 1), literal })
  }))
  spec.codes.forEach((code, i) => {
    // Place every result below the filter, including the dependent formulas.
    const row = 11 + i
    cells.push({ ref: 'D' + row, formula: 'SUBTOTAL(' + code + ',$B$2:$B$9)' },
      { ref: 'E' + row, formula: '$D$' + row + '*2' })
  })
  return cells
}

export async function subtotalBook() {
  const zip = await JSZip.loadAsync(await controlBook(grid()))
  let xml = await zip.file(part)!.async('string')
  for (const r of spec.hidden) xml = xml.replace('<row r="' + r + '">', '<row r="' + r + '" hidden="1">')
  xml = xml.replace('<sheetData>', '<sheetPr filterMode="1"/><sheetData>')
    .replace('</sheetData>', '</sheetData><autoFilter ref="A1:B9"><filterColumn colId="0"><filters><filter val="Keep"/></filters></filterColumn></autoFilter>')
  zip.file(part, xml, { date: new Date(Date.UTC(2026, 0, 1)), createFolders: false })
  return zip.generateAsync({ type: 'uint8array' })
}

export async function readSubtotals(bytes: Uint8Array, saved: boolean) {
  const values = await readControlBook(grid(), bytes, saved)
  const zip = await JSZip.loadAsync(bytes)
  const sheet = parseXml(await zip.file(part)!.async('string'))
  const filters = getChildren(sheet, 'autoFilter')
  const fields = getChildren(filters[0], 'filterColumn')
  const lists = getChildren(fields[0], 'filters')
  const terms = getChildren(lists[0], 'filter')
  const hidden = getChildren(getChildren(sheet, 'sheetData')[0], 'row')
    .filter(row => ['true', '1'].includes(attrs(row).hidden)).map(row => Number(attrs(row).r))
  if (filters.length !== 1 || attrs(filters[0]).ref !== 'A1:B9' || fields.length !== 1 || attrs(fields[0]).colId !== '0' ||
      lists.length !== 1 || terms.length !== 1 || attrs(terms[0]).val !== 'Keep' || hidden.join() !== spec.hidden.join())
    throw Error('filter changed')
  if (!values.every(n => typeof n === 'number')) throw Error('invalid subtotal cache')
  return { values: values.filter((_, i) => i % 2 === 0), doubled: values.filter((_, i) => i % 2 === 1) }
}
