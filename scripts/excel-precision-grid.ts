// Fixed, macro-free formulas only. The auxiliary V2 grids are regenerated
// in one sheet. Rows are stable so the capture needs no workbook metadata.
import JSZip from 'jszip'
import { createHash } from 'node:crypto'
import { buildXlsx, type XlsxCellSpec } from '../src/testdata/ooxml-builders'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'

export const bases = [
  [1, 0], [2, 0], [3, 0], [7, 0], [10, -1], [99, 0], [100, -2], [435, 0],
  [0.3, 1], [0.01, 2], [0.07, 2], [1.23, 2], [1e6, -6], [1e-6, 6], [1e14, 0], [1e15, 0],
] as const

export function precisionGrid() {
  const rows: string[][] = []
  for (const [n, d] of bases) for (let k = 1; k <= 32; k++) {
    const r = rows.length + 1, a = 'A' + r, b = 'B' + r
    const delta = n + '*' + k + '/4503599627370496'
    rows.push([n + '+' + delta, n + '-' + delta, a + '-' + n, b + '-' + n, a + '+(-' + n + ')', n + '-' + a,
      'ROUNDUP(' + a + ',' + d + ')', 'ROUNDDOWN(' + b + ',' + d + ')',
      'ROUNDUP(-' + a + ',' + d + ')', 'ROUNDDOWN(-' + b + ',' + d + ')', '(' + a + '-' + n + ')', '(' + b + '-' + n + ')'])
  }
  for (let i = 0; i <= 12; i++) for (let j = 0; j <= 12; j++) {
    const r = rows.length + 1, a = 'A' + r, b = 'B' + r
    rows.push(['1+' + i + '/4503599627370496', '1-' + j + '/9007199254740992',
      a + '-' + b, b + '-' + a, a + '+(-' + b + ')', '-' + a + '+' + b, '-' + b + '+' + a, '-' + a + '-(-' + b + ')'])
  }
  for (const value of ['0.1+0.2', '4.35*100', '1+1/4503599627370496', '1-1/4503599627370496',
    '1000000000000000+1', '1234567890123456', '1/3', '2/3', '1/9', '1.005', '1E-300', '1E100', '1.00000000000001+1E-15']) {
    for (const d of [0, 1, 2, 12, 13, 14, 15, -1]) {
      const r = rows.length + 1
      rows.push([value, String(d), ...['ROUNDUP', 'ROUNDDOWN', 'ROUND'].map(fn => fn + '(A' + r + ',B' + r + ')')])
    }
  }
  rows.push(['1.999999999999999', 'INT(1.999999999999999)', 'INT(ROUND(1.999999999999999,15))',
    'INT(4.35*100)', 'INT(-4.35*100)', 'INT(2-1E-15)', 'INT(2-1E-14)', 'INT(2-1E-16)',
    'ROUND(4.35*100,-1)', 'ROUND(-4.35*100,-1)', 'ROUNDDOWN(100000000000000.5,0)'])
  return rows
}

const ref = (row: number, col: number) => String.fromCharCode(65 + col) + (row + 1)
export const digest = (bytes: Uint8Array) => createHash('sha256').update(bytes).digest('hex')

export async function precisionBook() {
  const rows = precisionGrid().map((row, i) => {
    const cells: XlsxCellSpec[] = row.map((formula, j) => ({ ref: ref(i, j), formula }))
    if (i === 0) cells.push({ ref: 'Z1', formula: '37+5' })
    return { r: i + 1, cells }
  })
  const zip = await JSZip.loadAsync(await buildXlsx([{ name: 'Data', rows }], []))
  zip.forEach((_, file) => { file.date = new Date(Date.UTC(2026, 0, 1)) })
  return zip.generateAsync({ type: 'uint8array' })
}

export async function extractPrecision(bytes: Uint8Array, version: string) {
  if (!version.trim()) throw Error('missing Excel version')
  const doc = await parseXlsx(await OfficePackage.load(bytes), { valuePolicy: 'cached' })
  const [sheet] = doc.sheets
  if (doc.macros?.length || doc.sheets.length !== 1 || sheet.name !== 'Data') throw Error('unexpected grid')
  const all = sheet.rows.flatMap(row => row.cells)
  const cells = new Map(all.map(cell => [cell.ref, cell]))
  if (cells.size !== all.length) throw Error('duplicate grid cell')
  // Excel shares runs of formulas down columns. All references in this
  // fixed grid are relative A/B references on the same row.
  const masters = new Map<number, { col: string; first: number; last: number; formula: string }>()
  // Excel can advertise overlapping shared spans (C673:C704 and
  // C682:C713). Resolve followers by si, then check each expanded formula.
  const read = (id: string, formula: string) => {
    const cell = cells.get(id)
    if (!cell) throw Error('missing grid cell ' + id)
    let saved = cell.formula
    const shared = cell.sharedFormula
    const row = Number(id.slice(1))
    if (shared) {
      if (!Number.isSafeInteger(shared.si) || shared.si < 0) throw Error('grid shared id ' + id)
      if (saved) {
        const span = shared.ref?.split(':')
        if (masters.has(shared.si) || span?.length !== 2 || span[0] !== id || span[1][0] !== id[0])
          throw Error('grid master ' + id)
        const last = Number(span[1].slice(1))
        if (!Number.isInteger(last) || last < row || last > 1048576 || span[1] !== id[0] + last)
          throw Error('grid span ' + id)
        masters.set(shared.si, { col: id[0], first: row, last, formula: saved })
      } else {
        const master = masters.get(shared.si)
        if (!master || shared.ref || master.col !== id[0] || row <= master.first || row > master.last)
          throw Error('grid follower ' + id)
        saved = master.formula.replace(/([AB])([0-9]+)/g, (_, col, n) => col + (Number(n) + row - master.first))
      }
    }
    // Exact literal spellings observed after Excel saved the generated file.
    const expected = formula.replace(/4503599627370496/g, '4503599627370490')
      .replace(/9007199254740992/g, '9007199254740990').replace('1234567890123456', '1234567890123450')
      .replace('1.999999999999999', '1.99999999999999').replace('100000000000000.5', '100000000000000')
      .replace('1E100', '1E+100').replace(/1E-(1[456])/g, (_, n) => '0.' + '0'.repeat(Number(n) - 1) + '1')
    if (saved !== expected) throw Error('grid formula ' + id + ' expected ' + expected + ' got ' + saved)
    if (cell.valueIsError || typeof cell.value !== 'number' || !Number.isFinite(cell.value)) throw Error('invalid grid result ' + id)
    cells.delete(id)
    return cell.value
  }
  if (read('Z1', '37+5') !== 42) throw Error('grid sentinel')
  const rows = precisionGrid().map((row, i) => row.map((formula, j) => read(ref(i, j), formula)))
  if (cells.size) throw Error('extra grid cells')
  return { excel: version, inputSha256: digest(await precisionBook()), savedSha256: digest(bytes), rows }
}
