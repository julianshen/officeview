import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { attrs, getChildren, parseXml } from '../src/core/xml'
import { digest } from './excel-precision-grid'
import { controlSheets, readControlSheets, type GridCell } from './vba-control-book'

const manifest = readFileSync('scripts/vba-dashboard-cases.json')
export const manifestSha256 = digest(manifest)
// Only this exact, reviewed set of literal criteria and sheet names may reach AppleScript.
assert.equal(manifestSha256, '6264207349cd21018269492c9f3da99d023366c9251d0a2f97447c3ca12e9d47')
export const spec: typeof import('./vba-dashboard-cases.json') = JSON.parse(manifest.toString())
export function filterCommands() {
  return spec.cases.flatMap(({ sheet, fields }) => fields.map(([field, first, operator, second]) =>
    'autofilter range (range "A1:E8" of worksheet "' + sheet + '" of wb) field ' + field +
    ' criteria1 "' + first + '"' + (operator ? ' operator autofilter ' + operator + ' criteria2 "' + second + '"' : '')))
}

function grids() {
  const sheets: Record<string, GridCell[]> = {}
  const dashboard: GridCell[] = []
  for (const [i, { sheet }] of spec.cases.entries()) {
    const cells: GridCell[] = []
    spec.rows.forEach((row, r) => {
      row.forEach((literal, col) => {
        if (literal !== null) cells.push({ ref: 'ABCDE'[col] + (r + 1), literal })
      })
      // Alternate factor order so Excel saves independently verifiable formulas.
      if (r) cells.push({ ref: 'E' + (r + 1), formula: (r % 2 ? 'C' : 'D') + (r + 1) + (r % 2 ? '*D' : '*C') + (r + 1) })
    })
    if (!i) cells.push({ ref: 'Z1', formula: '37+5' })
    sheets[sheet] = cells
    const row = i + 1
    for (const [j, code] of spec.codes.entries()) {
      dashboard.push({ ref: 'ABCDE'[j] + row, formula: 'SUBTOTAL(' + code + ',' + sheet + '!C2:C8)' })
    }
    dashboard.push({ ref: 'F' + row, formula: i % 2 ? '2*B' + row : 'B' + row + '*2' },
      { ref: 'G' + row, formula: 'SUBTOTAL(109,' + sheet + '!E2:E8)' })
  }
  return { ...sheets, Dashboard: dashboard }
}

export const dashboardBook = () => controlSheets(grids())

export async function readDashboard(bytes: Uint8Array, saved: boolean) {
  const values = await readControlSheets(grids(), bytes, saved)
  const zip = await JSZip.loadAsync(bytes)
  const cases = []
  for (const [i, { sheet, fields }] of spec.cases.entries()) {
    const xml = parseXml(await zip.file('xl/worksheets/sheet' + (i + 1) + '.xml')!.async('string'))
    const filters = getChildren(xml, 'autoFilter')
    const hidden = getChildren(getChildren(xml, 'sheetData')[0], 'row')
      .filter(row => ['true', '1'].includes(attrs(row).hidden)).map(row => Number(attrs(row).r))
    if (!saved) {
      assert.equal(filters.length + hidden.length, 0, "preset filter")
      continue
    }
    assert.equal(filters.length, 1)
    assert.equal(attrs(filters[0]).ref, 'A1:E8')
    assert.deepEqual(getChildren(filters[0], 'filterColumn').map(f => Number(attrs(f).colId) + 1),
      fields.map(field => field[0]))
    assert.ok(hidden.every(r => r >= 2 && r <= 8))
    const visible = spec.rows.slice(1).map((_, j) => j + 2).filter(r => !hidden.includes(r))
    const results = values[spec.cases.length].slice(i * 7, i * 7 + 7)
    assert.ok([...values[i], ...results].every(v => typeof v === 'number'))
    cases.push({ sheet, visible, results, products: values[i] })
  }
  return cases
}
