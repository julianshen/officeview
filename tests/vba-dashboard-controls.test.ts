import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { planChain } from '../src/xlsx/vba/chain'
import { addr } from './helpers/vba-lookup-plan'
import capture from '../validation/vba-native/2026-12-29/dashboard-excel.json'
import { dashboardBook, filterCommands, readDashboard } from '../scripts/vba-dashboard-grid'

it('starts with no filters, hidden rows or cached formulas', async () => {
  expect(await readDashboard(await dashboardBook(), false)).toEqual([])
  const commands = filterCommands()
  expect(commands).toHaveLength(8)
  expect(commands[4]).toContain('worksheet "Combined" of wb) field 1 criteria1 ">=100" operator autofilter and criteria2 "<500"')
  expect(commands[5]).toContain('worksheet "Combined" of wb) field 2 criteria1 "="')
})
it.each([
  [1, '<row r="2"', '<row hidden="1" r="2"', 'preset filter'],
  [1, '<f>C2*D2</f>', '<f>C2*D2</f><v>4</v>', 'seeded output'],
  [8, 'Data!C2:C8', 'Data!C3:C8', 'invalid A1'],
] as const)('rejects a modified control on sheet %i (%s)', async (sheet, before, after, error) => {
  const zip = await JSZip.loadAsync(await dashboardBook())
  const path = 'xl/worksheets/sheet' + sheet + '.xml'
  const xml = await zip.file(path)!.async('string')
  expect(xml).toContain(before)
  zip.file(path, xml.replace(before, after))
  await expect(readDashboard(await zip.generateAsync({ type: 'uint8array' }), false)).rejects.toThrow(error)
})

it('plans the actual control formulas using Excel’s saved visibility without reading hidden inputs', async () => {
  const doc = await parseXlsx(await OfficePackage.load(await dashboardBook()), { valuePolicy: 'cached' })
  const dashboard = capture.cases.length
  const sheets = doc.sheets.map(ws => new Map(ws.rows.flatMap(r => r.cells.map(c => [c.row + '/' + c.col, c] as const))))
  for (const [sheet, { visible }] of capture.cases.entries()) {
    const hidden = [2,3,4,5,6,7,8].filter(r => !visible.includes(r)).map(r => r - 1)
    const targets = [...'ABCDEFG'].map(col => addr(col + (sheet + 1), dashboard))
    const result = planChain(targets[0], cell => {
      if (cell.sheet === sheet && hidden.includes(cell.row)) throw Error('hidden control input')
      return sheets[cell.sheet].get(cell.row + '/' + cell.col)
    }, () => undefined, undefined, undefined,
    name => doc.sheets.findIndex(ws => ws.name === name), undefined, true, targets.slice(1),
    { sheet, top: 0, bottom: 7, left: 0, right: 4, hidden })
    expect(result.subtotalInputs).toEqual(visible.map(r => addr('E' + r, sheet)))
    expect(result.cells).toHaveLength(7 + visible.length)
    expect(result.outputs?.map(index => result.cells[index].cell)).toEqual(targets)
  }
})
