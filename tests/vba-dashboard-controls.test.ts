import { expect, it } from 'vitest'
import JSZip from 'jszip'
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
