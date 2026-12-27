import { expect, test } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { parseXlsx } from '../src/xlsx/parse'
import { round15 } from '../src/xlsx/formula/evaluator'
import { evaluateWorkbookFormulas } from '../src/xlsx/formula/workbook'
import calendar from '../validation/vba-native/2026-12-27/calendar.json'
import capture from '../validation/vba-native/2026-12-27/consumers.json'

test('comparisons, criteria, lookups and truncation consume the same two Excel results differently', async () => {
  const data = capture.results.filter(([ref]) => ref !== 'Z1')
  expect(data).toHaveLength(34)
  const rows = data.map(([ref, formula], i) => ({
    r: i + 1,
    // Supply the equivalent string literal for the unsupported REPT call.
    cells: [{ ref, formula: formula.replace('REPT("a",450)', '"' + 'a'.repeat(450) + '"') }],
  }))
  const doc = await parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'Data', rows }])))
  evaluateWorkbookFormulas(doc, { forceRecalc: true })
  const cells = doc.sheets[0].rows.flatMap(r => r.cells)
  expect(cells).toHaveLength(data.length)
  for (const [i, [ref, formula, raw]] of data.entries()) {
    expect(cells[i].ref).toBe(ref)
    expect(cells[i].value, ref + ' ' + formula).toBe(round15(Number(raw)))
  }
})

test.each(calendar)('distinguishes formatted dates from whole-day arithmetic ($inputSha256)', async ({ results }) => {
  const data = results.filter(([ref]) => ref !== 'Z1')
  const rows = data.map(([ref, formula], i) => ({ r: i + 1, cells: [{ ref, formula }] }))
  const doc = await parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'Data', rows }])))
  evaluateWorkbookFormulas(doc, { forceRecalc: true })
  const cells = doc.sheets[0].rows.flatMap(r => r.cells)
  expect(cells).toHaveLength(data.length)
  for (const [i, [ref, formula, raw]] of data.entries()) {
    expect(cells[i].ref).toBe(ref)
    expect(cells[i].value, ref + ' ' + formula).toBe(formula.startsWith('TEXT(') ? raw : round15(Number(raw)))
  }
})
