import { readFileSync } from 'node:fs'
import { expect, test } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx, type XlsxCellSpec, type XlsxSheetSpec } from '../src/testdata/ooxml-builders'
import { parseXlsx } from '../src/xlsx/parse'
import { round15 } from '../src/xlsx/formula/evaluator'
import { evaluateWorkbookFormulas, noteWorkbookCellsChanged, recomputeDependents, restoreDependentFormulaValues } from '../src/xlsx/formula/workbook'
import type { XlsxCell, XlsxDocument } from '../src/xlsx/types'

// Excel for Mac 16.118.1 recorded these raw binary64 results (17 significant
// digits). A formula cell hands its RAW result to the formulas that read it;
// only the published cell value is held to 15 significant digits.
const fixture = JSON.parse(readFileSync('validation/vba-native/2026-12-27/precision.json', 'utf8')) as { results: Array<{ cell: string; savedFormula: string; raw: string }> }
const recorded = new Map(fixture.results.map(r => [r.cell, r]))
const excelRaw = (cell: string) => Number(recorded.get(cell)!.raw)
const excelFormula = (cell: string) => recorded.get(cell)!.savedFormula

const RESIDUAL = 0.1 + 0.2 - 0.3
const AMPLIFIED = RESIDUAL * 1e17

async function load(sheets: XlsxSheetSpec[]): Promise<XlsxDocument> {
  const doc = await parseXlsx(await OfficePackage.load(await buildXlsx(sheets)))
  evaluateWorkbookFormulas(doc)
  return doc
}
function column(formulas: Record<string, string>): XlsxCellSpec[][] {
  return Object.entries(formulas).map(([ref, formula]) => [{ ref, formula }])
}
function sheetOf(name: string, formulas: Record<string, string>): XlsxSheetSpec {
  return { name, rows: column(formulas).map((cells) => ({ r: Number(cells[0].ref.replace(/\D+/g, '')), cells })) }
}
function cellOf(doc: XlsxDocument, ref: string, sheet = 0): XlsxCell {
  const cell = doc.sheets[sheet].rows.flatMap(r => r.cells).find(c => c.ref === ref)
  if (!cell) throw new Error(`no cell ${ref}`)
  return cell
}
// The engine addresses cells from zero: B1 is column 1, row 0.
const B1 = { sheetId: 0, rect: { minRow: 0, minCol: 1, maxRow: 0, maxCol: 1 } }
const b1Is2 = (_sheet: string, col: number, row: number) => (col === 1 && row === 0 ? 2 : undefined)
const valueOf = (doc: XlsxDocument, ref: string, sheet = 0) => cellOf(doc, ref, sheet).value

test('the fixture rows under test are the ones Excel recorded', () => {
  expect(excelFormula('A1')).toBe('0.1+0.2')
  expect(excelFormula('A7')).toBe('(A1-0.3)*100000000000000000')
  expect(excelFormula('A9')).toBe('(A1-0.3)')
  expect(excelFormula('A10')).toBe('ROUNDUP(A1,1)')
  expect(excelRaw('A1')).toBe(0.1 + 0.2)
  expect(excelRaw('A7')).toBe(AMPLIFIED)
  expect(excelRaw('A9')).toBe(RESIDUAL)
})

test('Excel A1, A7, A9: a dependent formula reads the raw result of the formula it references', async () => {
  const doc = await load([sheetOf('Sheet1', {
    A1: excelFormula('A1'),
    A7: excelFormula('A7'),
    A9: excelFormula('A9'),
  })])
  expect(valueOf(doc, 'A1')).toBe(round15(excelRaw('A1')))
  expect(valueOf(doc, 'A7')).toBe(round15(excelRaw('A7')))
  expect(valueOf(doc, 'A9')).toBe(round15(excelRaw('A9')))
})

test('Excel A10: ROUNDUP of a referenced formula cell rounds its raw result as Excel does', async () => {
  const doc = await load([sheetOf('Sheet1', { A1: excelFormula('A1'), A10: excelFormula('A10') })])
  expect(valueOf(doc, 'A10')).toBe(excelRaw('A10'))
})

test('the published value of a formula cell stays at 15 significant digits', async () => {
  const doc = await load([sheetOf('Sheet1', { A1: '0.1+0.2', A2: '4.35*100', A3: '(A1-0.3)*100000000000000000' })])
  expect(valueOf(doc, 'A1')).toBe(0.3)
  expect(valueOf(doc, 'A2')).toBe(435)
  expect(String(valueOf(doc, 'A3'))).toBe('5.55111512312578')
})

test('the residual survives a chain of formula cells', async () => {
  const doc = await load([sheetOf('Sheet1', {
    A1: '0.1+0.2',
    A2: '(A1)',
    A3: '(A2+0)',
    A4: '(A3-0.3)*100000000000000000',
  })])
  expect(valueOf(doc, 'A4')).toBe(round15(AMPLIFIED))
})

test('a range over formula cells carries raw values', async () => {
  const doc = await load([sheetOf('Sheet1', {
    A1: '0.1+0.2',
    A2: '(SUM(A1:A1)-0.3)*100000000000000000',
    A3: '(SUM(A1:A1,0)-0.3)*100000000000000000',
    A4: '(MAX(A1:A1)-0.3)*100000000000000000',
    A5: '(INDEX(A1:A1,1)-0.3)*100000000000000000',
  })])
  for (const ref of ['A2', 'A3', 'A4', 'A5']) expect(valueOf(doc, ref), ref).toBe(round15(AMPLIFIED))
})

test('a sum of several formula cells adds their raw results', async () => {
  // Each 0.1+0.2 carries a residual that 15 digits would erase.
  const expected = ((0.1 + 0.2) + (0.1 + 0.2) - 0.6) * 1e17
  const doc = await load([sheetOf('Sheet1', {
    A1: '0.1+0.2',
    A2: '0.1+0.2',
    A3: '(SUM(A1:A2)-0.6)*100000000000000000',
  })])
  expect(expected).not.toBe(0)
  expect(valueOf(doc, 'A3')).toBe(round15(expected))
})

test('a formula on another sheet reads the raw result', async () => {
  const doc = await load([
    sheetOf('Sheet1', { A1: '0.1+0.2' }),
    sheetOf('Other', {
      A1: '(Sheet1!A1-0.3)*100000000000000000',
      A2: '(SUM(Sheet1!A1:A1)-0.3)*100000000000000000',
    }),
  ])
  expect(valueOf(doc, 'A1', 1)).toBe(round15(AMPLIFIED))
  expect(valueOf(doc, 'A2', 1)).toBe(round15(AMPLIFIED))
})

test('a dependent placed before its precedent still reads the raw result', async () => {
  const doc = await load([sheetOf('Sheet1', { A1: '(A2-0.3)*100000000000000000', A2: '0.1+0.2' })])
  expect(valueOf(doc, 'A1')).toBe(round15(AMPLIFIED))
})

test('comparisons and text still see the 15-digit value of a referenced formula cell', async () => {
  const doc = await load([sheetOf('Sheet1', {
    A1: '0.1+0.2',
    A2: 'A1=0.3',
    A3: 'A1&""',
  })])
  expect(valueOf(doc, 'A2')).toBe(true)
  expect(valueOf(doc, 'A3')).toBe('0.3')
})

test('an input cell is read exactly as stored', async () => {
  const doc = await load([{ name: 'Sheet1', rows: [
    { r: 1, cells: [{ ref: 'A1', v: 0.30000000000000004 }] },
    { r: 2, cells: [{ ref: 'A2', formula: '(A1-0.3)*100000000000000000' }] },
  ] }])
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED))
})

test('a partial recompute reads the raw result of a formula cell it does not recalculate', async () => {
  const doc = await load([{ name: 'Sheet1', rows: [
    { r: 1, cells: [{ ref: 'A1', formula: '0.1+0.2' }, { ref: 'B1', v: 1 }] },
    { r: 2, cells: [{ ref: 'A2', formula: '(A1-0.3)*100000000000000000*B1' }] },
  ] }])
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED))
  recomputeDependents(doc, [B1], { readCellValue: b1Is2 })
  expect(valueOf(doc, 'A1')).toBe(0.3)
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED * 2))
})

test('a formula cell whose published value was replaced is read as published', async () => {
  const doc = await load([{ name: 'Sheet1', rows: [
    { r: 1, cells: [{ ref: 'A1', formula: '0.1+0.2' }, { ref: 'B1', v: 1 }] },
    { r: 2, cells: [{ ref: 'A2', formula: '(A1-0.3)*100000000000000000*B1' }] },
  ] }])
  cellOf(doc, 'A1').value = 0.5
  recomputeDependents(doc, [B1], { readCellValue: b1Is2 })
  expect(valueOf(doc, 'A2')).toBe(round15((0.5 - 0.3) * 1e17 * 2))
})

const partial = (): Promise<XlsxDocument> => load([{ name: 'Sheet1', rows: [
  { r: 1, cells: [{ ref: 'A1', formula: '0.1+0.2' }, { ref: 'B1', v: 1 }] },
  { r: 2, cells: [{ ref: 'A2', formula: '(A1-0.3)*100000000000000000*B1' }] },
] }])
const recomputeA2 = (doc: XlsxDocument) => recomputeDependents(doc, [B1], { readCellValue: b1Is2 })

test('a formula cell whose formula text changed is read as published, though it shows the same value', async () => {
  const doc = await partial()
  cellOf(doc, 'A1').formula = '0.3'
  recomputeA2(doc)
  expect(valueOf(doc, 'A1')).toBe(0.3)
  expect(valueOf(doc, 'A2')).toBe(0)
})

test('a formula cell turned into an input of the same value is read as that input', async () => {
  const doc = await partial()
  const a1 = cellOf(doc, 'A1')
  delete a1.formula
  a1.value = 0.3
  recomputeA2(doc)
  expect(valueOf(doc, 'A2')).toBe(0)
})

test('restoring the saved values drops the raw results of the pass they replace', async () => {
  // Saved caches are kept on load. A1 is saved as 0.3; recomputed with B1 = 2 it is 0.1+0.1*2, which also
  // publishes 0.3 but carries a residual. Restoring puts the saved 0.3 back, and the residual must go with it.
  const doc = await load([{ name: 'Sheet1', rows: [
    { r: 1, cells: [{ ref: 'A1', v: 0.3, formula: '0.1+0.1*B1' }, { ref: 'B1', v: 1 }, { ref: 'C1', v: 1 }] },
    { r: 2, cells: [{ ref: 'A2', v: 7, formula: '(A1-0.3)*100000000000000000+C1' }] },
  ] }])
  expect(valueOf(doc, 'A1')).toBe(0.3)
  recomputeDependents(doc, [B1], { readCellValue: b1Is2 })
  expect(valueOf(doc, 'A1')).toBe(0.3)
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED + 1))
  restoreDependentFormulaValues(doc)
  expect(valueOf(doc, 'A1')).toBe(0.3)
  expect(valueOf(doc, 'A2')).toBe(7)
  const C1 = { sheetId: 0, rect: { minRow: 0, minCol: 2, maxRow: 0, maxCol: 2 } }
  recomputeDependents(doc, [C1], { readCellValue: (_sheet, col, row) => (col === 2 && row === 0 ? 3 : undefined) })
  expect(valueOf(doc, 'A2')).toBe(3)
})

test('a raw result recorded for one document does not answer for another that shares the cell', async () => {
  const doc = await partial()
  const other = await partial()
  const shared = cellOf(doc, 'A1')
  const row = other.sheets[0].rows.find(r => r.index === shared.row)!
  row.cells[row.cells.findIndex(c => c.ref === 'A1')] = shared
  noteWorkbookCellsChanged(other)
  recomputeDependents(other, [B1], { readCellValue: b1Is2 })
  expect(valueOf(other, 'A2')).toBe(0)
  recomputeA2(doc)
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED * 2))
})

test('an array formula result is published as before', async () => {
  const doc = await load([sheetOf('Sheet1', { A1: '0.1+0.2', A2: 'SUM({1,2}*A1)' })])
  expect(valueOf(doc, 'A2')).toBe(0.9)
})

test('restoring a snapshot that was itself computed reinstates its raw result', async () => {
  const doc = await load([{ name: 'Sheet1', rows: [
    { r: 1, cells: [{ ref: 'A1', formula: '0.1+0.1*B1' }, { ref: 'B1', v: 2 }, { ref: 'C1', v: 1 }] },
    { r: 2, cells: [{ ref: 'A2', formula: '(A1-0.3)*100000000000000000+C1' }] },
  ] }])
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED + 1))
  recomputeDependents(doc, [B1])
  restoreDependentFormulaValues(doc)
  expect(valueOf(doc, 'A1')).toBe(0.3)
  const C1 = { sheetId: 0, rect: { minRow: 0, minCol: 2, maxRow: 0, maxCol: 2 } }
  recomputeDependents(doc, [C1], { readCellValue: (_sheet, col, row) => (col === 2 && row === 0 ? 3 : undefined) })
  expect(valueOf(doc, 'A2')).toBe(round15(AMPLIFIED + 3))
})

function spillDoc(): XlsxDocument {
  const cell = (ref: string, col: number, row: number, formula: string): XlsxCell =>
    ({ ref, col, row, value: null, styleIndex: 0, hasCachedValue: false, formula })
  const cells = [
    cell('A1', 0, 0, '0.1+0.2'), cell('A2', 0, 1, '0.1+0.2'),
    cell('C1', 2, 0, 'A1:A2+0'),
    cell('E1', 4, 0, '(C1-0.3)*100000000000000000'), cell('F1', 5, 0, '(SUM(C1:C2)-0.6)*100000000000000000'),
    cell('E2', 4, 1, '(C2-0.3)*100000000000000000'),
  ]
  const rows = [0, 1].map(index => ({ index, cells: cells.filter(c => c.row === index) }))
  return { sheets: [{ name: 'Sheet1', sheetId: 'sheet1', workbookIndex: 0, cols: [], merges: [], mergeRanges: [], rows }], definedNames: [], tables: [] } as unknown as XlsxDocument
}

test('a spill follower hands on the same raw element as its anchor and publishes 15 digits', () => {
  const doc = spillDoc()
  evaluateWorkbookFormulas(doc, { forceRecalc: true, arrayMode: 'dynamic' })
  const follower = doc.sheets[0].rows[1].cells.find(c => c.col === 2)
  expect(follower?.value).toBe(0.3)
  expect(valueOf(doc, 'C1')).toBe(0.3)
  expect(valueOf(doc, 'E1')).toBe(round15(AMPLIFIED))
  expect(valueOf(doc, 'E2')).toBe(round15(AMPLIFIED))
  expect(valueOf(doc, 'F1')).toBe(round15(((0.1 + 0.2) + (0.1 + 0.2) - 0.6) * 1e17))
})

test('a partial recompute reads the raw element of a spill anchor and follower it does not recalculate', () => {
  const doc = spillDoc()
  const options = { forceRecalc: true, arrayMode: 'dynamic' as const }
  doc.sheets[0].rows[0].cells.push({ ref: 'H1', col: 7, row: 0, value: 1, styleIndex: 0, hasCachedValue: true } as XlsxCell)
  cellOf(doc, 'E1').formula = '(C1-0.3)*100000000000000000*H1'
  cellOf(doc, 'E2').formula = '(C2-0.3)*100000000000000000*H1'
  evaluateWorkbookFormulas(doc, options)
  const H1 = { sheetId: 0, rect: { minRow: 0, minCol: 7, maxRow: 0, maxCol: 7 } }
  const result = recomputeDependents(doc, [H1], { arrayMode: 'dynamic', readCellValue: (_s, col, row) => (col === 7 && row === 0 ? 2 : undefined) })
  expect(result.readers).not.toContain('sheet1!2:0')
  expect(valueOf(doc, 'E1')).toBe(round15(AMPLIFIED * 2))
  expect(valueOf(doc, 'E2')).toBe(round15(AMPLIFIED * 2))
})

test('a whole-column sum over a formula cell carries its raw result', async () => {
  const doc = await load([{ name: 'Sheet1', rows: [
    { r: 1, cells: [{ ref: 'A1', formula: '0.1+0.2' }, { ref: 'B1', formula: '(SUM(A:A)-0.3)*100000000000000000' }] },
  ] }])
  expect(valueOf(doc, 'B1')).toBe(round15(AMPLIFIED))
})
