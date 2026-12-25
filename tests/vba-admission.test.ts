import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { asVariant, MAIN_TYPES, VBA_PLACEHOLDER, VBA_REL_TYPE } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { parseXlsx } from '../src/xlsx/parse'
import { computeMetrics } from '../src/xlsx/render'
import { eligible } from '../src/xlsx/vba/admission'

const RELS = 'xl/_rels/workbook.xml.rels'
const WORKBOOK = 'xl/workbook.xml'
const FIRST = 'xl/worksheets/sheet1.xml'
const LAST = 'xl/worksheets/sheet2.xml'
const PROJECT = `<Relationship Id="rIdVba" Type="${VBA_REL_TYPE}" Target="vbaProject.bin"/>`

type Edit = [part: string, from: string, to: string]
async function load(...edits: Edit[]) {
  const rows = [{ r: 1, cells: [{ ref: 'A1', v: 5 }] }]
  const zip = await JSZip.loadAsync(await asVariant(await buildXlsx([{ name: 'Data', rows }, { name: 'Notes', rows }]), 'xlsm', {
    parts: { 'xl/other.bin': VBA_PLACEHOLDER },
  }))
  for (const [part, from, to] of edits) {
    const xml = await zip.file(part)!.async('string')
    expect(xml).toContain(from)
    zip.file(part, xml.replace(from, to))
  }
  return parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
/** Refusing execution must leave the values and the macro report in place. */
async function expectViewOnly(...edits: Edit[]) {
  const doc = await load(...edits)
  expect(eligible(doc)).toBe(false)
  expect(doc.macros?.[0]).toMatchObject({ kind: 'vba', part: 'xl/vbaProject.bin' })
  expect(doc.sheets.map(s => s.rows[0].cells[0].value)).toEqual([5, 5])
}
const alsoRelated = (attributes: string): Edit => [RELS, PROJECT, `${PROJECT}<Relationship Id="rIdVba2" ${attributes}/>`]
const beforeData = (part: string, xml: string): Edit => [part, '<sheetData>', `${xml}<sheetData>`]
const afterData = (part: string, xml: string): Edit => [part, '</sheetData>', `</sheetData>${xml}`]

describe('workbook admission', () => {
  it('admits one internal project with a relative or package-absolute target', async () => {
    expect(eligible(await load())).toBe(true)
    expect(eligible(await load([RELS, 'Target="vbaProject.bin"', 'Target="/xl/vbaProject.bin" TargetMode="Internal"']))).toBe(true)
  })

  it('requires a macro-enabled workbook or template main part', async () => {
    const replaceType = (type: string): Edit => ['[Content_Types].xml', MAIN_TYPES.xlsm, type]
    expect(eligible(await load(replaceType(MAIN_TYPES.xltm)))).toBe(true)
    await expectViewOnly(replaceType('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'))
  })

  it('rejects a dangling second relationship even when only one project is detected', async () => {
    const doc = await load(alsoRelated(`Type="${VBA_REL_TYPE}" Target="absent.bin"`))
    expect(doc.macros).toHaveLength(1)
    expect(eligible(doc)).toBe(false)
  })

  it.each<[string, Edit]>([
    ['is missing', [RELS, PROJECT, '']],
    ['is external', [RELS, PROJECT, PROJECT.replace('/>', ' TargetMode="External"/>')]],
    ['has a foreign type', [RELS, VBA_REL_TYPE, 'urn:example/vbaProject']],
    ['is repeated for the same part', alsoRelated(`Type="${VBA_REL_TYPE}" Target="vbaProject.bin"`)],
    ['is joined by a second project', alsoRelated(`Type="${VBA_REL_TYPE}" Target="other.bin"`)],
    ['is joined by an external project', alsoRelated(`Type="${VBA_REL_TYPE}" Target="https://example.invalid/v.bin" TargetMode="External"`)],
  ])('reports but does not admit a project whose relationship %s', async (_, edit) => {
    await expectViewOnly(edit)
  })

  it.each<[string, Edit]>([
    ['merged range', afterData(LAST, '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>')],
    ['duplicate sheet name regardless of case', [WORKBOOK, '<sheet name="Notes"', '<sheet name="data"']],
    ['zero default row height', beforeData(LAST, '<sheetFormatPr defaultRowHeight="0"/>')],
    ['very hidden later sheet', [WORKBOOK, '<sheet name="Notes"', '<sheet state="veryHidden" name="Notes"']],
    ['hidden column', beforeData(LAST, '<cols><col min="3" max="3" width="9" hidden="true"/></cols>')],
    ['zero-width column', beforeData(LAST, '<cols><col min="3" max="3" width="0" customWidth="1"/></cols>')],
    ['hidden row without cells', [LAST, '</sheetData>', '<row r="9" hidden="1"/></sheetData>']],
    ['zero-height row', [LAST, '</sheetData>', '<row r="9" ht="0" customHeight="1"/></sheetData>']],
    ['rows hidden by default', beforeData(LAST, '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>')],
  ])('does not admit a workbook with a %s', async (_, edit) => {
    await expectViewOnly(edit)
  })

  it.each<[string, Edit]>([
    ['workbook protection without flags', [WORKBOOK, '<sheets>', '<workbookProtection/><sheets>']],
    ['sheet protection that is switched off', afterData(LAST, '<sheetProtection sheet="0"/>')],
    ['protected ranges without sheet protection', afterData(LAST, '<protectedRanges><protectedRange name="Rates" sqref="A1"/></protectedRanges>')],
  ])('treats %s as protection evidence', async (_, edit) => {
    await expectViewOnly(edit)
  })

  it('does not admit a workbook whose default column width hides its columns', async () => {
    const edit = beforeData(FIRST, '<sheetFormatPr defaultRowHeight="15" defaultColWidth="0"/>')
    // The grid itself collapses the column, so this is hidden content, not a malformed attribute.
    expect(computeMetrics((await load(edit)).sheets[0]).colWidthsPx[0]).toBe(0)
    await expectViewOnly(edit)
  })
})
