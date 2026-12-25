import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { parseXlsx } from '../src/xlsx/parse'
import { eligible } from '../src/xlsx/vba/admission'

const SML_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const XML_PROLOG = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

async function parseMacroSheet(sheetXml: string) {
  const base = await buildXlsx([{ name: 'Sheet1', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }])
  const bytes = await asVariant(base, 'xlsm', {
    parts: { 'xl/worksheets/sheet1.xml': sheetXml },
  })
  return parseXlsx(await OfficePackage.load(bytes))
}

describe('VBA workbook admission raw worksheet XML checks', () => {
  it('admits a valid SpreadsheetML worksheet with visible columns and rows', async () => {
    const doc = await parseMacroSheet(
      `${XML_PROLOG}
      <worksheet xmlns="${SML_NS}">
        <cols><col min="1" max="1" width="12"/></cols>
        <sheetData>
          <row r="1" ht="18"><c r="A1"><v>42</v></c></row>
        </sheetData>
      </worksheet>`,
    )
    expect(doc.sheets).toHaveLength(1)
    expect(eligible(doc)).toBe(true)
  })

  it.each([SML_NS, 'http://purl.oclc.org/ooxml/spreadsheetml/main'])('admits a prefixed worksheet in %s', async uri => {
    const doc = await parseMacroSheet(`<x:worksheet xmlns:x="${uri}"><x:sheetData/></x:worksheet>`)
    expect(eligible(doc)).toBe(true)
  })

  it.each([
    '<cols><col min="1" max="1"/></cols><cols><col min="2" max="2" hidden="1"/></cols><sheetData/>',
    '<cols><col min="1" max="1"/></cols><cols><col min="2" max="2" width="0"/></cols><sheetData/>',
    '<sheetData><row r="1"/><row r="1" hidden="1"/></sheetData>',
    '<sheetData><row r="1"/><row r="1" ht="0" customHeight="1"/></sheetData>',
    '<sheetData/><sheetData><row r="1" hidden="1"/></sheetData>',
    '<sheetData/><mergeCells count="0"/><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
    '<sheetFormatPr/><sheetFormatPr zeroHeight="1"/><sheetData/>',
    '<x:cols><x:col min="1" max="1" hidden="1"/></x:cols><cols/><sheetData/>',
    '<sheetData><x:row r="1" hidden="1"/><row r="2"/></sheetData>',
    '<sheetData><row r="1" hidden="1" x:hidden="0"/></sheetData>',
  ])('withholds eligibility when normalization can discard visibility evidence in %s', async body => {
    const doc = await parseMacroSheet(`<worksheet xmlns="${SML_NS}" xmlns:x="${SML_NS}">${body}</worksheet>`)
    expect(doc.sheets).toHaveLength(1)
    expect(eligible(doc)).toBe(false)
  })

  it.each([
    `<chartsheet xmlns="${SML_NS}"><sheetData/></chartsheet>`,
    '<worksheet xmlns="urn:other"><sheetData/></worksheet>',
    '<worksheet><sheetData/></worksheet>',
    `<x:worksheet xmlns="${SML_NS}" xmlns:x="urn:other"><sheetData/></x:worksheet>`,
    `<worksheet xmlns="${SML_NS}"><worksheet><sheetData/></worksheet></worksheet>`,
  ])('keeps viewing available but refuses an unverified worksheet root %s', async xml => {
    const doc = await parseMacroSheet(xml)
    expect(doc.sheets).toHaveLength(1)
    expect(eligible(doc)).toBe(false)
  })

  it.each([
    ['xl/workbook.xml', '<sheet ', '<sheet xmlns:x="urn:other" state="hidden" x:state="visible" '],
    ['xl/workbook.xml', '</sheets>', '</sheets><sheets/>'],
    ['xl/_rels/workbook.xml.rels', '<Relationship ', '<Relationship xmlns:x="urn:other" x:Type="urn:other" '],
    ['[Content_Types].xml', '<Override ', '<Override xmlns:x="urn:other" x:ContentType="urn:other" '],
  ])('refuses ambiguous package evidence in %s (%s)', async (path, before, after) => {
    const zip = await JSZip.loadAsync(await asVariant(await buildXlsx([{ name: 'Data', rows: [] }]), 'xlsm'))
    const text = await zip.file(path)!.async('string')
    expect(text).toContain(before)
    zip.file(path, text.replace(before, after))
    const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    expect(doc.sheets).toHaveLength(1)
    expect(eligible(doc)).toBe(false)
  })

  it('refuses a pivot relationship hidden by a prefix collision', async () => {
    const zip = await JSZip.loadAsync(await asVariant(await buildXlsx([{ name: 'Data', rows: [] }]), 'xlsm'))
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships" xmlns:x="urn:other">' +
      '<Relationship Id="a" Type="urn:test/pivotTable" Target="a"/><x:Relationship Id="b" Type="urn:other" Target="b"/></Relationships>')
    const doc = await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    expect(eligible(doc)).toBe(false)
  })
})
