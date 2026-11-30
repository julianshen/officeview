/**
 * Large-open-speed Part D (D2): asked with `seedXml`, the `visible-only` projection hands `parseXml`-equal trees to the projected package for
 * the xlsx worksheets and shared strings it passed through byte-identical, so their first `xml()` reads no text. Every
 * part the strip rewrote, or whose tree the converter cannot prove, is read and parsed as before. Each case keeps a
 * seeded control part in the same package, so a "not seeded" result cannot pass on a projection that seeds nothing.
 */
import { describe, expect, spyOn, test } from 'bun:test'
import JSZip from 'jszip'
import { OfficePackage } from '../../src/core/zip'
import { parseXml } from '../../src/core/xml'
import { parseXlsx } from '../../src/xlsx/parse'
import { projectPackage, projectPackageForTests, type Format } from '../src/policy'
import { oneMillionSort } from './sheet-fixtures'
import { sameOrdered } from './xml-ordered-compare'
import { rejectionMessage } from './fixtures/rejection'

const SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const PROLOG = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const workbook = `${PROLOG}<workbook xmlns="${SHEET_NS}" xmlns:r="rel"><sheets><sheet name="A" sheetId="1" r:id="s1"/><sheet name="B" sheetId="2" r:id="s2"/></sheets></workbook>`
const rels = '<Relationships><Relationship Id="s1" Target="worksheets/sheet1.xml"/><Relationship Id="s2" Target="worksheets/sheet2.xml"/></Relationships>'
const sheet = (rows: string) => `${PROLOG}<worksheet xmlns="${SHEET_NS}"><sheetData>${rows}</sheetData></worksheet>`
/** Uses shared strings 0 and 1. */
const control = sheet('<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1"><v>3.5</v></c></row>')
const strings = (n: number) => `${PROLOG}<sst xmlns="${SHEET_NS}" count="${n}" uniqueCount="${n}">${Array.from({ length: n }, (_, i) => `<si><t>S${i}</t></si>`).join('')}</sst>`

async function load(parts: Record<string, string | Uint8Array>): Promise<OfficePackage> {
  const zip = new JSZip()
  for (const [p, data] of Object.entries(parts)) zip.file(p, data)
  return OfficePackage.load(await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }))
}

function xlsx(sheet2: string | Uint8Array, sst = strings(2)): Record<string, string | Uint8Array> {
  return { 'xl/workbook.xml': workbook, 'xl/_rels/workbook.xml.rels': rels, 'xl/worksheets/sheet1.xml': control, 'xl/worksheets/sheet2.xml': sheet2, 'xl/sharedStrings.xml': sst }
}

/** The projection (through the test seam, so the parts an edit marked are visible) and its `text` spy. */
async function project(parts: Record<string, string | Uint8Array>, format: Format = 'xlsx', seedXml = true) {
  let changed: ReadonlySet<string> = new Set()
  const projected = await projectPackageForTests(await load(parts), format, { onTrees(_, marked) { changed = new Set(marked) } }, { seedXml })
  const text = spyOn(projected.pkg, 'text')
  const reads = (path: string) => text.mock.calls.filter(([p]) => p === path).length
  return { pkg: projected.pkg, changed, reads }
}

/** `xml(path)` takes no `text` read and equals `parseXml` of the projected bytes. */
async function expectSeeded(p: Awaited<ReturnType<typeof project>>, path: string) {
  expect(p.changed.has(path)).toBe(false)
  const node = await p.pkg.xml(path)
  expect(p.reads(path)).toBe(0)
  const bytesText = await OfficePackage.prototype.text.call(p.pkg, path)
  expect(sameOrdered(node, parseXml(bytesText!))).toBeUndefined()
}

/** `xml(path)` reads the text, once. */
async function expectRead(p: Awaited<ReturnType<typeof project>>, path: string) {
  await p.pkg.xml(path)
  expect(p.reads(path)).toBe(1)
}

describe('policy xml seeding', () => {
  test('an untouched worksheet is seeded', async () => {
    const p = await project(xlsx(sheet('<row r="1"><c r="A1"><v>1</v></c></row>')))
    await expectSeeded(p, 'xl/worksheets/sheet1.xml')
    await expectSeeded(p, 'xl/worksheets/sheet2.xml')
  })

  test('a changed sheet is not seeded', async () => {
    const p = await project(xlsx(sheet('<row r="1"><c r="A1"><v>1</v></c></row><row r="2" hidden="1"><c r="A2"><v>SECRET</v></c></row>')))
    expect(p.changed.has('xl/worksheets/sheet2.xml')).toBe(true)
    await expectRead(p, 'xl/worksheets/sheet2.xml')
    await expectSeeded(p, 'xl/worksheets/sheet1.xml')
  })

  test('a sheet with &amp;# text is not seeded and parses as before', async () => {
    const raw = sheet('<row r="1"><c r="A1" t="inlineStr"><is><t>a&amp;#65;b &#66;</t></is></c></row>')
    const p = await project(xlsx(raw))
    expect(p.changed.has('xl/worksheets/sheet2.xml')).toBe(false)
    const node = await p.pkg.xml('xl/worksheets/sheet2.xml')
    expect(p.reads('xl/worksheets/sheet2.xml')).toBe(1)
    expect(sameOrdered(node, parseXml(raw))).toBeUndefined()
    await expectSeeded(p, 'xl/worksheets/sheet1.xml')
  })

  test('a sheet with a leading BOM is not seeded, and three BOMs still fail to parse', async () => {
    // The strip decodes past one BOM and validates past a second; parseXml strips only one from the package's text.
    for (const boms of [1, 3]) {
      const p = await project(xlsx('﻿'.repeat(boms) + sheet('<row r="1"><c r="A1"><v>1</v></c></row>')))
      if (boms === 1) await expectRead(p, 'xl/worksheets/sheet2.xml')
      else expect(await rejectionMessage(p.pkg.xml('xl/worksheets/sheet2.xml'))).toContain('XML validation failed')
      expect(p.reads('xl/worksheets/sheet2.xml')).toBe(1)
      await expectSeeded(p, 'xl/worksheets/sheet1.xml')
    }
  })

  test('dropCache drops the seed', async () => {
    const p = await project(xlsx(sheet('')))
    p.pkg.dropCache()
    await expectRead(p, 'xl/worksheets/sheet1.xml')
  })

  test('a cached tree is not replaced by a seed', async () => {
    const pkg = await load(xlsx(sheet('')))
    const first = await pkg.xml('xl/worksheets/sheet1.xml')
    pkg.seedXml('xl/worksheets/sheet1.xml', parseXml(sheet('')))
    expect(await pkg.xml('xl/worksheets/sheet1.xml')).toBe(first!)
  })

  test('docx and pptx are not seeded', async () => {
    const odd = sheet('<row r="1"><c r="A1"><v>1</v></c></row>')
    const docx = await project({ 'word/document.xml': '<w:document xmlns:w="w"><w:body><w:p/></w:body></w:document>', 'xl/worksheets/sheet1.xml': odd, 'xl/sharedStrings.xml': strings(1) }, 'docx')
    const pptx = await project({ 'ppt/presentation.xml': '<p:presentation xmlns:p="p"><p:sldIdLst/></p:presentation>', 'xl/worksheets/sheet1.xml': odd, 'xl/sharedStrings.xml': strings(1) }, 'pptx')
    for (const p of [docx, pptx]) {
      expect(p.changed.has('xl/worksheets/sheet1.xml')).toBe(false)
      expect(p.changed.has('xl/sharedStrings.xml')).toBe(false)
      for (const path of ['xl/worksheets/sheet1.xml', 'xl/sharedStrings.xml']) await expectRead(p, path)
    }
    await expectRead(docx, 'word/document.xml')
    await expectRead(pptx, 'ppt/presentation.xml')
  })

  test('the full policy seeds nothing', async () => {
    const original = await load(xlsx(sheet('')))
    const projected = await projectPackage(original, 'xlsx', 'full', { seedXml: true })
    const text = spyOn(projected.pkg, 'text')
    await projected.pkg.xml('xl/worksheets/sheet1.xml')
    expect(text.mock.calls.filter(([p]) => p === 'xl/worksheets/sheet1.xml').length).toBe(1)
  })

  test('sharedStrings is seeded when untouched and not when purged', async () => {
    const kept = await project(xlsx(sheet('')))
    await expectSeeded(kept, 'xl/sharedStrings.xml')
    const purged = await project(xlsx(sheet(''), strings(3)))
    expect(purged.changed.has('xl/sharedStrings.xml')).toBe(true)
    await expectRead(purged, 'xl/sharedStrings.xml')
    await expectSeeded(purged, 'xl/worksheets/sheet1.xml')
  })

  test('only worksheets and shared strings are seeded', async () => {
    const p = await project(xlsx(sheet('')))
    for (const path of ['xl/workbook.xml', 'xl/_rels/workbook.xml.rels']) {
      expect(p.changed.has(path)).toBe(false)
      await expectRead(p, path)
    }
  })

  test('without the seedXml option nothing is seeded', async () => {
    const p = await project(xlsx(sheet('')), 'xlsx', false)
    for (const path of ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/sharedStrings.xml']) {
      expect(p.changed.has(path)).toBe(false)
      await expectRead(p, path)
    }
    const original = await load(xlsx(sheet('')))
    const plain = await projectPackage(original, 'xlsx', 'visible-only')
    const text = spyOn(plain.pkg, 'text')
    await plain.pkg.xml('xl/worksheets/sheet1.xml')
    expect(text.mock.calls.filter(([p]) => p === 'xl/worksheets/sheet1.xml').length).toBe(1)
  })

  test('a refused projection seeds nothing', async () => {
    expect(await rejectionMessage(project(xlsx('<worksheet><sheetData></worksheet>')))).toContain('unsupported-format')
  })
})

describe('policy xml seeding at scale', () => {
  test('the million-row sheet is seeded on a visible-only projection and parseXlsx reads no text for it', async () => {
    const original = await OfficePackage.load(await oneMillionSort())
    const projected = await projectPackage(original, 'xlsx', 'visible-only', { seedXml: true })
    const text = spyOn(projected.pkg, 'text')
    const doc = await parseXlsx(projected.pkg, { valuePolicy: 'cached', shareCellStyles: true })
    const sheetReads = text.mock.calls.filter(([p]) => p === 'xl/worksheets/sheet1.xml')
    console.log(`million-row probe: text() calls for xl/worksheets/sheet1.xml = ${sheetReads.length}; all text() paths = ${JSON.stringify(text.mock.calls.map(([p]) => p))}`)
    expect(projected.pkg.has('xl/worksheets/sheet1.xml')).toBe(true)
    expect(sheetReads.length).toBe(0)
    expect(doc.sheets.length).toBe(1)
  }, 180_000)
})
