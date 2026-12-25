import { expect, test } from 'bun:test'
import JSZip from 'jszip'
import { OfficePackage } from '../../src/core/zip'
import { admit, projectPackage } from '../src/policy'
import { parseXlsx } from '../../src/xlsx/parse'
import { parseDocx } from '../../src/docx/parse'
import { buildDocx, buildPptx, buildXlsx } from '../../src/testdata/ooxml-builders'
import { asVariant, hasMacros, MAIN_TYPES, type MacroVariant } from '../../src/testdata/macro-fixtures'

const docx = () => buildDocx([{ runs: [{ text: 'Hello macro' }] }])
const xlsx = () => buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }])
const pptx = () => buildPptx([{ paragraphs: [{ runs: [{ text: 'Hi' }] }] }])
const base = { d: docx, x: xlsx, p: pptx }
const formatOf = { d: 'docx', x: 'xlsx', p: 'pptx' } as const
const dirOf = { d: 'word', x: 'xl', p: 'ppt' }
const variants = Object.keys(MAIN_TYPES) as MacroVariant[]
const letterOf = (v: MacroVariant) => v[0] as 'd' | 'x' | 'p'

test.each(variants)('admission accepts %s as its base format', async variant => {
  expect(admit(await asVariant(await base[letterOf(variant)](), variant))).toEqual({ ok: true, format: formatOf[letterOf(variant)] })
})

test('admission still refuses a main part with an unknown content type', async () => {
  const zip = await JSZip.loadAsync(await xlsx())
  const ct = await zip.file('[Content_Types].xml')!.async('string')
  zip.file('[Content_Types].xml', ct.replace('spreadsheetml.sheet.main+xml', 'spreadsheetml.sheet.binary.macroEnabled.main'))
  expect(admit(await zip.generateAsync({ type: 'uint8array' }))).toEqual({ ok: false, code: 'unsupported-format' })
})

test.each(variants.filter(hasMacros))('visible-only strips the VBA project of %s and says so', async variant => {
  const letter = letterOf(variant), dir = dirOf[letter]
  const pkg = await OfficePackage.load(await asVariant(await base[letter](), variant, { signed: true }))
  const out = await projectPackage(pkg, formatOf[letter], 'visible-only')
  expect(out.pkg.paths().filter(p => /vba/i.test(p))).toEqual([])
  expect(out.diagnostics.filter(d => d.code === 'macros-stripped').map(d => d.part).sort()).toEqual([`${dir}/vbaProject.bin`, `${dir}/vbaProjectSignature.bin`])
  const main = { d: 'document.xml', x: 'workbook.xml', p: 'presentation.xml' }[letter]
  expect(await out.pkg.text(`${dir}/_rels/${main}.rels`)).not.toContain('vbaProject')
  expect(await out.pkg.text('[Content_Types].xml')).not.toContain('vbaProjectSignature')
})

test('visible-only strips a project stored under another name, and Word\'s VBA data', async () => {
  const zip = await JSZip.loadAsync(await asVariant(await docx(), 'docm', {
    parts: { 'word/vbaData.xml': '<wne:vbaSuppData xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml"><wne:mcds><wne:mcd wne:macroName="SECRET.MACRO"/></wne:mcds></wne:vbaSuppData>', 'word/code/project.dat': 'macro bytes' },
    mainRels: '<Relationship Id="rIdData" Type="http://schemas.microsoft.com/office/2006/relationships/wordVbaData" Target="vbaData.xml"/>',
  }))
  zip.remove('word/vbaProject.bin')
  const rels = await zip.file('word/_rels/document.xml.rels')!.async('string')
  zip.file('word/_rels/document.xml.rels', rels.replace('Target="vbaProject.bin"', 'Target="code/project.dat"'))
  const out = await projectPackage(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })), 'docx', 'visible-only')
  expect(out.pkg.paths()).not.toContain('word/code/project.dat')
  expect(out.pkg.paths()).not.toContain('word/vbaData.xml')
  expect(out.diagnostics.filter(d => d.code === 'macros-stripped').map(d => d.part).sort()).toEqual(['word/code/project.dat', 'word/vbaData.xml'])
  const parsed = await parseDocx(out.pkg)
  expect(parsed.macros).toBeUndefined()
  expect(JSON.stringify(parsed.sections)).toContain('Hello macro')
})

test('visible-only removes an Excel 4.0 macro sheet with its tab, shown or hidden', async () => {
  for (const state of ['', ' state="hidden"']) {
    const zip = await JSZip.loadAsync(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }, { name: 'After', rows: [{ r: 1, cells: [{ ref: 'A1', v: 8 }] }] }]))
    zip.file('xl/macrosheets/sheet1.xml', '<xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>HALT()</f><v>1</v></c></row></sheetData></xm:macrosheet>')
    const edit = async (path: string, from: string | RegExp, to: string) => { const text = await zip.file(path)!.async('string'), next = text.replace(from, to); if (next === text) throw new Error(`nothing replaced in ${path}`); zip.file(path, next) }
    await edit('xl/_rels/workbook.xml.rels', '</Relationships>', '<Relationship Id="rIdM" Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="macrosheets/sheet1.xml"/></Relationships>')
    // Between the two worksheets, so a sheet-scoped name after it must be renumbered.
    await edit('xl/workbook.xml', /(<sheet [^>]*name="After")/, `<sheet name="Macro1" sheetId="9" r:id="rIdM"${state}/>$1`)
    await edit('xl/workbook.xml', '</workbook>', '<definedNames><definedName name="Local" localSheetId="2">After!$A$1</definedName></definedNames></workbook>')
    const out = await projectPackage(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })), 'xlsx', 'visible-only')
    expect(out.pkg.paths().filter(p => p.includes('macrosheets'))).toEqual([])
    expect(out.diagnostics).toContainEqual({ code: 'macros-stripped', part: 'xl/macrosheets/sheet1.xml', element: 'macrosheet' })
    expect(await out.pkg.text('xl/workbook.xml')).toContain('localSheetId="1"')
    const parsed = await parseXlsx(out.pkg)
    expect(parsed.sheets.map(s => s.name)).toEqual(['Data', 'After'])
    expect(parsed.macros).toBeUndefined()
  }
})

test('full keeps the package as uploaded; the parse reports its macros', async () => {
  const pkg = await OfficePackage.load(await asVariant(await xlsx(), 'xlsm'))
  const out = await projectPackage(pkg, 'xlsx', 'full')
  expect(out.pkg).toBe(pkg)
  expect((await parseXlsx(out.pkg)).macros?.map(m => m.part)).toEqual(['xl/vbaProject.bin'])
})

test('a file without macros projects with no macro diagnostic', async () => {
  for (const [build, format] of [[docx, 'docx'], [xlsx, 'xlsx'], [pptx, 'pptx']] as const) {
    const out = await projectPackage(await OfficePackage.load(await build()), format, 'visible-only')
    expect(out.diagnostics.filter(d => d.code === 'macros-stripped')).toEqual([])
  }
})

// The session manifest says when the upload carries macros, under either content policy; the client shows one line.
import { afterAll, describe } from 'bun:test'
import { Client, start, disposePool } from './harness'
import { MACROS_NOTICE_CODE } from '../../src/core/macros'

describe('stream session', () => {
  afterAll(async () => { await disposePool() })
  for (const contentPolicy of ['visible-only', 'full'] as const) {
    test(`a macro-enabled upload opens and its manifest carries the notice (${contentPolicy})`, async () => {
      const h = await start({ doc: await asVariant(await docx(), 'docm'), policy: { contentPolicy } })
      const c = new Client(h.url)
      const m = await c.hello()
      expect(m.kind).toBe('docx')
      expect(m.units.count).toBeGreaterThan(0)
      expect(m.notices).toContain(MACROS_NOTICE_CODE)
      c.close(); h.stop()
    }, 30_000)
  }
  test('a plain upload carries no macro notice', async () => {
    const h = await start({ doc: await docx() })
    const c = new Client(h.url)
    expect((await c.hello()).notices).not.toContain(MACROS_NOTICE_CODE)
    c.close(); h.stop()
  }, 30_000)
})
