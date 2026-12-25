import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { detectMacros, MACRO_MAX_BINDINGS } from '../src/core/macros'
import { detectAndParse } from '../src/components/loadOfficeSource'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'
import { asVariant, hasMacros, MAIN_TYPES, VBA_PLACEHOLDER, type MacroVariant } from '../src/testdata/macro-fixtures'

const docx = () => buildDocx([{ runs: [{ text: 'Hello macro' }] }])
const xlsx = () => buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 7 }] }] }])
const pptx = () => buildPptx([{ paragraphs: [{ runs: [{ text: 'Hi' }] }] }])
const base = { d: docx, x: xlsx, p: pptx }
const dirOf = { d: 'word', x: 'xl', p: 'ppt' }
const parse = async (bytes: Uint8Array) => detectAndParse(await OfficePackage.load(bytes))
const edit = async (bytes: Uint8Array, change: (zip: JSZip) => Promise<void> | void) => {
  const zip = await JSZip.loadAsync(bytes)
  await change(zip)
  return zip.generateAsync({ type: 'uint8array' })
}
const replaceIn = (zip: JSZip, path: string, from: string | RegExp, to: string) => zip.file(path)!.async('string').then(text => {
  const next = text.replace(from, to)
  if (next === text) throw new Error(`nothing replaced in ${path}`)
  zip.file(path, next)
})

describe('doc.macros', () => {
  for (const variant of Object.keys(MAIN_TYPES) as MacroVariant[]) {
    const letter = variant[0] as 'd' | 'x' | 'p'
    it(`${variant}: ${hasMacros(variant) ? 'reports the VBA project' : 'reports nothing'}`, async () => {
      const doc = await parse(await asVariant(await base[letter](), variant))
      if (!hasMacros(variant)) return expect(doc.macros).toBeUndefined()
      expect(doc.macros).toEqual([{ kind: 'vba', part: `${dirOf[letter]}/vbaProject.bin`, bytes: VBA_PLACEHOLDER.length, signed: false, bindings: [] }])
    })
  }

  it('plain files report nothing', async () => {
    for (const build of [docx, xlsx, pptx]) expect((await parse(await build())).macros).toBeUndefined()
  })

  it('reports a signature part without reading it', async () => {
    const doc = await parse(await asVariant(await xlsx(), 'xlsm', { signed: true }))
    expect(doc.macros?.[0].signed).toBe(true)
  })

  it('finds the project through its relationship, wherever it is stored', async () => {
    const bytes = await edit(await asVariant(await docx(), 'docm'), async zip => {
      zip.file('word/code/project.bin', VBA_PLACEHOLDER)
      zip.remove('word/vbaProject.bin')
      await replaceIn(zip, 'word/_rels/document.xml.rels', 'Target="vbaProject.bin"', 'Target="code/project.bin"')
    })
    expect((await parse(bytes)).macros?.map(m => m.part)).toEqual(['word/code/project.bin'])
  })

  it('finds a project at the usual path when the relationship is missing', async () => {
    const bytes = await edit(await pptx(), zip => { zip.file('ppt/vbaProject.bin', VBA_PLACEHOLDER) })
    expect((await parse(bytes)).macros?.map(m => m.part)).toEqual(['ppt/vbaProject.bin'])
  })

  it('ignores a relationship whose target is missing or external', async () => {
    const bytes = await edit(await asVariant(await xlsx(), 'xlsm'), async zip => {
      zip.remove('xl/vbaProject.bin')
      await replaceIn(zip, 'xl/_rels/workbook.xml.rels', 'Target="vbaProject.bin"', 'Target="https://example.test/vbaProject.bin" TargetMode="External"')
    })
    expect((await parse(bytes)).macros).toBeUndefined()
  })
})

describe('Excel 4.0 macro sheets', () => {
  const withMacroSheet = async () => edit(await xlsx(), async zip => {
    zip.file('xl/macrosheets/sheet1.xml', '<?xml version="1.0"?><xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>HALT()</f><v>1</v></c></row></sheetData></xm:macrosheet>')
    await replaceIn(zip, 'xl/_rels/workbook.xml.rels', '</Relationships>', '<Relationship Id="rIdM" Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="macrosheets/sheet1.xml"/></Relationships>')
    await replaceIn(zip, 'xl/workbook.xml', '</sheets>', '<sheet name="Macro1" sheetId="9" r:id="rIdM"/></sheets>')
    await replaceIn(zip, '[Content_Types].xml', '</Types>', '<Override PartName="/xl/macrosheets/sheet1.xml" ContentType="application/vnd.ms-excel.macrosheet+xml"/></Types>')
  })

  it('is reported as an xlm macro', async () => {
    const doc = await parse(await withMacroSheet())
    expect(doc.macros).toEqual([{ kind: 'xlm', part: 'xl/macrosheets/sheet1.xml', bytes: expect.any(Number), signed: false, bindings: [] }])
  })

  it('stays an empty tab that is not a worksheet: its formulas are neither read nor evaluated', async () => {
    const doc = await parse(await withMacroSheet())
    if (!('sheets' in doc)) throw new Error('not a workbook')
    const tab = doc.sheets.find(s => s.name === 'Macro1')!
    expect(tab.kind).toBe('other')
    expect(tab.rows).toEqual([])
    expect(tab.diagnostics).toEqual([expect.objectContaining({ feature: 'macro-sheet' })])
    expect(doc.sheets.find(s => s.name === 'Data')!.rows[0].cells[0].value).toBe(7)
  })
})

describe('macro bindings', () => {
  it('xlsx: drawing shapes, form controls and macro names', async () => {
    const bytes = await asVariant(await xlsx(), 'xlsm', { parts: {
      'xl/drawings/drawing1.xml': '<xdr:wsDr xmlns:xdr="x"><xdr:twoCellAnchor><xdr:sp macro="[0]!Refresh" textlink=""/></xdr:twoCellAnchor><xdr:twoCellAnchor><xdr:sp macro="" textlink=""/><xdr:pic macro="Module1.Tom &amp; Jerry"/></xdr:twoCellAnchor></xdr:wsDr>',
      'xl/drawings/vmlDrawing1.vml': '<xml><v:shape><x:ClientData ObjectType="Button"><x:FmlaMacro>[0]!Button1_Click</x:FmlaMacro></x:ClientData></v:shape></xml>',
    } })
    const withName = await edit(bytes, zip => replaceIn(zip, 'xl/workbook.xml', '</workbook>', '<definedNames><definedName name="RunReport" vbProcedure="1">#N/A</definedName><definedName name="Plain">Data!$A$1</definedName></definedNames></workbook>'))
    expect((await parse(withName)).macros?.[0].bindings).toEqual([
      { where: 'xl/drawings/drawing1.xml', name: '[0]!Refresh' },
      { where: 'xl/drawings/drawing1.xml', name: 'Module1.Tom & Jerry' },
      { where: 'xl/drawings/vmlDrawing1.vml', name: '[0]!Button1_Click' },
      { where: 'xl/workbook.xml', name: 'RunReport' },
    ])
  })

  it('docx: MACROBUTTON fields and the VBA data part', async () => {
    const bytes = await edit(await asVariant(await docx(), 'docm', { parts: {
      'word/vbaData.xml': '<wne:vbaSuppData xmlns:wne="w"><wne:mcds><wne:mcd wne:macroName="PROJECT.NEWMACROS.FORMATALL" wne:name="Project.NewMacros.FormatAll"/></wne:mcds></wne:vbaSuppData>',
    } }), zip => replaceIn(zip, 'word/document.xml', /<w:p>|<w:p /, '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> MACROBUTTON  FormatAll Click here </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>$&'))
    expect((await parse(bytes)).macros?.[0].bindings).toEqual([
      { where: 'word/document.xml', name: 'FormatAll' },
      { where: 'word/vbaData.xml', name: 'PROJECT.NEWMACROS.FORMATALL' },
    ])
  })

  it('pptx: macro actions on slides', async () => {
    const bytes = await edit(await asVariant(await pptx(), 'pptm'), zip => replaceIn(zip, 'ppt/slides/slide1.xml', /<p:cNvPr ([^>]*?)\/>/, '<p:cNvPr $1><a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" r:id="" action="ppaction://macro?name=Next%20Quiz"/></p:cNvPr>'))
    expect((await parse(bytes)).macros?.[0].bindings).toEqual([{ where: 'ppt/slides/slide1.xml', name: 'Next Quiz' }])
  })

  it('are not collected from a file without macros', async () => {
    const bytes = await edit(await xlsx(), zip => { zip.file('xl/drawings/drawing1.xml', '<xdr:wsDr><xdr:sp macro="Orphan"/></xdr:wsDr>') })
    expect((await parse(bytes)).macros).toBeUndefined()
  })

  it('are capped and deduplicated', async () => {
    const shapes = Array.from({ length: MACRO_MAX_BINDINGS + 50 }, (_, i) => `<xdr:sp macro="M${i}"/><xdr:sp macro="M${i}"/>`).join('')
    const pkg = await OfficePackage.load(await asVariant(await xlsx(), 'xlsm', { parts: { 'xl/drawings/drawing1.xml': `<xdr:wsDr>${shapes}</xdr:wsDr>` } }))
    const bindings = (await detectMacros(pkg, 'xlsx'))![0].bindings
    expect(bindings).toHaveLength(MACRO_MAX_BINDINGS)
    expect(new Set(bindings.map(b => b.name)).size).toBe(MACRO_MAX_BINDINGS)
  })
})

describe('a formula that calls a VBA function', () => {
  it('shows its saved value', async () => {
    const plain = await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 77, formula: 'MyUdf(1)' }, { ref: 'B1', v: 3, formula: '1+2' }] }] }])
    const doc = await parse(await asVariant(plain, 'xlsm'))
    if (!('sheets' in doc)) throw new Error('not a workbook')
    const [a1, b1] = doc.sheets[0].rows[0].cells
    expect(a1.value).toBe(77)
    expect(b1.value).toBe(3)
  })
})

describe('Macro detection in the paged (large-file) import', () => {
  it('counts the signature and binding scans in paged import progress', async () => {
    const { openImportSession } = await import('../src/xlsx/storage/pagedImport')
    const bytes = await asVariant(await xlsx(), 'xlsm', { signed: true, parts: {
      'xl/drawings/drawing1.xml': '<xdr:wsDr><xdr:sp macro="Refresh"/></xdr:wsDr>',
    } })
    const progress: import('../src/xlsx/storage/importSession').ImportProgress[] = []
    const session = await openImportSession({ kind: 'blob', blob: new Blob([bytes as BlobPart]) }, {
      docId: 'progress', profile: 'D', onProgress: p => progress.push(p),
    })
    expect(await session.done).toMatchObject({ kind: 'complete' })
    expect(session.workbook.macros?.[0]).toMatchObject({
      signed: true, bindings: [{ where: 'xl/drawings/drawing1.xml', name: 'Refresh' }],
    })
    expect(progress.at(-1)?.phase).toBe('done')
    expect(progress.at(-1)?.expandedTotal).toBe(progress.at(-1)?.expandedBytes)
    for (const event of progress) expect(event.expandedBytes).toBeLessThanOrEqual(Number(event.expandedTotal))
  })

  it('keeps Excel 4.0 macro sheets as empty tabs with a diagnostic', async () => {
    const { openImportSession } = await import('../src/xlsx/storage/pagedImport')
    const { SourcePageStore, memoryPageBackend } = await import('../src/xlsx/storage/sourcePages')
    const bytes = await edit(await xlsx(), async zip => {
      zip.file('xl/macrosheets/sheet1.xml', '<?xml version="1.0"?><xm:macrosheet xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f>HALT()</f><v>1</v></c></row></sheetData></xm:macrosheet>')
      await replaceIn(zip, 'xl/_rels/workbook.xml.rels', '</Relationships>', '<Relationship Id="rIdM" Type="http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet" Target="macrosheets/sheet1.xml"/></Relationships>')
      await replaceIn(zip, 'xl/workbook.xml', '</sheets>', '<sheet name="Macro1" sheetId="9" r:id="rIdM"/></sheets>')
    })
    const run = async (data: Uint8Array) => {
      const inner = memoryPageBackend()
      const keys: string[] = []
      const store = new SourcePageStore({ docId: 'macro', backend: { kind: 'memory', async put(key, value) { keys.push(key); await inner.put(key, value) }, get: key => inner.get(key), delete: key => inner.delete(key), removeAll: () => inner.removeAll() } })
      const session = await openImportSession({ kind: 'blob', blob: new Blob([data as BlobPart]) }, { docId: 'macro', profile: 'D', store })
      expect(await session.done).toMatchObject({ kind: 'complete' })
      return { session, keys }
    }
    const mixed = await asVariant(bytes, 'xlsm', { signed: true, parts: {
      'xl/drawings/drawing1.xml': '<xdr:wsDr><xdr:sp macro="Refresh"/></xdr:wsDr>',
    } })
    const { session, keys } = await run(mixed)
    expect(session.workbook.macros).toEqual((await parse(mixed)).macros)
    expect((await run(bytes)).session.workbook.macros).toEqual((await parse(bytes)).macros)
    const tab = session.workbook.sheets.find(s => s.name === 'Macro1')!
    expect(tab).toMatchObject({ kind: 'other', state: 'complete' })
    expect(session.workbook.diagnostics).toContainEqual(expect.objectContaining({ code: 'macro-sheet', partId: 'xl/macrosheets/sheet1.xml' }))
    // No page was stored for it: the same records as the workbook without the macro sheet.
    const plain = await run(await xlsx())
    expect(plain.session.workbook.macros).toBeUndefined()
    expect(keys.length).toBe(plain.keys.length)
  })
})
