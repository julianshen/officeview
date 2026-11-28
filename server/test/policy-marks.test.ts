import { expect, test } from 'bun:test'
import JSZip from 'jszip'
import { OfficePackage } from '../../src/core/zip'
import { oracleInputs } from '../../scripts/large-open-speed/capture-projection-oracle'
import { projectPackage, projectPackageForTests } from '../src/policy'
import { hiddenPivotCache } from './sheet-fixtures'
import { filterChildren, readTree, removeAttr, removeDeep, setAttr, setChildren, setText, writeTree, type Context, type Node } from '../src/policy/tree'

// Large-open-speed B3: the strip serializes only the parts an edit effectively changed. Each helper
// marks its part on an effective change and never on a no-op; the differential test below proves,
// over every oracle input, that no part's tree changed without a mark.
const n = (name: string, attrs: Record<string, string> = {}, children: Node[] = [], text?: string): Node => ({ name, attrs, children, ...(text === undefined ? {} : { text }) })
const context = (): Context & { changed: Set<string> } => ({ parts: new Map(), diagnostics: [], handled: new WeakSet(), changed: new Set(), dropPart() {} })

test('setAttr marks only when the value differs', () => {
  const ctx = context(), node = n('c', { r: 'A1' })
  setAttr(ctx, 'p', node, 'r', 'A1'); expect([...ctx.changed]).toEqual([])
  setAttr(ctx, 'p', node, 'r', 'B1'); expect([...ctx.changed]).toEqual(['p']); expect(node.attrs.r).toBe('B1')
  const added = context(); setAttr(added, 'q', node, 't', 's'); expect([...added.changed]).toEqual(['q']); expect(Object.keys(node.attrs)).toEqual(['r', 't'])
})

test('removeAttr marks only when the key was present', () => {
  const ctx = context(), node = n('c', { r: 'A1' })
  removeAttr(ctx, 'p', node, 't'); expect([...ctx.changed]).toEqual([])
  removeAttr(ctx, 'p', node, 'r'); expect([...ctx.changed]).toEqual(['p']); expect(node.attrs).toEqual({})
})

test('setChildren marks only when the list changes, by length or identity', () => {
  const a = n('a'), b = n('b'), node = n('row', {}, [a, b])
  const same = context(); setChildren(same, 'p', node, [a, b]); expect([...same.changed]).toEqual([])
  const shorter = context(); setChildren(shorter, 'p', node, [a]); expect([...shorter.changed]).toEqual(['p'])
  const swapped = context(); setChildren(swapped, 'p', node, [n('a')]); expect([...swapped.changed]).toEqual(['p'])
  const emptied = context(); setChildren(emptied, 'p', n('x'), []); expect([...emptied.changed]).toEqual([])
})

test('filterChildren marks only when a child is dropped, and asks once per child in order', () => {
  const kids = [n('a'), n('b'), n('c')], node = n('row', {}, [...kids]), asked: string[] = []
  const keepAll = context(); filterChildren(keepAll, 'p', node, (c) => { asked.push(c.name); return true })
  expect([...keepAll.changed]).toEqual([]); expect(asked).toEqual(['a', 'b', 'c'])
  const drop = context(); filterChildren(drop, 'p', node, (c) => c.name !== 'b')
  expect([...drop.changed]).toEqual(['p']); expect(node.children.map((c) => c.name)).toEqual(['a', 'c'])
})

test('remove on an absent target marks nothing', () => {
  const root = n('#document', {}, [n('a', {}, [n('b'), n('c', {}, [n('d')])])])
  const before = writeTree(root), ctx = context()
  removeDeep(ctx, 'p', root, n('d'))
  expect([...ctx.changed]).toEqual([]); expect(writeTree(root)).toBe(before)
})

test('removeDeep marks when some node lost the target, wherever it sits', () => {
  const target = n('d'), root = n('#document', {}, [n('a', {}, [n('b'), n('c', {}, [target])])]), ctx = context()
  removeDeep(ctx, 'p', root, target)
  expect([...ctx.changed]).toEqual(['p']); expect(writeTree(root)).toBe('<a><b/><c/></a>')
})

test('setText marks only when the text differs', () => {
  const node = n('#text', {}, [], 'x')
  const same = context(); setText(same, 'p', node, 'x'); expect([...same.changed]).toEqual([])
  const other = context(); setText(other, 'p', node, 'y'); expect([...other.changed]).toEqual(['p']); expect(node.text).toBe('y')
  const cleared = context(); setText(cleared, 'p', node, undefined); expect([...cleared.changed]).toEqual(['p']); expect('text' in node).toBe(false)
  const absent = context(); setText(absent, 'p', node, undefined); expect([...absent.changed]).toEqual([])
})

test('the helpers still edit under a Context built without a mark set', () => {
  const node = n('c', { r: 'A1' }, [n('v')])
  const bare: Context = { parts: new Map(), diagnostics: [], handled: new WeakSet(), dropPart() {} }
  setAttr(bare, 'p', node, 'r', 'B1'); setChildren(bare, 'p', node, [])
  expect(node).toEqual(n('c', { r: 'B1' }))
})

// A two-slide deck: slide 2 holds a hidden shape (the shape filter marks it) and its sldId has
// show="0" (the presentation pass then drops it).
async function markedThenDroppedDeck(): Promise<Uint8Array> {
  const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const shape = (id: number, text: string, hidden = '') => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s"${hidden}/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
  const slide = (inner: string) => `<?xml version="1.0"?><p:sld ${P}><p:cSld><p:spTree>${inner}</p:spTree></p:cSld></p:sld>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/><Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
  zip.file('ppt/presentation.xml', `<?xml version="1.0"?><p:presentation ${P}><p:sldSz cx="9144000" cy="6858000"/><p:sldIdLst><p:sldId id="256" r:id="s1"/><p:sldId id="257" r:id="s2" show="0"/></p:sldIdLst></p:presentation>`)
  zip.file('ppt/_rels/presentation.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="s1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="s2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>')
  zip.file('ppt/slides/slide1.xml', slide(shape(2, 'VISIBLE')))
  zip.file('ppt/slides/slide2.xml', slide(shape(2, 'SHOWN-ON-HIDDEN-SLIDE') + shape(3, 'HIDDEN-SHAPE', ' hidden="1"')))
  return zip.generateAsync({ type: 'uint8array' })
}

test('a dropped part is not written even if marked', async () => {
  let marked: string[] = [], surviving: string[] = []
  const out = await projectPackageForTests(await OfficePackage.load(await markedThenDroppedDeck()), 'pptx', {
    onTrees(parts, changed) { marked = [...changed].sort(); surviving = [...parts.keys()] },
  })
  expect(marked).toContain('ppt/slides/slide2.xml')
  expect(surviving).not.toContain('ppt/slides/slide2.xml')
  expect([...out.pkg.paths()]).not.toContain('ppt/slides/slide2.xml')
  expect([...out.pkg.paths()]).toContain('ppt/slides/slide1.xml')
  // The seam is the production projection: the same bytes, part for part.
  const plain = await projectPackage(await OfficePackage.load(await markedThenDroppedDeck()), 'pptx', 'visible-only')
  expect([...plain.pkg.paths()]).toEqual([...out.pkg.paths()])
  for (const path of out.pkg.paths()) expect(await out.pkg.bytes(path)).toEqual((await plain.pkg.bytes(path))!)
})

interface Input { id: string; kind: 'docx' | 'xlsx' | 'pptx'; bytes: () => Uint8Array }
interface Differential { inputs: number; refused: number; parts: number; changed: number; marked: number; markedButEqual: number; unmarked: string[]; markedButEqualList: string[]; markedButEqualBytesDiffer: string[]; markedParts: string[] }

/** The spy: each surviving tree serialized the old way at the end, against its read-time serialization. */
async function differential(inputs: Input[]): Promise<Differential> {
  const decoder = new TextDecoder('utf-8', { fatal: true })
  const d: Differential = { inputs: 0, refused: 0, parts: 0, changed: 0, marked: 0, markedButEqual: 0, unmarked: [], markedButEqualList: [], markedButEqualBytesDiffer: [], markedParts: [] }
  for (const input of inputs) {
    let source: OfficePackage
    try { source = await OfficePackage.load(input.bytes()) } catch { d.refused++; continue }
    const initial = new Map<string, string>()
    try {
      for (const path of source.paths()) if (/\.(?:xml|rels)$/i.test(path)) initial.set(path, writeTree(readTree(decoder.decode((await source.bytes(path))!))))
    } catch { d.refused++; continue }
    const equalAndMarked: string[] = []
    let projected: Awaited<ReturnType<typeof projectPackageForTests>>
    try {
      projected = await projectPackageForTests(await OfficePackage.load(input.bytes()), input.kind, {
        onTrees(parts, changed) {
          for (const [path, tree] of parts) {
            d.parts++
            if (changed.has(path)) { d.marked++; d.markedParts.push(`${input.id}: ${path}`) }
            const before = initial.get(path)
            if (before === undefined) throw new Error(`${input.id}: no read-time serialization for ${path}`)
            if (writeTree(tree) !== before) { d.changed++; if (!changed.has(path)) d.unmarked.push(`${input.id}: ${path}`) }
            else if (changed.has(path)) { d.markedButEqual++; equalAndMarked.push(path); d.markedButEqualList.push(`${input.id}: ${path}`) }
          }
        },
      })
    } catch { d.refused++; continue }
    d.inputs++
    // Before B3 a marked-but-equal part shipped its original bytes; it must still.
    for (const path of equalAndMarked) {
      const shipped = await projected.pkg.bytes(path), original = await source.bytes(path)
      if (!shipped || !original || Buffer.compare(Buffer.from(shipped), Buffer.from(original)) !== 0) d.markedButEqualBytesDiffer.push(`${input.id}: ${path}`)
    }
  }
  return d
}
const summary = ({ unmarked, markedButEqualList, markedButEqualBytesDiffer, markedParts, ...counts }: Differential) =>
  `${JSON.stringify(counts)}${markedButEqualList.length ? ` marked-but-equal: ${markedButEqualList.join(', ')}` : ''}`

test('differential oracle: no part changes without a mark (corpus and hidden fixtures)', async () => {
  const d = await differential(await oracleInputs())
  console.log(`[policy-marks] differential (oracle inputs): ${summary(d)}`)
  expect(d.unmarked).toEqual([])
  expect(d.markedButEqualBytesDiffer).toEqual([])
  expect(d.inputs).toBeGreaterThan(0)
  expect(d.changed).toBeGreaterThan(0)
}, 600000)

// The oracle inputs never effectively reach the defined-name rewrite, the drawing-anchor removal,
// the pivot/slicer emptying, the shared-string purge or the unknown-flag prune; this book does
// (alongside no-op edits in the same parts), as does the committed pivot fixture.
async function sitesBook(): Promise<Uint8Array> {
  const SS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const rels = (items: string[]) => `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items.join('')}</Relationships>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
  zip.file('_rels/.rels', rels([`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`]))
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><workbook ${SS}><sheets><sheet name="S" sheetId="1" r:id="rId1"/><sheet name="H" sheetId="2" state="hidden" r:id="rId2"/><sheet name="T" sheetId="3" r:id="rId3"/></sheets><definedNames><definedName name="keep0" localSheetId="0">S!A1</definedName><definedName name="gone" localSheetId="1">H!A1</definedName><definedName name="shift" localSheetId="2">T!A1</definedName></definedNames></workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', rels([1, 2, 3].map((i) => `<Relationship Id="rId${i}" Type="${REL}/worksheet" Target="worksheets/sheet${i}.xml"/>`).concat(`<Relationship Id="rId9" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`)))
  zip.file('xl/sharedStrings.xml', `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3"><si><t>USED</t></si><si><t>ONLY-ON-HIDDEN-SHEET</t></si><si><t>ONLY-IN-UNKNOWN-ROW</t></si></sst>`)
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0"?><worksheet ${SS}><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2" visibility="collapsed"><c r="A2" t="s"><v>2</v></c></row></sheetData><drawing r:id="d1"/></worksheet>`)
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', rels([`<Relationship Id="d1" Type="${REL}/drawing" Target="../drawings/drawing1.xml"/>`]))
  zip.file('xl/worksheets/sheet2.xml', `<?xml version="1.0"?><worksheet ${SS}><sheetData><row r="1"><c r="A1" t="s"><v>1</v></c></row></sheetData></worksheet>`)
  zip.file('xl/worksheets/sheet3.xml', `<?xml version="1.0"?><worksheet ${SS}><sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData></worksheet>`)
  const pic = (id: number, hidden: string) => `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="p"${hidden}/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:spPr/></xdr:pic>`
  const anchor = (id: number, hidden = '') => `<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="1" cy="1"/>${pic(id, hidden)}<xdr:clientData/></xdr:oneCellAnchor>`
  zip.file('xl/drawings/drawing1.xml', `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${anchor(2)}${anchor(3, ' hidden="1"')}</xdr:wsDr>`)
  zip.file('xl/styles.xml', '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cellXfs count="1"><xf numFmtId="0"/></cellXfs></styleSheet>')
  return zip.generateAsync({ type: 'uint8array' })
}

test('differential oracle: the sites no oracle input reaches change only with a mark', async () => {
  const book = await sitesBook(), pivot = await hiddenPivotCache()
  const d = await differential([{ id: 'sites', kind: 'xlsx', bytes: () => book }, { id: 'hidden-pivot', kind: 'xlsx', bytes: () => pivot }])
  console.log(`[policy-marks] differential (extra sites): ${summary(d)}`)
  expect(d.refused).toBe(0)
  expect(d.unmarked).toEqual([])
  expect(d.markedButEqualBytesDiffer).toEqual([])
  for (const part of ['sites: xl/workbook.xml', 'sites: xl/drawings/drawing1.xml', 'sites: xl/sharedStrings.xml', 'sites: xl/worksheets/sheet1.xml', 'hidden-pivot: xl/pivotCache/pivotCacheDefinition1.xml', 'hidden-pivot: xl/slicerCaches/slicerCache1.xml']) expect(d.markedParts).toContain(part)
  // The untouched visible sheet T is not marked: its rows and cells were filtered to themselves.
  expect(d.markedParts).not.toContain('sites: xl/worksheets/sheet3.xml')
}, 120000)
