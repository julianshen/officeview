import { expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { asVariant } from '../src/testdata/macro-fixtures'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { sheetCellCount, Wire, isRangeName } from '../src/worker/vba/wire'
import { parseXlsx } from '../src/xlsx/parse'
import { WorkbookSnapshot } from '../src/xlsx/vba/overlay'

const part = 'xl/workbook.xml'
const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
async function open(xml: string, parts: Record<string, string> = {}) {
  const base = await buildXlsx([{ name: 'Data', rows: [] }, { name: "Bob's Sales", rows: [] }])
  const body = await (await JSZip.loadAsync(base)).file(part)!.async('string')
  const bytes = await asVariant(base, 'xlsm', { parts: { ...parts, [part]: body.replace('</workbook>', () => xml + '</workbook>') } })
  const doc = await parseXlsx(await OfficePackage.load(bytes))
  return new WorkbookSnapshot(doc)
}
const entry = (ref: string, extra = '', name = 'Due') =>
  '<definedName name="' + name + '" ' + extra + '>' + ref + '</definedName>'
const group = (names: string) => '<definedNames>' + names + '</definedNames>'
function encoded(snapshot: WorkbookSnapshot) {
  const w = new Wire(new Uint8Array(65536))
  snapshot.encode(w, new Map(), 0)
  w.finish()
  const r = new Wire(w.bytes, true)
  expect([r.uint(), r.uint(), r.text(), sheetCellCount(r.uint()), r.text(), sheetCellCount(r.uint())]).toEqual([2, 0, 'Data', 0, "Bob's Sales", 0])
  const ranges = []
  if (r.remaining) for (let i = r.uint(); i; i--) {
    ranges.push([r.uint(), r.text(), r.uint(), r.uint(), r.uint(), r.uint()])
  }
  r.done()
  return ranges
}

it('binds quoted titles and worksheet-local names and transmits only their resolved addresses', async () => {
  const snapshot = await open(group(
    entry('Data!$A$1:$C$2') + entry("'Bob''s Sales'!$XFD$1048576", 'localSheetId="1" hidden="false"', 'Rate') +
    entry('Data!$B$4', 'localSheetId="0"', 'Booked') + entry('42', '', 'Constant')))
  expect(encoded(snapshot)).toEqual([[0, 'DUE', 1, 1, 2, 3], [1, 'RATE', 1048576, 16384, 1048576, 16384], [0, 'BOOKED', 4, 2, 4, 2]])
  // Changing the public metadata does not redirect a write.
  snapshot.doc.definedNames![0].source = 'Data!$Z$1'
  expect(encoded(new WorkbookSnapshot(snapshot.doc))[0]).toEqual([0, 'DUE', 1, 1, 2, 3])
})

it.each(['Data!A1', '$A$1', 'Data!$A1', 'Data!A$1', 'Data!$A$1:B2', 'Data!$A$2:$A$1',
  'Data!$XFE$1', 'Data!$A$1048577', 'Data!$A$0', 'Data!$A:$B', 'Missing!$A$2', 'Data:Other!$A$1',
  '[Book]Data!$A$1', "'[Book]Data'!$A$1", 'OFFSET(Data!$A$1,0,1)', 'Data!$A$1,Data!$C$2', '#REF!', 'Due',
])('never exposes relative, dynamic, invalid or external definition %s', async ref => {
  expect(encoded(await open(group(entry(ref))))).toEqual([])
})

it.each(['localSheetId=""', 'localSheetId="0x"', 'localSheetId="1"', 'localSheetId="-1"', 'localSheetId="2"',
  'hidden="1"', 'xlm="true"', 'function="1"', 'vbProcedure="true"', 'workbookParameter="1"',
  'xmlns:x="urn:other" x:localSheetId="0"', 'xmlns:x="urn:other" x:hidden="false"',
])('withholds names with unsupported metadata %s', async extra => {
  expect(encoded(await open(group(entry('Data!$A$1', extra))))).toEqual([])
})

it('never falls back to a same-spelling global behind an unsupported or hidden local', async () => {
  const names = entry('Data!$A$1') + entry('42', 'localSheetId="0" hidden="1"', 'dUE') +
    entry('Data!$B$1', '', 'Price') + entry('Data!$B$2', '', 'PRICE') + entry('Data!$C$3', '', 'OK')
  expect(encoded(await open(group(names)))).toEqual([[0, 'OK', 3, 3, 3, 3]])
})

it('accepts explicit SpreadsheetML prefixes and declines misplaced or foreign definitions', async () => {
  const xml = '<x:definedNames xmlns:x="' + main + '"><x:definedName name="Due">Data!$A$1</x:definedName></x:definedNames>'
  expect(encoded(await open(xml))).toEqual([[0, 'DUE', 1, 1, 1, 1]])
  const normal = group(entry('Data!$A$1'))
  for (const invalid of [xml.replace(main, 'urn:other'), normal + normal, normal + '<extra>' + normal + '</extra>',
    group(entry('Data!$A$1', 'xmlns="urn:other"')), group(entry('Data!$A$1<other/>'))]) {
    expect(encoded(await open(invalid))).toEqual([])
  }
})

it('bounds the inventory before discarding unsupported names', async () => {
  const names = Array.from({ length: 256 }, (_, i) => entry('Data!$A$1', '', 'Amount_' + i)).join('')
  expect(encoded(await open(group(names)))).toHaveLength(256)
  expect(encoded(await open(group(names + entry('42'))))).toHaveLength(0)
})

it('rejects address-like and non-ASCII names on both sides of the wire', () => {
  for (const name of ['R', 'c', 'True', 'FALSE', 'R2C5', 'RC', 'XFD1', 'XFE1', 'R12C', 'ß', 'A'.repeat(65)])
    expect(isRangeName(name), name).toBe(false)
  for (const name of ['_Amount', 'Rate2', 'A'.repeat(64)]) expect(isRangeName(name), name).toBe(true)
})

it('refuses conflicting local and global definitions even on different worksheets', async () => {
  const names = entry('Data!$A$1') + entry("'Bob''s Sales'!$B$1", 'localSheetId="1"', 'due')
  expect(encoded(await open(group(names)))).toEqual([])
})

it('cannot turn a hidden name into a visible one with a processing instruction', async () => {
  const names = entry('Data!$A$1', 'hidden="1"') + '<?x hidden="0"?>'
  expect(encoded(await open(group(names)))).toEqual([])
})

it('excludes table name and displayName collisions and withholds all names if the table cannot be read', async () => {
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const sheet = '<worksheet xmlns="' + main + '" xmlns:r="' + rel + '"><sheetData/>' +
    '<tableParts><tablePart r:id="t"/></tableParts></worksheet>'
  const rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="t" Type="' + rel + '/table" Target="../tables/table1.xml"/></Relationships>'
  const table = '<table xmlns="' + main + '" id="1" name="dUE" displayName="Rate" ref="A1:A2">' +
    '<tableColumns count="1"><tableColumn id="1" name="A"/></tableColumns></table>'
  const parts = { 'xl/worksheets/sheet1.xml': sheet, 'xl/worksheets/_rels/sheet1.xml.rels': rels }
  const xml = group(entry('Data!$A$1') + entry('Data!$B$1', '', 'RATE') + entry('Data!$C$1', '', 'Bonus'))
  const good = await open(xml, { ...parts, 'xl/tables/table1.xml': table })
  expect(good.doc.tables).toHaveLength(1)
  expect(encoded(good)).toEqual([[0, 'BONUS', 1, 3, 1, 3]])
  const decoy = table.replace('dUE', 'Decoy').replace('Rate', 'Other')
  const spoofed = table.replace('ref="A1:A2"', 'xmlns:x="urn:other" x:name="Decoy" x:displayName="Other" ref="A1:A2"')
  const nested = table.replace('</table>', decoy + '</table>')
  const duplicate = rels.replace('</Relationships>', '<Relationship Id="t" Type="' + rel + '/table" Target="../tables/table2.xml"/></Relationships>')
  for (const [kind, body, relationships] of [['attributes', spoofed, rels], ['nested', nested, rels], ['duplicate', table, duplicate]]) {
    const conflict = await open(xml, { ...parts, 'xl/worksheets/_rels/sheet1.xml.rels': relationships,
      'xl/tables/table1.xml': body, 'xl/tables/table2.xml': decoy })
    expect.soft(encoded(conflict), kind).toEqual([])
  }
  const missing = await open(xml, parts)
  expect(missing.doc.sheets[0].tablesUnknown).toBe(true)
  expect(encoded(missing)).toEqual([])
})
