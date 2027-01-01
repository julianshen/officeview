/**
 * Builds the benchmark's cases as workbooks that desktop Excel loads and runs.
 *
 * The benchmark's own packages hold a stand-in VBA container for OfficeView's reader. This module keeps a case's
 * cells, formulas, names, table and date system, and replaces the container with a source-only VBA project
 * (MS-OVBA): Excel compiles module `Book` from the case's exact source text. A second module, `OvProbe`,
 * reports typed cell values and displayed text after the action. The stand-in button drawing is dropped;
 * the harness runs the button's procedure by name.
 */
import JSZip from 'jszip'
import { buildVbaCase, CASE_CONTEXT, type VbaCase } from '../tests/helpers/vba-cases'
import { randomUUID } from 'node:crypto'

const u16 = (n: number) => [n & 255, (n >>> 8) & 255]
const u32 = (n: number) => [...u16(n), ...u16(n >>> 16)]
const ascii = (s: string) => Array.from(s, c => {
  const code = c.charCodeAt(0)
  if (code > 127) throw Error('VBA source outside ASCII needs a code page mapping')
  return code
})
const wide = (s: string) => Array.from(s, c => c.charCodeAt(0)).flatMap(u16)
const record = (tag: number, bytes: number[] = []) => [...u16(tag), ...u32(bytes.length), ...bytes]

/** MS-OVBA 2.4.1 container. Full 4096-byte chunks are stored raw, the last one as literal tokens. */
export function compress(data: number[]): number[] {
  const out = [1]
  for (let at = 0; at < data.length || at === 0; at += 4096) {
    const part = data.slice(at, at + 4096)
    if (part.length === 4096) { out.push(...u16(0x3fff), ...part); continue }
    const chunk: number[] = []
    for (let i = 0; i < part.length; i += 8) chunk.push(0, ...part.slice(i, i + 8))
    if (chunk.length > 4096) throw Error('The last chunk is too long for literal tokens')
    if (chunk.length) out.push(...u16(0xb000 + chunk.length - 1), ...chunk)
  }
  return out
}

const DOCUMENT = (name: string, base: string) => [
  `Attribute VB_Name = "${name}"`, `Attribute VB_Base = "0{${base}-0000-0000-C000-000000000046}"`,
  'Attribute VB_GlobalNameSpace = False', 'Attribute VB_Creatable = False', 'Attribute VB_PredeclaredId = True',
  'Attribute VB_Exposed = True', 'Attribute VB_TemplateDerived = False', 'Attribute VB_Customizable = True', '',
].join('\r\n')

/**
 * Reports one sheet as lines of `address TAB kind TAB payload TAB text`. Numbers travel as the eight bytes of the
 * Double, strings and displayed text as UTF-16 code units, so nothing depends on number-to-text conversion.
 */
export const PROBE = [
  'Option Explicit', 'Option Private Module',
  'Private Type OvProbeDouble', 'v As Double', 'End Type',
  'Private Type OvProbeBytes', 'b(7) As Byte', 'End Type',
  'Private Function OvProbeHex(ByVal s As String) As String',
  'Dim i As Long, r As String',
  'For i = 1 To Len(s)', 'r = r & Right$("000" & Hex$(AscW(Mid$(s, i, 1)) And &HFFFF&), 4)', 'Next i',
  'OvProbeHex = r', 'End Function',
  'Private Function OvProbeBits(ByVal x As Double) As String',
  'Dim d As OvProbeDouble, b As OvProbeBytes, i As Long, r As String',
  'd.v = x', 'LSet b = d',
  'For i = 7 To 0 Step -1', 'r = r & Right$("0" & Hex$(b.b(i)), 2)', 'Next i',
  'OvProbeBits = r', 'End Function',
  'Public Function OvProbeSheet(ByVal sheetName As String) As String',
  'Dim ws As Worksheet, c As Range, v As Variant, r As String, kind As String, payload As String',
  'Set ws = ThisWorkbook.Worksheets(sheetName)',
  'For Each c In ws.UsedRange.Cells',
  'v = c.Value2',
  'Select Case VarType(v)',
  'Case vbEmpty', 'kind = "e": payload = ""',
  'Case vbString', 'kind = "s": payload = OvProbeHex(CStr(v))',
  'Case vbBoolean', 'kind = "b": payload = IIf(v, "1", "0")',
  'Case vbError', 'kind = "x": payload = CStr(CLng(v))',
  'Case vbDouble', 'kind = "n": payload = OvProbeBits(CDbl(v))',
  'Case Else', 'kind = "?": payload = CStr(VarType(v))',
  'End Select',
  'If kind <> "e" Or c.HasFormula Then',
  'r = r & c.Address(False, False) & vbTab & kind & vbTab & payload & vbTab & OvProbeHex(c.Text) & vbTab & IIf(c.HasFormula, "f", "-") & vbLf',
  'End If',
  'Next c',
  'OvProbeSheet = r', 'End Function',
  'Public Function OvProbeState() As String',
  'OvProbeState = Application.Version & vbTab & Application.International(xlCountryCode) & vbTab & Application.International(xlCountrySetting) & vbTab & Application.International(xlDecimalSeparator) & vbTab & Application.International(xlThousandsSeparator) & vbTab & Application.International(xlListSeparator) & vbTab & CStr(Application.Calculation) & vbTab & ActiveSheet.Name & vbTab & ActiveCell.Address(False, False)',
  'End Function', '',
].join('\r\n')

// The libraries every Excel project names. Declared types such as Range bind through them; the host finds each by its GUID.
const REFERENCES = [
  ['VBA', '*\\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\\Program Files\\Common Files\\Microsoft Shared\\VBA\\VBA7.1\\VBE7.DLL#Visual Basic For Applications'],
  ['Excel', '*\\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\\Program Files\\Microsoft Office\\root\\Office16\\EXCEL.EXE#Microsoft Excel 16.0 Object Library'],
  ['stdole', '*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation'],
  ['Office', '*\\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#C:\\Program Files\\Common Files\\Microsoft Shared\\OFFICE16\\MSO.DLL#Microsoft Office 16.0 Object Library'],
] as const

type Module = { name: string; source: string; document: boolean }

function directory(modules: Module[]): number[] {
  return [
    ...record(1, u32(2)), ...record(2, u32(1033)), ...record(0x14, u32(1033)), ...record(3, u16(1252)),
    ...record(4, ascii('VBAProject')), ...record(5), ...record(0x40), ...record(6), ...record(0x3d),
    ...record(7, u32(0)), ...record(8, u32(0)), ...u16(9), ...u32(4), ...u32(0), ...u16(0),
    ...record(0x0c), ...record(0x3c),
    ...REFERENCES.flatMap(([name, libid]) => [
      ...record(0x16, ascii(name)), ...record(0x3e, wide(name)),
      ...record(0x0d, [...u32(libid.length), ...ascii(libid), ...u32(0), ...u16(0)]),
    ]),
    ...record(0x0f, u16(modules.length)), ...record(0x13, u16(0xffff)),
    ...modules.flatMap(m => [
      ...record(0x19, ascii(m.name)), ...record(0x47, wide(m.name)), ...record(0x1a, ascii(m.name)), ...record(0x32, wide(m.name)),
      ...record(0x1c), ...record(0x48), ...record(0x31, u32(0)), ...record(0x1e, u32(0)), ...record(0x2c, u16(0xffff)),
      ...record(m.document ? 0x22 : 0x21), ...record(0x2b),
    ]),
    ...record(0x10),
  ]
}

/** A compound file whose streams all live in the mini stream. Siblings chain to the right in directory order. */
function compound(tree: { name: string; children: ({ name: string; data: number[] } | { name: string; children: { name: string; data: number[] }[] })[] }): Uint8Array {
  type Entry = { name: string; kind: number; data?: number[]; right: number; child: number; start: number; size: number }
  const entries: Entry[] = [{ name: 'Root Entry', kind: 5, right: -1, child: -1, start: -2, size: 0 }]
  const order = (a: { name: string }, b: { name: string }) =>
    a.name.length - b.name.length || (a.name.toUpperCase() < b.name.toUpperCase() ? -1 : 1)
  function add(nodes: ({ name: string; data?: number[]; children?: { name: string; data: number[] }[] })[]): number {
    const sorted = [...nodes].sort(order)
    const ids = sorted.map(n => entries.push({ name: n.name, kind: n.children ? 1 : 2, data: n.data, right: -1, child: -1, start: n.children ? 0 : -2, size: 0 }) - 1)
    ids.forEach((id, i) => { entries[id].right = ids[i + 1] ?? -1 })
    sorted.forEach((n, i) => { if (n.children) entries[ids[i]].child = add(n.children) })
    return ids[0]
  }
  entries[0].child = add(tree.children)
  const mini: number[] = [], miniFat: number[] = []
  for (const e of entries) {
    if (!e.data) continue
    if (e.data.length >= 4096) throw Error('Streams of 4096 bytes or more need regular sectors')
    e.size = e.data.length
    if (!e.size) continue
    e.start = miniFat.length
    for (let p = 0; p < e.size; p += 64) miniFat.push(p + 64 >= e.size ? -2 : miniFat.length + 1)
    mini.push(...e.data, ...Array((64 - e.size % 64) % 64).fill(0))
  }
  const sectors = (bytes: number) => Math.ceil(bytes / 512)
  const dirSectors = sectors(entries.length * 128), miniFatSectors = sectors(miniFat.length * 4), miniSectors = sectors(mini.length)
  const total = 1 + dirSectors + miniFatSectors + miniSectors
  if (total > 128) throw Error('One FAT sector holds 128 sectors')
  const dirStart = 1, miniFatStart = dirStart + dirSectors, miniStart = miniFatStart + miniFatSectors
  const fat = [-3]
  const chain = (count: number) => { for (let i = 0; i < count; i++) fat.push(i === count - 1 ? -2 : fat.length + 1) }
  chain(dirSectors); chain(miniFatSectors); chain(miniSectors)
  entries[0].start = miniSectors ? miniStart : -2
  entries[0].size = mini.length
  const bytes = new Uint8Array(512 * (1 + total))
  const put = (at: number, n: number) => bytes.set(u32(n), at)
  bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
  bytes.set([0x3e, 0, 3, 0, 0xfe, 0xff, 9, 0, 6, 0], 24)
  put(44, 1); put(48, dirStart); put(56, 4096); put(60, miniFatSectors ? miniFatStart : -2); put(64, miniFatSectors); put(68, -2); put(72, 0)
  bytes.fill(255, 76, 512)
  put(76, 0)
  bytes.fill(255, 512, 1024)
  fat.forEach((n, i) => put(512 + 4 * i, n))
  const sector = (n: number) => 512 * (n + 1)
  bytes.fill(255, sector(miniFatStart), sector(miniFatStart + miniFatSectors))
  miniFat.forEach((n, i) => put(sector(miniFatStart) + 4 * i, n))
  bytes.set(mini, sector(miniStart))
  for (let id = 0; id < dirSectors * 4; id++) {
    const p = sector(dirStart) + id * 128, e = entries[id]
    put(p + 68, -1); put(p + 72, -1); put(p + 76, -1)
    if (!e) continue
    bytes.set(wide(e.name), p)
    bytes.set(u16(e.name.length * 2 + 2), p + 64)
    bytes[p + 66] = e.kind
    bytes[p + 67] = 1
    put(p + 72, e.right); put(p + 76, e.child); put(p + 116, e.start); put(p + 120, e.size)
  }
  return bytes
}

/** MS-OVBA 2.4.3.2: the PROJECT stream's unprotected state, password and visibility values. */
function protect(guid: string, data: number[]): string {
  const seed = 0x41, key = ascii(guid).reduce((a, b) => (a + b) & 255, 0)
  const out = [seed, seed ^ 2, seed ^ key]
  let plain = key, first = out[2], second = out[1]
  const push = (byte: number) => {
    const enc = (byte ^ ((second + plain) & 255)) & 255
    out.push(enc); second = first; first = enc; plain = byte
  }
  for (let i = 0; i < (seed & 6) / 2; i++) push(7)
  for (const byte of [...u32(data.length), ...data]) push(byte)
  return out.map(b => b.toString(16).toUpperCase().padStart(2, '0')).join('')
}

/**
 * A VBA project that holds source text only. The version 0xFFFF makes the host compile it on load.
 * `extra` adds standard modules after `Book` and `OvProbe`.
 */
export function vbaProject(source: string, sheets: number, extra: { name: string; source: string }[] = []): Uint8Array {
  const names = Array.from({ length: sheets }, (_, i) => 'Sheet' + (i + 1))
  const modules: Module[] = [
    { name: 'ThisWorkbook', source: DOCUMENT('ThisWorkbook', '00020819'), document: true },
    ...names.map(name => ({ name, source: DOCUMENT(name, '00020820'), document: true })),
    { name: 'Book', source: 'Attribute VB_Name = "Book"\r\n' + source, document: false },
    { name: 'OvProbe', source: 'Attribute VB_Name = "OvProbe"\r\n' + PROBE, document: false },
    ...extra.map(m => ({ name: m.name, source: `Attribute VB_Name = "${m.name}"\r\n` + m.source, document: false })),
  ]
  // Each workbook gets its own project identity; the protection fields are keyed to it.
  const guid = '{' + randomUUID().toUpperCase() + '}'
  const id = `ID="${guid}"`
  const protection = [`CMG="${protect(guid, [0, 0, 0, 0])}"`, `DPB="${protect(guid, [0])}"`, `GC="${protect(guid, [0xff])}"`]
  const project = [
    id, 'Document=ThisWorkbook/&H00000000', ...names.map(n => `Document=${n}/&H00000000`), 'Module=Book', 'Module=OvProbe', ...extra.map(m => 'Module=' + m.name),
    'Name="VBAProject"', 'HelpContextID="0"', 'VersionCompatible32="393222000"', ...protection.filter(Boolean), '',
    '[Host Extender Info]', '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000', '',
    '[Workspace]', ...modules.map(m => m.name + '=0, 0, 0, 0, C'), '',
  ].join('\r\n')
  const wm = [...modules.flatMap(m => [...ascii(m.name), 0, ...wide(m.name), 0, 0]), 0, 0]
  return compound({ name: 'Root Entry', children: [
    { name: 'PROJECT', data: ascii(project) }, { name: 'PROJECTwm', data: wm },
    { name: 'VBA', children: [
      { name: 'dir', data: compress(directory(modules)) },
      { name: '_VBA_PROJECT', data: [0xcc, 0x61, 0xff, 0xff, 0, 0, 0] },
      ...modules.map(m => ({ name: m.name, data: compress(ascii(m.source)) })),
    ] },
  ] })
}

/** The cells of sheet Data whose formula calls the case's function, in sheet order. */
export function functionCells(item: VbaCase): [cell: string, formula: string][] {
  if (!('cell' in item.target)) return []
  const call = new RegExp('(^|[^A-Za-z0-9_.])' + item.entry + '\\s*\\(', 'i')
  const found = Object.entries(item.formulas).filter(([, formula]) => call.test(formula))
  if (!found.length) throw Error(item.id + ' has no formula that calls ' + item.entry)
  return found
}

/** The case's workbook with a project Excel runs. Cell data, formulas, names and tables are the benchmark's own. */
/** `defer` false keeps the function's formulas in place, for an application that calculates on request. */
export async function excelCase(item: VbaCase, defer = true): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await buildVbaCase(item))
  const sheets = item.lines ? 2 : 1
  zip.file('xl/vbaProject.bin', vbaProject(item.source, sheets))
  const edit = async (path: string, change: (xml: string) => string) => {
    const before = await zip.file(path)!.async('string'), after = change(before)
    if (after === before) throw Error('No change to ' + path)
    zip.file(path, after)
  }
  await edit('xl/workbook.xml', xml => xml.includes('<workbookPr')
    ? xml.replace('<workbookPr', '<workbookPr codeName="ThisWorkbook"')
    : xml.replace(/<workbook[^>]*>/, match => match + '<workbookPr codeName="ThisWorkbook"/>'))
  for (let i = 1; i <= sheets; i++) {
    await edit(`xl/worksheets/sheet${i}.xml`, xml => xml.replace(/<worksheet[^>]*>/, match => match + `<sheetPr codeName="Sheet${i}"/>`))
  }
  // Excel trims text on load unless the string says to keep its spaces.
  if (/<t>\s|\s<\/t>/.test(await zip.file('xl/sharedStrings.xml')?.async('string') ?? ''))
    await edit('xl/sharedStrings.xml', xml => xml.replace(/<t>/g, '<t xml:space="preserve">'))
  // Cells that call the function keep their saved value and lose their formula; the harness enters each
  // formula as the action, so Excel first calls the function with the project fully loaded.
  for (const [cell] of defer ? functionCells(item) : []) {
    await edit('xl/worksheets/sheet1.xml', xml => xml.replace(new RegExp(`(<c r="${cell}"[^>]*>)<f>[^<]*</f>`), '$1'))
  }
  if ('button' in item.target) {
    await edit('xl/worksheets/sheet1.xml', xml => xml.replace('<legacyDrawing r:id="b"/>', ''))
    await edit('xl/worksheets/_rels/sheet1.xml.rels', xml => xml.replace(/<Relationship Id="b"[^>]*\/>/, ''))
    zip.remove('xl/drawings/vmlDrawing1.vml')
  }
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

export const SHEET = CASE_CONTEXT.sheet
