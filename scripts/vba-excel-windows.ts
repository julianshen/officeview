/**
 * Records what Excel for Windows' own VBA does for the benchmark inputs, with nothing on the PC but Excel.
 *
 *   bun scripts/vba-excel-windows.ts pack <folder> [--only B1-code-a,F1-9]
 *   bun scripts/vba-excel-windows.ts read <folder>/capture.txt --out excel.jsonl
 *
 * `pack` writes one workbook per input (the same ones scripts/vba-excel-run.ts opens on a Mac), a list of them and
 * `ov-driver.xlsm`. Copy the folder to the PC, open `ov-driver.xlsm` in an Excel that holds no other workbook,
 * allow its macros and run `OvRun` (Alt+F8). The driver opens one input at a time, reads the cells, performs the
 * action, reads the cells again and closes the workbook without saving. It appends to `capture.txt`, so a run that
 * stops resumes where it stopped. It changes no Excel setting and stops when it finds a workbook that is not its own.
 * `read` turns `capture.txt` into the capture format scripts/vba-excel-compare.ts reads.
 */
import JSZip from 'jszip'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { BUSINESS_CASES } from '../tests/helpers/vba-business-cases'
import { caseAction, VBA_CASES } from '../tests/helpers/vba-cases'
import { excelCase, functionCells, SHEET, vbaProject } from './vba-excel-project'
import { parseProbe, type Snapshot } from './vba-excel-run'

const MAIN = [
  'Option Explicit',
  'Public Sub OvRun()',
  'Dim base As String, f As Integer, row As String, p() As String, done As String',
  'base = ThisWorkbook.Path & "\\"',
  'If Not OvClean() Then',
  'MsgBox "Close every other workbook first. Nothing was opened."',
  'Exit Sub',
  'End If',
  'done = OvDone(base & "capture.txt")',
  'f = FreeFile',
  'Open base & "cases.txt" For Input As #f',
  'Do While Not EOF(f)',
  'Line Input #f, row',
  'p = Split(row, vbTab)',
  'If UBound(p) >= 4 Then',
  'If InStr(done, vbLf & p(0) & vbLf) = 0 Then',
  'If Not OvCase(base, p) Then Exit Do',
  'End If',
  'End If',
  'Loop',
  'Close #f',
  'OvLog base, "#finished"',
  'End Sub',
  // One input. False stops the run: Excel holds a workbook that is not this run's.
  'Private Function OvCase(ByVal base As String, p() As String) As Boolean',
  'Dim wb As Workbook, out As String, i As Long, s() As String, stage As String, m As String',
  'If Not OvClean() Then',
  'OvLog base, "#stopped" & vbTab & p(0)',
  'Exit Function',
  'End If',
  'OvCase = True',
  'On Error GoTo Failed',
  'stage = "open"',
  'Set wb = Workbooks.Open(base & p(1), 0, False)',
  'If Not ActiveWorkbook Is wb Then Err.Raise 5, , "the input is not the active workbook"',
  's = Split(p(4), "|")',
  'stage = "before"',
  'out = "#case" & vbTab & p(0) & vbCrLf & OvSnap(wb, s, "#before")',
  'stage = "action"',
  'If p(2) = "b" Then',
  'Application.Run "\'" & wb.Name & "\'!Book." & p(3)',
  'Else',
  'For i = 5 To UBound(p) - 1 Step 2',
  'wb.Worksheets(s(0)).Range(p(i)).Formula = "=" & p(i + 1)',
  'Next i',
  'End If',
  'stage = "after"',
  'out = out & OvSnap(wb, s, "#after")',
  'out = out & "#state" & vbTab & Application.Run("\'" & wb.Name & "\'!OvProbe.OvProbeState") & vbCrLf',
  'stage = "close"',
  'wb.Close False',
  'Set wb = Nothing',
  'OvLog base, out & "#end" & vbTab & p(0)',
  'Exit Function',
  'Failed:',
  'm = stage & ": " & Err.Number & " " & Err.Description',
  'On Error Resume Next',
  'If Not wb Is Nothing Then wb.Close False',
  'OvLog base, "#case" & vbTab & p(0) & vbCrLf & "#failed" & vbTab & p(0) & vbTab & OvHex(m)',
  'End Function', '',
].join('\r\n')

const TOOLS = [
  'Option Explicit', 'Option Private Module',
  'Public Function OvSnap(wb As Workbook, s() As String, ByVal tag As String) As String',
  'Dim i As Long, r As String',
  'For i = 0 To UBound(s)',
  'r = r & tag & vbTab & s(i) & vbCrLf & Replace(Application.Run("\'" & wb.Name & "\'!OvProbe.OvProbeSheet", s(i)), vbLf, vbCrLf)',
  'Next i',
  'OvSnap = r',
  'End Function',
  'Public Sub OvLog(ByVal base As String, ByVal text As String)',
  'Dim f As Integer',
  'f = FreeFile',
  'Open base & "capture.txt" For Append As #f',
  'Print #f, text',
  'Close #f',
  'End Sub',
  'Public Function OvDone(ByVal path As String) As String',
  'Dim f As Integer, row As String, p() As String',
  'OvDone = vbLf',
  'If Dir$(path) = "" Then Exit Function',
  'f = FreeFile',
  'Open path For Input As #f',
  'Do While Not EOF(f)',
  'Line Input #f, row',
  'p = Split(row, vbTab)',
  'If UBound(p) >= 1 Then',
  'If p(0) = "#end" Or p(0) = "#failed" Then OvDone = OvDone & p(1) & vbLf',
  'End If',
  'Loop',
  'Close #f',
  'End Function',
  // Excel may keep an untouched new workbook and hidden ones such as the personal macro workbook.
  'Public Function OvClean() As Boolean',
  'Dim wb As Workbook',
  'For Each wb In Workbooks',
  'If Not wb Is ThisWorkbook Then',
  'If wb.Windows(1).Visible And (wb.Path <> "" Or Not wb.Saved) Then Exit Function',
  'End If',
  'Next wb',
  'OvClean = True',
  'End Function',
  'Public Function OvHex(ByVal s As String) As String',
  'Dim i As Long, r As String',
  'For i = 1 To Len(s)',
  'r = r & Right$("000" & Hex$(AscW(Mid$(s, i, 1)) And &HFFFF&), 4)',
  'Next i',
  'OvHex = r',
  'End Function', '',
].join('\r\n')

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
async function driver(): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
    + '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>'
    + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/>'
    + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  zip.file('xl/workbook.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook ${NS} xmlns:r="${REL}"><workbookPr codeName="ThisWorkbook"/><sheets><sheet name="Driver" sheetId="1" r:id="rId1"/></sheets></workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>`)
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet ${NS}><sheetPr codeName="Sheet1"/><sheetData/></worksheet>`)
  zip.file('xl/vbaProject.bin', vbaProject(MAIN, 1, [{ name: 'OvTools', source: TOOLS }]))
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}

const args = process.argv.slice(2)
const option = (name: string) => { const i = args.indexOf(name); return i < 0 ? undefined : args[i + 1] }
const cases = [...VBA_CASES, ...BUSINESS_CASES]

if (args[0] === 'pack') {
  const folder = args[1], only = option('--only')?.split(',')
  if (!folder) throw Error('Give a folder')
  mkdirSync(folder, { recursive: true })
  const rows: string[] = []
  for (const item of cases.filter(c => !only || only.includes(c.id))) {
    const file = `ov-${item.id}.xlsm`, button = 'button' in item.target
    const fields = [item.id, file, button ? 'b' : 'f', item.entry, [SHEET, ...(item.lines ? [item.lines.name] : [])].join('|'), ...functionCells(item).flat(), '']
    if (fields.some(f => /[^\x20-\x7e]/.test(f))) throw Error(item.id + ' does not fit the list format')
    writeFileSync(join(folder, file), await excelCase(item))
    rows.push(fields.join('\t'))
  }
  writeFileSync(join(folder, 'cases.txt'), rows.join('\r\n') + '\r\n')
  writeFileSync(join(folder, 'ov-driver.xlsm'), await driver())
  console.log(rows.length + ' inputs in ' + folder)
} else if (args[0] === 'read') {
  const out = option('--out')
  if (!args[1] || !out) throw Error('Give the capture and --out <file.jsonl>')
  const byId = new Map(cases.map(c => [c.id, c]))
  const unhex = (hex: string) => String.fromCharCode(...(hex.match(/.{4}/g) ?? []).map(h => parseInt(h, 16)))
  const lines: string[] = []
  let current: { id: string; before: Snapshot; after: Snapshot; state: string } | undefined, into: string[] | undefined
  const sections = new Map<string[], [Snapshot, string]>()
  for (const row of readFileSync(args[1], 'latin1').split(/\r?\n/)) {
    const p = row.split('\t')
    if (p[0] === '#case') { current = { id: p[1], before: {}, after: {}, state: '' }; sections.clear(); into = undefined }
    else if (!current) continue
    else if (p[0] === '#before' || p[0] === '#after') { into = []; sections.set(into, [p[0] === '#before' ? current.before : current.after, p[1]]) }
    else if (p[0] === '#state') { current.state = p.slice(1).join('\t'); into = undefined }
    else if (p[0] === '#failed') { lines.push(JSON.stringify({ id: current.id, failed: unhex(p[2] ?? '') })); current = undefined }
    else if (p[0] === '#end') {
      if (p[1] !== current.id || !byId.has(current.id)) throw Error('The capture is out of order at ' + p[1])
      for (const [rows, [snapshot, sheet]] of sections) snapshot[sheet] = parseProbe(rows.join('\n'))
      lines.push(JSON.stringify({ ...current, action: caseAction(byId.get(current.id)!) }))
      current = undefined
    } else if (into && row) into.push(row)
  }
  writeFileSync(out, lines.join('\n') + '\n')
  console.log(lines.length + ' inputs read')
} else throw Error('Use pack or read')
