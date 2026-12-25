import JSZip from 'jszip'
import { buildXlsx } from '../../src/testdata/ooxml-builders'
import { asVariant } from '../../src/testdata/macro-fixtures'
import { metadata, fixture } from './vba-fixture'

const code = [
  'Sub Absent()', 'Cells(1,1).Value=2', 'MsgBox "discard"', 'Call P()', 'End Sub',
  'Private Sub P(Optional ByVal x As Variant)', 'Cells(1,1).Value=x', 'End Sub',
  'Sub TooLarge()', 'Cells(1,1).Value=4@', 'MsgBox "discard"', 'Cells(1,1).Value=922337203685477.5807@+1', 'End Sub',
  'Sub Lossy()', 'Cells(1,1).Value=4@', 'MsgBox "discard"', 'Cells(1,1).Value=922337203685477.5807@', 'End Sub',
  'Sub Total()', 'Cells(1,1).Value=7', 'End Sub',
  'Sub Clear()', 'Cells(1,1).Value=9', 'End Sub',
  'Function Tax(ByVal n As Double) As Double', 'Tax=n*3', 'End Function',
].join('\r\n')
// A successful button edit must survive a later failed Sub and a refused
// UDF whose unchosen helper attempts to read a cell.
const rollback = [
  'Sub Total()', 'Select Case 1', 'Case 1', 'Cells(1,1).Value = 7', 'End Select', 'End Sub',
  'Sub Clear()', 'Dim n As Long', 'Call Stage(n)', 'Select Case n', 'Case 3',
  'Cells(1,1).Value = 1 / 0', 'End Select', 'End Sub',
  'Private Sub Stage(ByRef x As Long)', 'x = 3', 'Cells(1,1).Value = x', 'MsgBox "discard"', 'End Sub',
  'Function Tax(ByVal n As Double) As Double', 'Select Case n', 'Case 7', 'Tax = 14',
  'Case Else', 'Tax = ReadCell()', 'End Select', 'End Function',
  'Private Function ReadCell() As Double', 'ReadCell = Cells(1,1).Value', 'End Function',
].join('\r\n')
export async function businessWorkbook(kind: 'rollback' | 'normal' | 'signed' | 'locked' | 'automatic' = 'normal') {
  const bytes = await buildXlsx([{ name: 'Data', rows: [
    { r: 1, cells: [{ ref: 'A1', v: 5 }, { ref: 'B1', formula: 'Tax(A1)', v: 10 }] },
  ] }, { name: 'Orders', rows: [
    { r: 1, cells: [{ ref: 'A1', v: 6 }, { ref: 'B1', formula: 'Tax(A1)', v: 11 }] },
  ] }])
  const zip = await JSZip.loadAsync(bytes)
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const moduleText = kind === 'rollback' ? rollback : kind === 'automatic' ? ['Auto_Open', 'Workbook_Open', 'Document_Open'].map(name =>
    'Sub ' + name + '()\r\nCells(1,1).Value = 99\r\nEnd Sub').join('\r\n') : code
  const project = fixture(kind === 'locked' ? '' : metadata.replace('Document=Book/&H00000000', 'Module=Book'), 3, 1252, moduleText)
  return asVariant(bytes, 'xlsm', { signed: kind === 'signed', parts: {
    'xl/vbaProject.bin': project,
    'xl/worksheets/sheet1.xml': sheet.replace('<worksheet ', '<worksheet xmlns:r="' + rel + '" ')
      .replace('</worksheet>', '<drawing r:id="d"/><legacyDrawing r:id="b"/></worksheet>'),
    'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="d" Type="' + rel + '/drawing" Target="../drawings/drawing1.xml"/>' +
      '<Relationship Id="b" Type="' + rel + '/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/></Relationships>',
    'xl/drawings/drawing1.xml': '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:absoluteAnchor><xdr:pos x="200000" y="700000"/><xdr:ext cx="900000" cy="300000"/>' +
      '<xdr:sp macro="Book.Clear"><xdr:nvSpPr><xdr:cNvPr id="2" name="New order"/><xdr:cNvSpPr/></xdr:nvSpPr>' +
      '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>',
    'xl/drawings/vmlDrawing1.vml': '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
      '<v:shape id="Submit" style="position:absolute;margin-left:120pt;margin-top:55pt;width:80pt;height:24pt">' +
      '<x:ClientData ObjectType="Button"><x:FmlaMacro>[0]!Total</x:FmlaMacro></x:ClientData></v:shape></xml>',
  } })
}
