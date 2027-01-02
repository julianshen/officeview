import JSZip from 'jszip'
import { PYTHON_NAMESPACE, PYTHON_RELATIONSHIP } from '../../src/xlsx/python'

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main', REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships', PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
/** The bytes of a one-sheet workbook, from its `<row>` markup and the scripts of its Python cells. */
export async function workbookBytes(rows: string, scripts: string[]) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/python.xml" ContentType="application/vnd.ms-excel.python+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`)
  zip.file('xl/workbook.xml', `<?xml version="1.0"?><workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`)
  zip.file('xl/_rels/workbook.xml.rels', `<?xml version="1.0"?><Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId9" Type="${PYTHON_RELATIONSHIP}" Target="python.xml"/></Relationships>`)
  zip.file('xl/worksheets/sheet1.xml', `<?xml version="1.0"?><worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData></worksheet>`)
  zip.file('xl/python.xml', `<?xml version="1.0"?><python xmlns="${PYTHON_NAMESPACE}"><pythonScripts>${scripts.map(code => `<pythonScript><code>${code.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</code></pythonScript>`).join('')}</pythonScripts></python>`)
  return zip.generateAsync({ type: 'uint8array' })
}

/**
 * A workbook some other fixture built, with Python cells added to the first row of its first sheet: `cells` is their
 * `<c>` markup, `scripts` their code.
 */
export async function withPythonCells(bytes: Uint8Array, cells: string, scripts: string[]) {
  const zip = await JSZip.loadAsync(bytes)
  const edit = async (path: string, change: (text: string) => string) => {
    const before = await zip.file(path)!.async('string'), after = change(before)
    if (after === before) throw new Error(`${path}: nothing to change`)
    zip.file(path, after)
  }
  await edit('[Content_Types].xml', text => text.replace('</Types>', '<Override PartName="/xl/python.xml" ContentType="application/vnd.ms-excel.python+xml"/></Types>'))
  await edit('xl/_rels/workbook.xml.rels', text => text.replace('</Relationships>', `<Relationship Id="rIdPython" Type="${PYTHON_RELATIONSHIP}" Target="python.xml"/></Relationships>`))
  await edit('xl/worksheets/sheet1.xml', text => text.replace('</row>', `${cells}</row>`))
  zip.file('xl/python.xml', `<?xml version="1.0"?><python xmlns="${PYTHON_NAMESPACE}"><pythonScripts>${scripts.map(code => `<pythonScript><code>${code.replace(/&/g, '&amp;').replace(/</g, '&lt;')}</code></pythonScript>`).join('')}</pythonScripts></python>`)
  return zip.generateAsync({ type: 'uint8array' })
}
