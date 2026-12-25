import { attrs, getChildren, parseXml, type XmlNode } from '../../core/xml'
import type { OfficePackage } from '../../core/zip'
import type { XlsxDocument } from '../types'

// Only a locally parsed workbook can carry this evidence. Do not trust a
// deserialised model or assume an omitted protection flag means permission.
const admitted = new WeakSet<XlsxDocument>()
export const eligible = (doc: XlsxDocument) => admitted.has(doc)
export async function checkWorkbook(doc: XlsxDocument, pkg: OfficePackage, workbook: XmlNode) {
  if (doc.valuePolicy === 'cached' || doc.macros?.length !== 1 || doc.macros[0].kind !== 'vba' ||
    !doc.sheets.length || doc.sheets.length > 256 || getChildren(workbook, 'workbookProtection').length) return
  try {
    const xml = await pkg.boundedText('[Content_Types].xml', 1024 * 1024)
    if (!xml) return
    // Detection also reports orphan parts for inspection. Execution requires
    // one explicit, internal relationship to that exact project.
    const relations = await pkg.xml('xl/_rels/workbook.xml.rels')
    const projects = getChildren(relations, 'Relationship').map(attrs).filter(a => a.Type?.endsWith('/vbaProject'))
    const project = projects[0]
    if (projects.length !== 1 || project.Type !== 'http://schemas.microsoft.com/office/2006/relationships/vbaProject' ||
      (project.TargetMode && project.TargetMode !== 'Internal') || doc.macros[0].part !== 'xl/vbaProject.bin' ||
      (project.Target !== 'vbaProject.bin' && project.Target !== '/xl/vbaProject.bin')) return
    const types = parseXml(xml)
    const main = getChildren(types, 'Override').filter(n => attrs(n).PartName === '/xl/workbook.xml')
    if (main.length !== 1 || !/^application\/vnd\.ms-excel\.(sheet|template)\.macroEnabled\.main\+xml$/.test(String(attrs(main[0]).ContentType))) return
    const sheets = getChildren(getChildren(workbook, 'sheets')[0], 'sheet')
    if (sheets.length !== doc.sheets.length) return
    const seen = new Set<string>()
    for (const [i, sheet] of doc.sheets.entries()) {
      const name = sheet.name.toUpperCase()
      if (!sheet.sourcePartPath || sheet.kind !== 'worksheet' || !name || name.length > 31 || seen.has(name) ||
        (attrs(sheets[i]).state ?? 'visible') !== 'visible' || sheet.merges.length || sheet.pivotTables?.length ||
        sheet.rows.some(r => r.hidden || r.heightPt === 0) || sheet.cols.some(c => c.hidden || c.widthChars === 0)) return
      seen.add(name)
      const root = await pkg.xml(sheet.sourcePartPath)
      if (!root || getChildren(root, 'sheetProtection').length || getChildren(root, 'protectedRanges').length ||
        attrs(getChildren(root, 'sheetFormatPr')[0]).zeroHeight !== undefined) return
    }
    admitted.add(doc)
  } catch { /* Missing evidence disables execution, never ordinary viewing. */ }
}
