import { attrs, getChildren, parseXml, xmlRoot, type XmlNode } from '../../core/xml'
import type { OfficePackage } from '../../core/zip'
import { columnWidthPx, DEFAULT_COLUMN_METRICS } from '../columnWidth'
import type { XlsxDocument } from '../types'

const worksheetNamespaces = new Set([
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'http://purl.oclc.org/ooxml/spreadsheetml/main',
])
const visible = (px: number) => Number.isFinite(px) && px > 0
const visibleRow = (pt?: number) => pt === undefined || visible(Math.round(pt * (96 / 72)))

// Only a locally parsed workbook can carry this evidence. Do not trust a
// deserialised model or assume an omitted protection flag means permission.
const admitted = new WeakSet<XlsxDocument>()
export const eligible = (doc: XlsxDocument) => admitted.has(doc)
export async function checkWorkbook(doc: XlsxDocument, pkg: OfficePackage, workbook: XmlNode) {
  if (doc.valuePolicy === 'cached' || doc.macros?.length !== 1 || doc.macros[0].kind !== 'vba' ||
    !doc.sheets.length || doc.sheets.length > 256 || getChildren(workbook, 'workbookProtection').length) return
  try {
    // Prefix stripping can also hide a sheet state or an earlier relationship
    // in the other parts used to establish eligibility.
    const workbookRels = await pkg.xml('xl/_rels/workbook.xml.rels')
    if (!workbookRels || xmlRoot(workbookRels)?.collision || xmlRoot(workbook)?.collision ||
      getChildren(workbook, 'sheets').length !== 1) return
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
    if (xmlRoot(types)?.collision || main.length !== 1 || !/^application\/vnd\.ms-excel\.(sheet|template)\.macroEnabled\.main\+xml$/.test(String(attrs(main[0]).ContentType))) return
    const sheets = getChildren(getChildren(workbook, 'sheets')[0], 'sheet')
    if (sheets.length !== doc.sheets.length) return
    const seen = new Set<string>()
    for (const [i, sheet] of doc.sheets.entries()) {
      const name = sheet.name.toUpperCase()
      const metrics = sheet.columnMetrics ?? DEFAULT_COLUMN_METRICS
      // Pivot discovery can succeed even if the optional definitions fail.
      // Unreadable worksheet relationships also leave the inventory unknown.
      if (sheet.pivotRegions?.length || sheet.pivotTables?.length ||
        sheet.diagnostics?.some(d => d.feature === 'pivot-location-unreadable' || d.feature === 'pivot-control-refs-unreadable')) return
      if (!sheet.sourcePartPath || sheet.kind !== 'worksheet' || !name || name.length > 31 || seen.has(name) ||
        (attrs(sheets[i]).state ?? 'visible') !== 'visible' || sheet.merges.length ||
        !visible(metrics.defaultWidthPx) || !visibleRow(sheet.defaultRowHeightPt) ||
        sheet.rows.some(r => r.hidden || !visibleRow(r.heightPt)) || sheet.cols.some(c => c.hidden || (c.widthChars !== undefined && !visible(columnWidthPx(c.widthChars, metrics.maxDigitWidthPx))))) return
      // A missing or repeated Id can hide a pivot from the resolved relationship map.
      const path = sheet.sourcePartPath
      const slash = path.lastIndexOf('/') + 1
      const rels = await pkg.xml(`${path.slice(0, slash)}_rels/${path.slice(slash)}.rels`)
      if ((rels && xmlRoot(rels)?.collision) || getChildren(rels, 'Relationship').some(r => attrs(r).Type?.endsWith('/pivotTable'))) return
      seen.add(name)
      const root = await pkg.xml(sheet.sourcePartPath)
      if (!root) return
      const element = xmlRoot(root)
      if (element?.name !== 'worksheet' || element.collision || !element.uri || !worksheetNamespaces.has(element.uri)) return
      // Ordinary viewing takes the first container and merges duplicate rows.
      // Their discarded geometry cannot establish visibility for a macro.
      if (getChildren(root, 'worksheet').length || getChildren(root, 'cols').length > 1 ||
        getChildren(root, 'sheetData').length !== 1 || getChildren(root, 'sheetFormatPr').length > 1 ||
        getChildren(root, 'mergeCells').length > 1 || sheet.diagnostics?.some(d => d.feature === 'duplicate-row')) return
      if (getChildren(root, 'pivotTableParts').length || getChildren(root, 'sheetProtection').length || getChildren(root, 'protectedRanges').length ||
        attrs(getChildren(root, 'sheetFormatPr')[0]).zeroHeight !== undefined) return
    }
    admitted.add(doc)
  } catch { /* Missing evidence disables execution, never ordinary viewing. */ }
}
