import {
  attrs, getChildren, hasQualifiedAttribute, orderedChildren, orderedElementNamespaceUri,
  parseXml, parseXmlOrdered, xmlRoot, type XmlNode,
} from '../../core/xml'
import type { OfficePackage } from '../../core/zip'
import { columnWidthPx, DEFAULT_COLUMN_METRICS } from '../columnWidth'
import type { XlsxDocument } from '../types'
import { readTables, type StaticTable } from './tables'
import { readNamedRanges, type NamedRange } from './namedRanges'

const worksheetNamespaces = new Set([
  'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  'http://purl.oclc.org/ooxml/spreadsheetml/main',
])
const visible = (px: number) => Number.isFinite(px) && px > 0
const visibleRow = (pt?: number) => pt === undefined || visible(Math.round(pt * (96 / 72)))

// The ordinary reader strips prefixes. Verify the actual namespace and
// placement of workbookPr before allowing a date to cross the worker boundary.
function knownDateSystem(source: string, workbook: XmlNode, doc: XlsxDocument) {
  const root = xmlRoot(workbook)
  if (root?.name !== 'workbook' || !root.uri || !worksheetNamespaces.has(root.uri)) return false
  const properties = getChildren(workbook, 'workbookPr')
  if (properties.length > 1) return false
  let epoch: string | undefined
  if (source.includes('workbookPr')) {
    const tree = parseXmlOrdered(source)
    const pending = [tree]
    while (pending.length) {
      const parent = pending.pop()!
      for (const [name, child] of orderedChildren(parent)) {
        if (name === '#text') continue
        if (name === 'workbookPr') {
          const uri = orderedElementNamespaceUri(child)
          if (parent === tree) {
            if (epoch !== undefined || uri !== root.uri || hasQualifiedAttribute(child, 'date1904') ||
              attrs(child).date1904 !== attrs(properties[0]).date1904) return false
            epoch = attrs(child).date1904 ?? '0'
          } else if (!uri || worksheetNamespaces.has(uri)) return false
          // Extension elements such as x15:workbookPr configure unrelated
          // features. Their local names alone do not make them date settings.
        }
        pending.push(child)
      }
    }
  }
  if (properties.length !== Number(epoch !== undefined)) return false
  const flag = epoch ?? '0'
  return ['0', '1', 'false', 'true'].includes(flag) &&
    doc.semantics?.dateSystem === (flag === '1' || flag === 'true' ? '1904' : '1900')
}

// A precision-as-displayed workbook needs formatting-aware arithmetic.
// Keep the existing direct action separate from chain eligibility.
const fullPrecision = new WeakSet<XlsxDocument>()
export const supportsChainPrecision = (doc: XlsxDocument) => fullPrecision.has(doc)
function normalPrecision(source: string, workbook: XmlNode) {
  if (!source.includes('fullPrecision')) return true
  const settings = getChildren(workbook, 'calcPr')
  if (settings.length !== 1) return false
  const tree = parseXmlOrdered(source)
  const pending = [tree]
  let found = false
  while (pending.length) {
    const parent = pending.pop()!
    for (const [name, child] of orderedChildren(parent)) {
      if (name === '#text') continue
      if (name === 'calcPr') {
        const flag = attrs(child).fullPrecision
        if (found || parent !== tree || orderedElementNamespaceUri(child) !== xmlRoot(workbook)?.uri ||
          hasQualifiedAttribute(child, 'fullPrecision') || flag !== attrs(settings[0]).fullPrecision ||
          (flag !== '1' && flag !== 'true')) return false
        found = true
      }
      pending.push(child)
    }
  }
  return found
}

// The viewing parser takes the last relationship for each ID. A missing
// or repeated ID must not hide a table that would shadow a defined name.
function knownTableLinks(root: XmlNode, rels?: XmlNode) {
  const ids = new Set<string>(), tables = new Set<string>()
  for (const rel of getChildren(rels, 'Relationship')) {
    const { Id, Type } = attrs(rel)
    if (!Id || ids.has(Id)) return false
    ids.add(Id)
    if (Type?.endsWith('/table')) tables.add(Id)
  }
  for (const parts of getChildren(root, 'tableParts')) {
    for (const part of getChildren(parts, 'tablePart')) if (!tables.delete(attrs(part).id)) return false
  }
  return !tables.size
}

// Only a locally parsed workbook can carry this evidence. Do not trust a
// deserialised model or assume an omitted protection flag means permission.
const admitted = new WeakSet<XlsxDocument>()
// Cross-sheet consent needs actual, distinct sheet identities. Never use
// the viewing fallback name or a second alias of an existing worksheet.
const chainSheets = new WeakMap<XlsxDocument, readonly string[]>()
export const admittedSheetNames = (doc: XlsxDocument) => chainSheets.get(doc)
// Extra evidence for operations that move values or hide rows. Cell metadata
// (including metadata on otherwise blank cells) may not survive normal parsing.
const plainSheets = new WeakSet<XlsxDocument['sheets'][number]>()
export const allowsRowOperations = (sheet: XlsxDocument['sheets'][number]) => plainSheets.has(sheet)
// Table operations require a separate grant. Losing the table metadata
// later must never turn the same sheet into a plain worksheet.
const singleTableSheets = new WeakSet<XlsxDocument['sheets'][number]>()
export const allowsTableOperations = (sheet: XlsxDocument['sheets'][number]) => singleTableSheets.has(sheet)
const tables = new WeakMap<XlsxDocument, readonly StaticTable[]>()
export const admittedTables = (doc: XlsxDocument) => tables.get(doc) ?? []
const ranges = new WeakMap<XlsxDocument, readonly NamedRange[]>()
export const admittedRanges = (doc: XlsxDocument) => ranges.get(doc) ?? []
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
    const source = await pkg.boundedText('xl/workbook.xml', 1024 * 1024)
    if (!source || !knownDateSystem(source, workbook, doc)) return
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
    let checkNames = !!doc.definedNames?.length && doc.definedNames.length <= 256 && !!doc.tables
    let checkTables = !!doc.tables?.length && doc.tables.length <= 64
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
      if (!sheet.tablesUnknown && !sheet.frozen &&
          !sheet.rows.some(r => r.styled || r.richText) &&
          !['autoFilter', 'sortState', 'hyperlinks', 'dataValidations', 'conditionalFormatting',
            'extLst', 'scenarios', 'oleObjects', 'customSheetViews', 'AlternateContent'].some(tag => getChildren(root, tag).length) &&
          !getChildren(getChildren(root, 'cols')[0], 'col').some(c => attrs(c).style !== undefined) &&
          !getChildren(rels, 'Relationship').some(r => /comment|hyperlink/i.test(attrs(r).Type ?? ''))) {
        const groups = getChildren(root, 'tableParts')
        const links = getChildren(rels, 'Relationship').filter(r => /\/table$/i.test(attrs(r).Type ?? ''))
        if (!groups.length && !sheet.tables?.length && !links.length)
          plainSheets.add(sheet)
        else if (links.length === 1 && sheet.tables?.length === 1 && groups.length === 1 && getChildren(groups[0], 'tablePart').length === 1)
          singleTableSheets.add(sheet)
      }
      if ((checkTables || checkNames) && !knownTableLinks(root, rels)) checkNames = checkTables = false
      // Ordinary viewing takes the first container and merges duplicate rows.
      // Their discarded geometry cannot establish visibility for a macro.
      if (getChildren(root, 'worksheet').length || getChildren(root, 'cols').length > 1 ||
        getChildren(root, 'sheetData').length !== 1 || getChildren(root, 'sheetFormatPr').length > 1 ||
        getChildren(root, 'mergeCells').length > 1 || sheet.diagnostics?.some(d => d.feature === 'duplicate-row')) return
      if (getChildren(root, 'pivotTableParts').length || getChildren(root, 'sheetProtection').length || getChildren(root, 'protectedRanges').length ||
        attrs(getChildren(root, 'sheetFormatPr')[0]).zeroHeight !== undefined) return
    }
    admitted.add(doc)
    if (normalPrecision(source, workbook)) fullPrecision.add(doc)
    if (new Set(doc.sheets.map(s => s.sourcePartPath)).size === sheets.length) {
      const group = getChildren(parseXmlOrdered(source), 'sheets')[0]
      const ordered = getChildren(group, 'sheet')
      const uri = xmlRoot(workbook)?.uri
      if (orderedElementNamespaceUri(group) === uri && ordered.length === sheets.length &&
          doc.sheets.every(({ name }, i) => orderedElementNamespaceUri(ordered[i]) === uri &&
            attrs(ordered[i]).name === name && attrs(sheets[i]).name === name &&
            !hasQualifiedAttribute(ordered[i], 'name') && !hasQualifiedAttribute(ordered[i], 'state') &&
            !/[\p{Cc}\p{Cf}\p{Default_Ignorable_Code_Point}\u2800\[\]:*?\\/]|[^\S ]/u.test(name) &&
            !name.startsWith("'") && !name.endsWith("'"))) {
        chainSheets.set(doc, Object.freeze(doc.sheets.map(s => s.name)))
      }
    }
    if (checkTables && chainSheets.has(doc)) {
      try { tables.set(doc, await readTables(doc, pkg, types, workbook)) }
      catch { /* Incomplete table evidence withholds table access only. */ }
    }
    if (!checkNames) return
    // Inspect the cached part itself. Prefix stripping can overwrite a
    // name, and the ordinary reader prefers a nested table if present.
    for (const table of doc.tables ?? []) {
      const root = await pkg.xml(table.partPath)
      const element = root && xmlRoot(root)
      if (!root || element?.name !== 'table' || element.collision || !element.uri ||
          !worksheetNamespaces.has(element.uri) || getChildren(root, 'table').length) return
    }
    ranges.set(doc, readNamedRanges(source, workbook, doc))
  } catch { /* Missing evidence disables execution, never ordinary viewing. */ }
}
