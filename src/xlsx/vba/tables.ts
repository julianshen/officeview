import {
  attrs, getChildren, hasQualifiedAttribute, orderedAttributeNamespaceUri, orderedChildren,
  orderedElementNamespaceUri, parseXmlOrdered, textOf, xmlRoot, type XmlNode,
} from '../../core/xml'
import type { OfficePackage } from '../../core/zip'
import { isTableColumn, isTableName } from '../../worker/vba/wire'
import type { XlsxDocument } from '../types'
import { columnToLetters, isValidCoordinate } from '../view/coordinates'
import type { NamedRange } from './namedRanges'

interface Product {
  col: number
  left: number
  right: number
  formula: string
}
export interface StaticTable extends NamedRange {
  columns: readonly string[]
  products: readonly Readonly<Product>[]
}
const relationships = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const spreadsheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships'
const tableType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml'
const positiveId = (id: string) => /^[1-9]\d{0,9}$/.test(id) && Number(id) <= 0xffffffff

function elements(node: XmlNode, uri: string, allowed: string[]) {
  return orderedChildren(node).every(([tag, child]) => tag === '#text'
    ? !String(child['#text']).trim()
    : allowed.includes(tag) && orderedElementNamespaceUri(child) === uri)
}

// A calculated column is a product of two plain same-row fields. Resolve
// identifiers to column offsets here. No workbook text becomes executable.
function product(formula: string, col: number, table: string, titles: string[]) {
  if (formula.length > 320) return
  const parts = formula.split('*')
  if (parts.length !== 2) return
  const [left, right] = parts.map(part => {
    const m = /^([a-z_][a-z0-9_]*)?\[(?:@([a-z0-9_ ]+)|\[#This Row\],\[([a-z0-9_ ]+)\])\]$/i.exec(part.trim())
    if (!m || (m[1] && m[1].toUpperCase() !== table.toUpperCase())) return -1
    return titles.findIndex(name => name.toUpperCase() === (m[2] ?? m[3]).toUpperCase())
  })
  if (left >= 0 && right >= 0) return Object.freeze({ col, left, right, formula })
}

function formulaText(node: XmlNode) {
  if (orderedElementNamespaceUri(node) !== spreadsheet || Object.keys(attrs(node)).length ||
      orderedChildren(node).some(([tag]) => tag !== '#text')) return
  return textOf(node)
}

// Check the original body markup, including hidden rows and formula
// exceptions. The ordinary reader alone would take the first of two f tags.
function bodyFormulas(root: XmlNode) {
  const data = getChildren(root, 'sheetData')
  if (data.length !== 1 || orderedElementNamespaceUri(data[0]) !== spreadsheet) throw Error('table data')
  const formulas = new Map<string, string>()
  for (const row of getChildren(data[0], 'row')) {
    if (orderedElementNamespaceUri(row) !== spreadsheet) throw Error('table row')
    for (const cell of getChildren(row, 'c')) {
      const ref = attrs(cell).r, nodes = getChildren(cell, 'f')
      if (orderedElementNamespaceUri(cell) !== spreadsheet || hasQualifiedAttribute(cell, 'r') ||
          !ref || formulas.has(ref) || formulas.size >= 10000) throw Error('table cell')
      formulas.set(ref, nodes.length === 1 ? formulaText(nodes[0]) ?? '' : '')
    }
  }
  return formulas
}

// The viewing model tolerates aliases, missing metadata and normalized
// rectangles. Only admit a complete, unambiguous set of fixed tables. Pair
// each declaration with its actual worksheet relationship and table part.
export async function readTables(doc: XlsxDocument, pkg: OfficePackage, types: XmlNode, workbook: XmlNode): Promise<readonly StaticTable[]> {
  const tables: StaticTable[] = []
  const ids = new Set<string>(), names = new Set<string>(), paths = new Set<string>()
  let columns = 0, remaining = 4 * 1024 * 1024
  const ordered = async (path: string, limit: number) => {
    const source = await pkg.boundedText(path, Math.min(limit, remaining))
    // Processing instructions can attach pseudo-attributes to a sibling
    // in the ordered reader. Allow just the leading XML declaration.
    if (!source || source.replace(/^<\?xml\s[^?]*\?>/, '').includes('<?')) throw new Error('table XML')
    remaining -= new TextEncoder().encode(source).length
    return parseXmlOrdered(source)
  }
  for (const group of getChildren(workbook, 'definedNames')) {
    for (const node of getChildren(group, 'definedName')) names.add(attrs(node).name?.toUpperCase())
  }
  const overrides = getChildren(types, 'Override').map(attrs)
  for (const [sheet, ws] of doc.sheets.entries()) {
    if (!ws.tables?.length) continue
    const path = ws.sourcePartPath!, slash = path.lastIndexOf('/') + 1
    const linkPath = path.slice(0, slash) + '_rels/' + path.slice(slash) + '.rels'
    const rawLinks = await pkg.xml(linkPath), rawSheet = await pkg.xml(path)
    if (!rawLinks || xmlRoot(rawLinks)?.name !== 'Relationships' || xmlRoot(rawLinks)?.uri !== packageRels ||
        !rawSheet || xmlRoot(rawSheet)?.uri !== spreadsheet) return []
    const links = await ordered(linkPath, 65536), root = await ordered(path, 2 * 1024 * 1024)
    if (!elements(links, packageRels, ['Relationship'])) return []
    const targets = new Map<string, string>()
    for (const link of getChildren(links, 'Relationship')) {
      const { Id, Type, Target, TargetMode } = attrs(link)
      if (Type !== relationships + '/table') continue
      if (['Id', 'Target', 'Type', 'TargetMode'].some(k => hasQualifiedAttribute(link, k)) ||
          (TargetMode ?? 'Internal') !== 'Internal' || !/^(?:\.\.\/|\/xl\/)tables\/[\w.-]+\.xml$/.test(Target)) return []
      targets.set(Id, Target.replace(/^(?:\.\.|\/xl)\//, 'xl/'))
    }
    let bodies: Map<string, string> | undefined
    const groups = getChildren(root, 'tableParts'), parts = getChildren(groups[0], 'tablePart')
    if (groups.length !== 1 || orderedElementNamespaceUri(groups[0]) !== spreadsheet ||
        !elements(groups[0], spreadsheet, ['tablePart']) || parts.length !== ws.tables.length ||
        (attrs(groups[0]).count ?? String(parts.length)) !== String(parts.length)) return []
    for (const [i, meta] of ws.tables.entries()) {
      const part = parts[i], id = attrs(part).id, file = meta.partPath
      if (orderedAttributeNamespaceUri(part, 'id') !== relationships || targets.get(id) !== file ||
          paths.has(file) || pkg.has(file.replace(/([^/]+)$/, '_rels/$1.rels'))) return []
      paths.add(file)
      const declarations = overrides.filter(a => a.PartName === '/' + file)
      if (declarations.length !== 1 || declarations[0].ContentType !== tableType) return []
      const raw = await pkg.xml(file), element = raw && xmlRoot(raw)
      if (element?.name !== 'table' || element.collision || element.uri !== spreadsheet) return []
      const tree = await ordered(file, 65536), a = attrs(tree)
      const { firstRow: row, firstCol: col, rows, cols } = meta.extent
      const first = { sheet, row, col }, last = { sheet, row: row + rows - 1, col: col + cols - 1 }
      columns += cols
      if (columns > 512 || rows < 2 || !isValidCoordinate(row, col) || !isValidCoordinate(last.row, last.col) ||
          a.ref !== columnToLetters(col) + (row + 1) + ':' + columnToLetters(last.col) + (last.row + 1) ||
          tables.some(t => t.first.sheet === sheet && row <= t.last.row && last.row >= t.first.row &&
            col <= t.last.col && last.col >= t.first.col)) return []
      const name = a.displayName
      if (!name || !isTableName(name) || (a.name ?? name) !== name || names.has(name.toUpperCase()) ||
          !positiveId(a.id) || ids.has(a.id) || (a.tableType ?? 'worksheet') !== 'worksheet' || a.connectionId !== undefined ||
          !['0', 'false'].includes(a.insertRow ?? '0') || (a.headerRowCount ?? '1') !== '1' || (a.totalsRowCount ?? '0') !== '0' ||
          ['id', 'displayName', 'name', 'ref', 'headerRowCount', 'totalsRowCount', 'insertRow', 'tableType'].some(k => hasQualifiedAttribute(tree, k)) ||
          !elements(tree, spreadsheet, ['autoFilter', 'tableColumns', 'tableStyleInfo'])) return []
      names.add(name.toUpperCase())
      ids.add(a.id)
      const filters = getChildren(tree, 'autoFilter')
      if (filters.length > 1 || filters.some(f => attrs(f).ref !== a.ref || !elements(f, spreadsheet, []))) return []
      const groups = getChildren(tree, 'tableColumns'), fields = getChildren(groups[0], 'tableColumn')
      if (groups.length !== 1 || fields.length !== cols || (attrs(groups[0]).count ?? String(cols)) !== String(cols) ||
          !elements(groups[0], spreadsheet, ['tableColumn'])) return []
      const titles: string[] = [], fieldIds = new Set<string>()
      for (const field of fields) {
        const { name, id } = attrs(field)
        if (!positiveId(id) || fieldIds.has(id) || !name || !isTableColumn(name) || attrs(field).queryTableFieldId !== undefined ||
            hasQualifiedAttribute(field, 'id') || hasQualifiedAttribute(field, 'name') || !elements(field, spreadsheet, ['calculatedColumnFormula'])) return []
        fieldIds.add(id)
        titles.push(name)
      }
      if (new Set(titles.map(t => t.toUpperCase())).size !== cols) return []
      const products: Readonly<Product>[] = []
      for (const [index, field] of fields.entries()) {
        const nodes = getChildren(field, 'calculatedColumnFormula')
        if (!nodes.length) continue
        const source = nodes.length === 1 && formulaText(nodes[0])
        const item = source && product(source, index, name, titles)
        if (!item || rows > 10000) return []
        bodies ??= bodyFormulas(root)
        const letter = columnToLetters(col + index)
        for (let r = row + 1; r <= last.row; r++)
          if (bodies.get(letter + (r + 1)) !== item.formula) return []
        products.push(item)
      }
      if (products.some(p => products.some(q => p.left === q.col || p.right === q.col))) return []
      tables.push(Object.freeze({ name, first: Object.freeze(first), last: Object.freeze(last),
        columns: Object.freeze(titles), products: Object.freeze(products) }))
    }
  }
  return tables.length === doc.tables?.length ? Object.freeze(tables) : []
}
