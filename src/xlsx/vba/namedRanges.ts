import {
  attrs, getChildren, hasQualifiedAttribute, orderedChildren, orderedElementNamespaceUri,
  parseXmlOrdered, textOf, xmlRoot, type XmlNode,
} from '../../core/xml'
import { isRangeName } from '../../worker/vba/wire'
import type { XlsxDocument } from '../types'
import { isValidCoordinate, lettersToColumn } from '../view/coordinates'
import type { Address } from './overlay'

export interface NamedRange { name: string; first: Address; last: Address }

// Only absolute, explicitly sheet-qualified rectangles have a known base.
// Never ask Excel's formula evaluator to resolve a definition.
function rectangle(doc: XlsxDocument, name: string, source: string, local?: number): NamedRange | undefined {
  if (source.length > 100) return
  const match = /^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_.]*))!\$([a-zA-Z]{1,3})\$([1-9]\d{0,6})(?::\$([a-zA-Z]{1,3})\$([1-9]\d{0,6}))?$/.exec(source)
  if (!match) return
  const title = match[1]?.replace(/''/g, "'") ?? match[2]
  if (/[\[\]:*?\/\\]/.test(title)) return
  const sheet = doc.sheets.findIndex(s => s.name === title)
  if (sheet < 0 || (local !== undefined && sheet !== local)) return
  try {
    const first = { sheet, row: Number(match[4]) - 1, col: lettersToColumn(match[3]) }
    const last = match[5] ? { sheet, row: Number(match[6]) - 1, col: lettersToColumn(match[5]) } : first
    if (isValidCoordinate(first.row, first.col) && isValidCoordinate(last.row, last.col) &&
        first.row <= last.row && first.col <= last.col) return { name, first, last }
  } catch { /* Beyond XFD. */ }
}

// Run only on the bounded workbook part during admission. The ordinary
// viewer intentionally accepts e.g. localSheetId="0x" as 0. Never infer
// write access from that metadata or from a deserialised workbook.
export function readNamedRanges(source: string, workbook: XmlNode, doc: XlsxDocument): NamedRange[] {
  const definitions = doc.definedNames
  if (!definitions?.length || definitions.length > 256 || !doc.tables) return []
  const uri = xmlRoot(workbook)?.uri
  const tree = parseXmlOrdered(source)
  const groups = getChildren(tree, 'definedNames')
  if (groups.length !== 1 || orderedElementNamespaceUri(groups[0]) !== uri) return []
  const group = groups[0]
  const pending = [tree]
  while (pending.length) {
    const parent = pending.pop()!
    for (const [tag, child] of orderedChildren(parent)) {
      if (tag === '#text') continue
      if (tag === 'definedNames' && parent !== tree) return []
      if (tag === 'definedName' && (parent !== group || orderedElementNamespaceUri(child) !== uri)) return []
      pending.push(child)
    }
  }
  const entries = getChildren(group, 'definedName')
  const ordinary = getChildren(getChildren(workbook, 'definedNames')[0], 'definedName')
  if (entries.length !== definitions.length || ordinary.length !== entries.length) return []
  const tables = new Set<string>()
  for (const table of doc.tables) {
    tables.add(table.name.toUpperCase())
    tables.add(table.displayName.toUpperCase())
  }
  // Record conflicts before filtering unsupported definitions. In particular
  // a hidden or dynamic local must never expose a same-named workbook range.
  const seen = new Set<string>(), ambiguous = new Set<string>()
  for (const { name } of definitions) {
    const key = name.toUpperCase()
    if (seen.has(key)) ambiguous.add(key)
    seen.add(key)
  }
  const ranges: NamedRange[] = []
  for (const [i, node] of entries.entries()) {
    const a = attrs(node), plain = attrs(ordinary[i]), definition = definitions[i]
    // Processing instructions can leave pseudo-attributes on the previous
    // sibling in the ordered reader. Require agreement on every flag.
    if (Object.keys(a).some(key => a[key] !== plain[key]) || Object.keys(plain).some(key => a[key] !== plain[key])) return []
    if (orderedChildren(node).some(([tag]) => tag !== '#text') ||
        a.name !== definition.name || textOf(node) !== definition.source) return []
    const name = a.name.toUpperCase()
    if (!isRangeName(a.name) || ambiguous.has(name) || tables.has(name)) continue
    if (Object.keys(a).some(k => hasQualifiedAttribute(node, k) ||
      !['name', 'localSheetId', 'comment', 'hidden', 'function', 'vbProcedure', 'xlm', 'workbookParameter'].includes(k))) continue
    if ([a.hidden, a.function, a.vbProcedure, a.xlm, a.workbookParameter].some(
      flag => flag !== undefined && flag !== '0' && flag !== 'false')) continue
    const local = definition.localSheetIndex
    if (a.localSheetId !== (local === undefined ? undefined : String(local))) continue
    const range = rectangle(doc, name, definition.source, local)
    if (range) ranges.push(range)
  }
  return ranges
}
