import { attrs, getChildren, hasQualifiedAttribute, orderedElementNamespaceUri as namespace, type XmlNode } from '../../core/xml'
import type { XlsxDrawing, XlsxSheet } from '../types'

export interface Binding { module?: string; name: string }
export interface Control {
  binding: Binding
  label: string
  x: number
  y: number
  width: number
  height: number
  legacy?: boolean
  drawingIndex?: number
}

// [0] is the current workbook. Never shorten a malformed or foreign name.
export function localBinding(raw?: string): Binding | undefined {
  if (!raw || raw.length > 515) return
  const match = /^(?:\[0\]!)?(?:([a-z][a-z0-9_]{0,254})\.)?([a-z][a-z0-9_]{0,254})$/i.exec(raw)
  if (match) return { module: match[1]?.toLowerCase(), name: match[2].toLowerCase() }
}

// Keep local object identity outside the serialisable model and independent
// of the intentionally truncated document-level macro report.
const shapes = new WeakMap<XlsxDrawing, Binding>()
const buttons = new WeakMap<XlsxSheet, Control[]>()
export function bindShape(drawing: XlsxDrawing, node: XmlNode) {
  const ns = namespace(node)
  if ((ns !== 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing' &&
    ns !== 'http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing') || hasQualifiedAttribute(node, 'macro')) return
  const nv = getChildren(node, drawing.source.element === 'pic' ? 'nvPicPr' : 'nvSpPr')
  if (nv.length !== 1 || namespace(nv[0]) !== ns) return
  const props = getChildren(nv[0], 'cNvPr')
  if (props.length !== 1 || namespace(props[0]) !== ns ||
    ['hidden', 'name', 'id'].some(k => hasQualifiedAttribute(props[0], k))) return
  const hidden = attrs(props[0]).hidden
  if (hidden !== undefined && hidden !== '0' && hidden !== 'false') return
  const binding = localBinding(attrs(node).macro)
  if (binding && drawing.source.id) shapes.set(drawing, binding)
}

export function bindButtons(sheet: XlsxSheet, root: XmlNode) {
  const controls = buttons.get(sheet) ?? []
  for (const shape of getChildren(root, 'shape')) {
    if (controls.length >= 256) break
    if (namespace(shape) !== 'urn:schemas-microsoft-com:vml' ||
      hasQualifiedAttribute(shape, 'style') || hasQualifiedAttribute(shape, 'id')) continue
    const client = getChildren(shape, 'ClientData')
    if (client.length !== 1 || namespace(client[0]) !== 'urn:schemas-microsoft-com:office:excel' ||
      hasQualifiedAttribute(client[0], 'ObjectType') || attrs(client[0]).ObjectType !== 'Button') continue
    const formula = getChildren(client[0], 'FmlaMacro')
    if (formula.length !== 1 || namespace(formula[0]) !== namespace(client[0]) ||
      Object.keys(formula[0]).some(key => key !== '#text' && key !== '@attrs')) continue
    const binding = localBinding(formula[0]['#text'])
    const { style, id } = attrs(shape)
    if (!binding || !id || id.length > 128 || !style || style.length > 1024) continue
    const fields = new Map(style.split(';').map(pair => {
      const [k, v] = pair.split(':')
      return [k.trim().toLowerCase(), v?.trim()]
    }))
    if (fields.get('position') !== 'absolute' || fields.has('visibility') || fields.has('display') || fields.has('rotation')) continue
    const point = (key: string) => {
      const value = fields.get(key)
      return value && /^\d+(?:\.\d+)?pt$/.test(value) ? parseFloat(value) * 4 / 3 : NaN
    }
    const x = point('margin-left'), y = point('margin-top'), width = point('width'), height = point('height')
    if (![x,y,width,height].every(n => Number.isFinite(n) && n <= 1e7) || !width || !height) continue
    controls.push({ binding, label: id, x, y, width, height, legacy: true })
  }
  if (controls.length) buttons.set(sheet, controls)
}

function drawingBox(d: XlsxDrawing) {
  const box = { x: d.xEmu / 9525, y: d.yEmu / 9525, width: d.widthEmu / 9525, height: d.heightEmu / 9525 }
  if (Object.values(box).every(n => Number.isFinite(n) && Math.abs(n) <= 1e7) && box.width > 0 && box.height > 0)
    return box
}

// remapDrawings preserves array order and the original source object. Only
// borrow the painted box, never the binding, from a session-sized copy.
export function controlBox(control: Control, sheet: XlsxSheet, sized?: readonly XlsxDrawing[]) {
  const i = control.drawingIndex
  if (i === undefined || !sized) return control
  const placed = sized[i]
  if (placed && placed.source === sheet.drawings?.[i]?.source) return drawingBox(placed)
}

export function controlsFor(sheet: XlsxSheet): Control[] {
  const result = [...buttons.get(sheet) ?? []]
  for (const [drawingIndex, d] of (sheet.drawings ?? []).entries()) {
    if (result.length >= 256) break
    const binding = shapes.get(d)
    if (!binding || d.group || d.rotationDeg || d.transformValid === false) continue
    const { name, id } = d.source
    const box = drawingBox(d)
    if (box) result.push({ binding, drawingIndex, label: (name || id || 'Shape').slice(0, 128), ...box })
  }
  return result
}
