/**
 * Rich values ([MS-XLSX] 2.1.x richData parts): what a cell's `vm` attribute
 * points at. Excel saves a Python object (the card it shows for a DataFrame)
 * and a Python plot this way; the cell's own `<v>` is only a fallback error.
 *
 * The chain is cell `vm` -> `xl/metadata.xml` valueMetadata -> XLRICHVALUE
 * future record -> a rich value in rdrichvalue.xml, whose keys are named by
 * its structure in rdrichvaluestructure.xml. A key of type `r` names another
 * rich value, `a` an array in rdarray.xml, and a local image names a
 * relationship of richValueRel.xml. Only what a caller asks for is resolved,
 * every step is bounded, and a broken link yields undefined, never a guess.
 */
import type { OfficePackage } from '../core/zip'
import { attrs, getChild, getChildren, parseXml, textOf, type XmlNode } from '../core/xml'
import { resolvePartTarget } from '../drawing/parts'
import { decodeXlsxString } from './strings'

/** What the rich value reader needs of a package. */
export type RichValuePackage = Pick<OfficePackage, 'has' | 'boundedText'>
type Pkg = RichValuePackage

const RICH_VALUE_EXT = '{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}'
/** A rich data part is read only while it inflates to at most this many bytes. */
export const RICH_PART_MAX_BYTES = 16 * 1024 * 1024
/** At most this many cells of an array preview are kept. */
export const RICH_ARRAY_MAX_CELLS = 10_000
/** References between rich values are followed at most this deep. */
const MAX_DEPTH = 4
/**
 * The work one workbook's rich values may cost: one unit per value or key read and per array cell kept. Past it
 * nothing more is resolved, so a file whose values name each other many times over cannot hold the parse.
 */
export const RICH_WORK_MAX = 2_000_000

export type RichScalar = string | number | boolean | null
export interface RichArray { rows: number; cols: number; /** Row by row; cut at `RICH_ARRAY_MAX_CELLS`. */ values: RichScalar[]; truncated?: true }
export interface RichImage {
  /** The picture's part, e.g. `xl/media/image1.png`. */
  part: string
  /** Its alternative text, when the file carries one. */
  text?: string
  /** The picture's bytes and type, when a caller loaded them: PNG, JPEG or GIF only. */
  data?: Uint8Array
  mime?: 'image/png' | 'image/jpeg' | 'image/gif'
}
/** One rich value with its keys resolved: a reference becomes the value it names. */
export interface RichValue { type: string; fields: Record<string, RichScalar | RichValue | RichArray | RichImage | undefined> }

interface Structure { type: string; keys: Array<{ name: string; kind: string }> }

export interface RichValues {
  /** The rich value a cell's `vm` (1-based) names, or undefined when any link is missing. */
  forCell(vm: number): RichValue | undefined
}

const index = (text: string | undefined): number | undefined => text !== undefined && /^\d{1,9}$/.test(text) ? Number(text) : undefined

async function part(pkg: Pkg, path: string | undefined): Promise<XmlNode | undefined> {
  if (!path || !pkg.has(path)) return undefined
  // Bounded by what the part really inflates to: a declared size is only a claim.
  try { const text = await pkg.boundedText(path, RICH_PART_MAX_BYTES); return text === undefined ? undefined : parseXml(text) } catch { return undefined }
}

/** `vm` (1-based) -> rich value index, from the workbook's cell metadata part. */
function valueIndices(metadata: XmlNode | undefined): Map<number, number> {
  const out = new Map<number, number>()
  if (!metadata) return out
  const types = getChildren(getChild(metadata, 'metadataTypes'), 'metadataType').map(t => attrs(t).name)
  const future = getChildren(metadata, 'futureMetadata').find(f => attrs(f).name === 'XLRICHVALUE')
  const records = getChildren(future, 'bk').map(bk => {
    for (const ext of getChildren(getChild(bk, 'extLst'), 'ext')) {
      if (String(attrs(ext).uri).toLowerCase() !== RICH_VALUE_EXT) continue
      for (const [key, value] of Object.entries(ext)) if (key.split(':').at(-1) === 'rvb') {
        const node = (Array.isArray(value) ? value[0] : value) as XmlNode | undefined
        return index(attrs(node).i)
      }
    }
    return undefined
  })
  getChildren(getChild(metadata, 'valueMetadata'), 'bk').forEach((bk, i) => {
    for (const rc of getChildren(bk, 'rc')) {
      const t = index(attrs(rc).t), v = index(attrs(rc).v)
      if (t === undefined || v === undefined || types[t - 1] !== 'XLRICHVALUE') continue
      const rich = records[v]
      if (rich !== undefined) out.set(i + 1, rich)
    }
  })
  return out
}

function scalar(text: string, kind: string): RichScalar {
  if (kind === 's') return decodeXlsxString(text)
  if (kind === 'b') return text === '1' || text === 'true'
  if (kind === 'e') return text
  if (text === '') return null
  const n = Number(text)
  return Number.isFinite(n) ? n : text
}

/**
 * Opens the workbook's rich value parts. `rels` maps a workbook relationship
 * type to its part; `metadataPath` is the sheetMetadata part. Returns
 * undefined when the workbook has no rich values.
 */
export async function openRichValues(pkg: Pkg, metadataPath: string | undefined, rels: ReadonlyMap<string, string>): Promise<RichValues | undefined> {
  const find = (suffix: string) => { for (const [type, path] of rels) if (type.endsWith(suffix)) return path; return undefined }
  const valuesPath = find('/rdRichValue')
  if (!metadataPath || !valuesPath) return undefined
  const [metadata, valuesRoot, structuresRoot, arraysRoot, relsRoot] = await Promise.all([
    part(pkg, metadataPath), part(pkg, valuesPath), part(pkg, find('/rdRichValueStructure')), part(pkg, find('/rdArray')), part(pkg, find('/richValueRel')),
  ])
  if (!metadata || !valuesRoot || !structuresRoot) return undefined
  const byCell = valueIndices(metadata)
  const values = getChildren(valuesRoot, 'rv')
  const structures: Structure[] = getChildren(structuresRoot, 's').map(s => ({ type: attrs(s).t ?? '', keys: getChildren(s, 'k').map(k => ({ name: attrs(k).n ?? '', kind: attrs(k).t ?? '' })) }))
  const arrays = getChildren(arraysRoot, 'a')
  // Local images: richValueRel.xml lists relationship ids in order; its own relationships name the parts.
  const relPath = find('/richValueRel')
  const images: Array<string | undefined> = []
  if (relsRoot && relPath) {
    const slash = relPath.lastIndexOf('/')
    const targets = new Map<string, string>()
    const own = await part(pkg, `${relPath.slice(0, slash)}/_rels/${relPath.slice(slash + 1)}.rels`)
    for (const rel of getChildren(own, 'Relationship')) {
      const a = attrs(rel)
      if (a.Id && a.Target && a.TargetMode !== 'External' && a.Type?.endsWith('/image')) targets.set(a.Id, resolvePartTarget(relPath, a.Target))
    }
    for (const rel of getChildren(relsRoot, 'rel')) {
      const a = attrs(rel)
      const id = a['r:id'] ?? Object.entries(a).find(([key]) => key.split(':').at(-1) === 'id')?.[1]
      const target = id === undefined ? undefined : targets.get(id)
      images.push(target !== undefined && pkg.has(target) ? target : undefined)
    }
  }
  let work = 0
  const arraysDone = new Map<number, RichArray | undefined>()
  const array = (i: number | undefined): RichArray | undefined => {
    if (i === undefined || work > RICH_WORK_MAX) return undefined
    if (arraysDone.has(i)) return arraysDone.get(i)
    // Every attempt is charged, and a refused array is remembered like a read one.
    work += 1
    const node = arrays[i]
    let out: RichArray | undefined
    if (node) {
      const all = getChildren(node, 'v')
      const rows = index(attrs(node).r) ?? 0, cols = index(attrs(node).c) ?? 1
      if (rows * cols === all.length) {
        const kept = all.slice(0, RICH_ARRAY_MAX_CELLS).map(v => scalar(textOf(v), attrs(v).t ?? ''))
        work += kept.length
        out = { rows, cols, values: kept, ...(all.length > kept.length ? { truncated: true as const } : {}) }
      }
    }
    arraysDone.set(i, out)
    return out
  }
  // A value is resolved once and reused. A value that names itself, directly or through others, resolves to
  // undefined at that link. A value cut short by the depth limit is not remembered, since it may be whole from higher up.
  const done = new Map<number, RichValue | undefined>(), active = new Set<number>()
  let cut = false
  const resolve = (i: number | undefined, depth: number): RichValue | undefined => {
    if (i === undefined) return undefined
    if (done.has(i)) return done.get(i)
    if (depth > MAX_DEPTH) { cut = true; return undefined }
    if (active.has(i) || work > RICH_WORK_MAX) return undefined
    // Every attempt is charged, and a value that cannot be read is remembered, so asking again costs nothing.
    work += 1
    const node = values[i]
    const structure = node && structures[index(attrs(node).s) ?? -1]
    const given = node && structure ? getChildren(node, 'v') : undefined
    // Counted before any text is read: a value with far more entries than its structure has keys is refused as is.
    if (!node || !structure || !given || given.length !== structure.keys.length) { done.set(i, undefined); return undefined }
    const raw = given.map(v => textOf(v))
    work += raw.length
    active.add(i)
    const outerCut = cut
    cut = false
    // No prototype: a key is a name from the file, and `__proto__` must stay an ordinary key.
    const fields: RichValue['fields'] = Object.create(null)
    structure.keys.forEach(({ name, kind }, k) => {
      if (kind === 'r') fields[name] = resolve(index(raw[k]), depth + 1)
      else if (kind === 'a') fields[name] = array(index(raw[k]))
      else if (kind === 'spb') fields[name] = undefined
      else fields[name] = scalar(raw[k], kind)
    })
    if (structure.type === '_array') { const a = array(index(raw[0])); if (a) fields.array = a }
    if (structure.type === '_localImage') {
      const target = images[typeof fields['_rvRel:LocalImageIdentifier'] === 'number' ? fields['_rvRel:LocalImageIdentifier'] as number : -1]
      if (target) fields.image = { part: target, ...(typeof fields.Text === 'string' && fields.Text ? { text: fields.Text } : {}) }
    }
    active.delete(i)
    const value: RichValue = { type: structure.type, fields }
    if (!cut && work <= RICH_WORK_MAX) done.set(i, value)
    cut = cut || outerCut
    return value
  }
  return { forCell: vm => { cut = false; return resolve(byCell.get(vm), 0) } }
}
