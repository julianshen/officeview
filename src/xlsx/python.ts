/**
 * Python cells ([MS-XLSX] 2.1.23, 2.3.10). A workbook keeps each Python cell
 * as an ordinary formula `_xlfn._xlws.PY(script, returnType, …references)` and
 * the code itself in one part, reached from the workbook by the Python
 * relationship. This module reads that part and ties each cell to its script.
 *
 * Nothing here runs Python, and reporting a Python cell never triggers a run:
 * the cells keep the results the file saved.
 */
import type { OfficePackage } from '../core/zip'
import { PackageError } from '../core/package-error'
import { attrs, getChild, getChildren, parseXml, textOf, xmlRoot, type XmlNode } from '../core/xml'
import { decodeXlsxString } from './strings'
import type { RichArray, RichImage, RichValue, RichValues } from './richValues'
import type { XlsxCell, XlsxSheet } from './types'

export const PYTHON_RELATIONSHIP = 'http://schemas.microsoft.com/office/2023/09/relationships/Python'
export const PYTHON_NAMESPACE = 'http://schemas.microsoft.com/office/spreadsheetml/2023/python'

export { PYTHON_NOTICE, PYTHON_NOTICE_CODE } from '../core/python'

/** At most this many pictures are drawn inside cells. A cell past it keeps the fallback the file saved. */
export const PYTHON_CELL_PICTURES_MAX = 1024
/** The Python part is read only while it inflates to at most this many bytes; a larger one is reported without its code. */
export const PYTHON_PART_MAX_BYTES = 8 * 1024 * 1024
/** At most this many cells are listed; `cellCount` still counts them all. */
export const PYTHON_CELLS_MAX = 4096
/** Saved pictures are loaded up to this size each, and this much in all; a picture past either is reported without bytes. */
export const PYTHON_IMAGE_MAX_BYTES = 8 * 1024 * 1024
export const PYTHON_IMAGES_MAX_BYTES = 32 * 1024 * 1024

export interface PythonCell {
  /** The sheet's name. */
  sheet: string
  /** The cell's A1 address. */
  ref: string
  /** 0-based index into `PythonInfo.scripts`. */
  script: number
  /** What the cell returns: an Excel value (0 in the file) or a Python object (1). */
  returns: 'value' | 'object'
  /** The formula's further arguments as written; the script names argument x as `%Px%`, so `%P2%` is `args[0]`. */
  args: string[]
  /** The file carries a saved result for the cell. */
  hasSavedResult: boolean
  /** The formula names a script the part does not hold. */
  missingScript?: true
  /** What Excel saved for a cell whose result is not a plain value: a Python object or a picture. */
  result?: PythonResult
}

/** A saved Python object (Excel shows it as a card) or a saved picture in the cell. */
export type PythonResult =
  | {
    kind: 'object'
    /** The text Excel shows in the cell, e.g. `DataFrame` or `Image`. */
    display: string
    /** The Python class, e.g. `<class 'pandas.core.frame.DataFrame'>`, and its short name. */
    type: string
    typeName: string
    /** The object's `str()` as saved. */
    text: string
    /** The card's table preview, row by row, index and header cells included. */
    preview?: RichArray
    /** The card's picture, for a plot. */
    image?: RichImage
  }
  | { kind: 'image'; image: RichImage }

export interface PythonInfo {
  /** The part that holds the code, e.g. `xl/python.xml`. */
  part: string
  /** The part's uncompressed size as the package declares it (0 when it declares none). */
  bytes: number
  /** The code was not read: the part is missing, over `PYTHON_PART_MAX_BYTES`, or not a Python part. */
  unread?: 'missing' | 'too-large' | 'invalid'
  /** The Python environment's id, a GUID, when the file names one. */
  environmentId?: string
  /** The workbook's start-up code, when the file carries any. */
  initialization?: { code: string; userModified: boolean }
  /** Each script's code as stored, by index. Cell references stay encoded as `%Px%`. */
  scripts: string[]
  /** The Python cells in calculation order (sheets in tab order, then row by row), up to `PYTHON_CELLS_MAX`. */
  cells: PythonCell[]
  /** How many Python cells the workbook has. */
  cellCount: number
}

// Excel always writes the whole prefix. A bare `PY(` is some other function of that name, not Python.
const PY_CALL = /^=?\s*_xlfn\._xlws\.PY\s*\(/i

/** Splits a call's argument text on its top-level commas. Quoted sheet names, strings, brackets and nested calls stay whole. */
function splitArguments(text: string): string[] | undefined {
  const out: string[] = []
  let depth = 0, square = 0, start = 0
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '"' || ch === "'") {
      // A doubled quote inside a quoted run is an escaped quote.
      for (i++; i < text.length; i++) {
        if (text[i] !== ch) continue
        if (text[i + 1] === ch) { i++; continue }
        break
      }
      if (i >= text.length) return undefined
    } else if (ch === '[') square++
    else if (ch === ']') { if (square > 0) square-- }
    else if (square > 0) continue
    else if (ch === '(') depth++
    else if (ch === ')') { if (--depth < 0) return undefined }
    else if (ch === ',' && depth === 0) { out.push(text.slice(start, i).trim()); start = i + 1 }
  }
  if (depth !== 0) return undefined
  out.push(text.slice(start).trim())
  return out
}

/** Reads a Python cell's formula. Undefined when the formula is not exactly one well-formed `PY(script, 0|1, …)` call. */
export function parsePythonFormula(formula: string): { script: number; returns: 'value' | 'object'; args: string[] } | undefined {
  const open = PY_CALL.exec(formula)
  if (!open) return undefined
  const body = formula.slice(open[0].length).trimEnd()
  if (!body.endsWith(')')) return undefined
  const parts = splitArguments(body.slice(0, -1))
  if (!parts || parts.length < 2) return undefined
  if (!/^\d{1,9}$/.test(parts[0]) || (parts[1] !== '0' && parts[1] !== '1')) return undefined
  return { script: Number(parts[0]), returns: parts[1] === '1' ? 'object' : 'value', args: parts.slice(2) }
}

const isValue = (v: unknown): v is RichValue => typeof v === 'object' && v !== null && 'fields' in v
const isArray = (v: unknown): v is RichArray => typeof v === 'object' && v !== null && 'values' in v
const isImage = (v: unknown): v is RichImage => typeof v === 'object' && v !== null && 'part' in v
const text = (v: unknown): string => typeof v === 'string' ? v : ''

/** Reads a Python cell's saved rich value. Undefined for anything that is not a Python object or a local picture. */
export function pythonResult(value: RichValue | undefined): PythonResult | undefined {
  if (!value) return undefined
  if (value.type === '_localImage') return isImage(value.fields.image) ? { kind: 'image', image: value.fields.image } : undefined
  if (value.type !== '_python') return undefined
  const typeName = text(value.fields.Python_typeName)
  const card = isValue(value.fields.preview) ? value.fields.preview : undefined
  const table = card && isValue(card.fields.arrayPreview) ? card.fields.arrayPreview.fields.array : undefined
  const picture = card && isValue(card.fields.image) ? card.fields.image.fields.image : undefined
  return {
    kind: 'object', display: text(card?.fields._DisplayString) || typeName, type: text(value.fields.Python_type), typeName, text: text(value.fields.Python_str),
    ...(isArray(table) ? { preview: table } : {}), ...(isImage(picture) ? { image: picture } : {}),
  }
}

function sniff(b: Uint8Array): RichImage['mime'] | undefined {
  if (b.length > 8 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return 'image/png'
  if (b.length > 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'image/jpeg'
  if (b.length > 6 && b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x38) return 'image/gif'
  return undefined
}

function pythonRoot(node: XmlNode | undefined): XmlNode | undefined {
  // parseXml returns the document element itself; its name and namespace are kept as root evidence.
  const root = node && xmlRoot(node)
  return root && !root.collision && root.name.split(':').at(-1) === 'python' && root.uri === PYTHON_NAMESPACE ? node : undefined
}

function codeOf(node: XmlNode | undefined): string {
  const code = getChildren(node, 'code')[0]
  return code === undefined ? '' : decodeXlsxString(textOf(code))
}

/** The Python cells that reached the load without a saved result. Taken before formulas are evaluated. */
export function unsavedPythonCells(sheets: readonly XlsxSheet[]): Set<XlsxCell> {
  const out = new Set<XlsxCell>()
  for (const sheet of sheets) for (const row of sheet.rows) for (const cell of row.cells) {
    if (cell.formula !== undefined && cell.hasCachedValue !== true && PY_CALL.test(cell.formula) && parsePythonFormula(cell.formula)) out.add(cell)
  }
  return out
}

/** What the Python reader needs of a package. */
export type PythonPackage = Pick<OfficePackage, 'has' | 'declaredSize' | 'boundedText'> & Partial<Pick<OfficePackage, 'bytes'>>

/** A loaded picture that sits inside a cell, with the cell it belongs to. `readPython` fills a list of these when given one. */
export interface PythonCellPicture { sheet: XlsxSheet; cell: XlsxCell; part: string; data: Uint8Array; mime: string; /** What the cell held before it was emptied for the picture. */ fallback: Pick<XlsxCell, 'value' | 'valueIsError'> }

/**
 * Reports the workbook's Python cells, or undefined when it has none: no
 * Python relationship and no `PY` formula. `pythonPath` is the part the
 * workbook's Python relationship names, when there is one. `unsaved` is
 * `unsavedPythonCells` from before the formulas were evaluated: the formula
 * engine cannot compute `PY`, so such a cell is left empty instead of showing
 * the engine's `#NAME?`. `openRich` opens the workbook's rich values from
 * `metadataPath` and the workbook's relationships, and is called only when a
 * Python cell has one.
 */
export async function readPython(pkg: PythonPackage, pythonPath: string | undefined, sheets: readonly XlsxSheet[], unsaved: ReadonlySet<XlsxCell> = new Set(), openRich?: (pkg: PythonPackage, metadataPath: string | undefined, rels: ReadonlyMap<string, string>) => Promise<RichValues | undefined>, metadataPath?: string, rels: ReadonlyMap<string, string> = new Map(), pictures?: PythonCellPicture[]): Promise<PythonInfo | undefined> {
  const cells: PythonCell[] = []
  const rich: Array<[PythonCell, XlsxCell, XlsxSheet]> = []
  let cellCount = 0
  for (const sheet of sheets) for (const row of sheet.rows) for (const cell of row.cells) {
    if (cell.formula === undefined || !PY_CALL.test(cell.formula)) continue
    const call = parsePythonFormula(cell.formula)
    if (!call) continue
    cellCount++
    const saved = !unsaved.has(cell) && cell.hasCachedValue === true
    // An empty text, kept as the cell's cache: a later recalculation keeps a cached value for a formula it cannot
    // compute, and would write `#NAME?` over a cell left with none.
    if (unsaved.has(cell)) { cell.value = ''; cell.hasCachedValue = true; cell.valueIsError = false }
    // The limit is on the list only. A cell past it still shows its saved object or picture.
    const entry: PythonCell = { sheet: sheet.name, ref: cell.ref, ...call, hasSavedResult: saved }
    if (cells.length < PYTHON_CELLS_MAX) cells.push(entry)
    if (saved && cell.valueMeta !== undefined) rich.push([entry, cell, sheet])
  }
  if (pythonPath === undefined && cellCount === 0) return undefined
  const info: PythonInfo = { part: pythonPath ?? '', bytes: (pythonPath !== undefined && pkg.declaredSize(pythonPath)) || 0, scripts: [], cells, cellCount }
  if (pythonPath === undefined || !pkg.has(pythonPath)) info.unread = 'missing'
  else if (info.bytes > PYTHON_PART_MAX_BYTES) info.unread = 'too-large'
  else {
    let root: XmlNode | undefined
    // Bounded by what the part really inflates to, not by the size it declares.
    let tooLarge = false
    try { const text = await pkg.boundedText(pythonPath, PYTHON_PART_MAX_BYTES); root = text === undefined ? undefined : pythonRoot(parseXml(text)) }
    catch (error) { root = undefined; tooLarge = error instanceof PackageError && error.code === 'resource-limit' }
    if (!root) info.unread = tooLarge ? 'too-large' : 'invalid'
    else {
      const environment = getChild(root, 'environmentDefinition')
      const id = attrs(environment).id
      if (id) info.environmentId = id
      const initialization = getChild(environment, 'initialization')
      if (initialization) info.initialization = { code: codeOf(initialization), userModified: ['1', 'true'].includes(attrs(initialization).userModified ?? '') }
      info.scripts = getChildren(getChild(root, 'pythonScripts'), 'pythonScript').map(codeOf)
    }
  }
  if (!info.unread) for (const cell of cells) if (cell.script >= info.scripts.length) cell.missingScript = true
  // A Python object or a picture is saved as a rich value behind the cell's `vm`; the cell's own value is only a
  // fallback error. The cell shows what Excel shows: the object's display text, or nothing under a picture.
  let loaded = 0
  const parts = new Map<string, { bytes: Uint8Array; mime: NonNullable<RichImage['mime']> } | undefined>()
  const values = rich.length && openRich ? await openRich(pkg, metadataPath, rels).catch(() => undefined) : undefined
  if (values) for (const [entry, cell, sheet] of rich) {
    const result = pythonResult(values.forCell(cell.valueMeta!))
    if (!result) continue
    entry.result = result
    // An object shows its display text. A picture's cell keeps its saved fallback until the picture is loaded.
    if (result.kind === 'object') { cell.value = result.display; cell.valueIsError = false }
    // The picture's bytes, for the code panel: sniffed, never trusted by name, and bounded one by one and in all.
    const image = result.image
    if (!image || !pkg.bytes) continue
    // A part that several cells show is read and counted once.
    let part = parts.get(image.part)
    if (!part && !parts.has(image.part)) {
      const size = pkg.declaredSize(image.part) ?? 0
      if (size > 0 && size <= PYTHON_IMAGE_MAX_BYTES && loaded + size <= PYTHON_IMAGES_MAX_BYTES) {
        const read = await pkg.bytes(image.part, PYTHON_IMAGE_MAX_BYTES).catch(() => undefined)
        const kind = read && sniff(read)
        if (read && kind && loaded + read.length <= PYTHON_IMAGES_MAX_BYTES) { part = { bytes: read, mime: kind }; loaded += read.length }
      }
      parts.set(image.part, part)
    }
    const bytes = part?.bytes, mime = part?.mime
    if (bytes && mime) { image.data = bytes; image.mime = mime; if (result.kind === 'image' && pictures && pictures.length < PYTHON_CELL_PICTURES_MAX) { const fallback = { value: cell.value, valueIsError: cell.valueIsError }; cell.value = ''; cell.valueIsError = false; pictures.push({ sheet, cell, part: image.part, data: bytes, mime, fallback }) } }
  }
  return info
}
