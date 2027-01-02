/**
 * The run plan for a workbook's Python cells: what a runner would be asked to
 * execute, and in which order. Building it runs nothing. It is a pure function
 * of the parsed workbook, so it is built after the content policy has removed
 * what the viewer may not see: a reference to a sheet that is no longer there
 * stays in the plan as unavailable, and is never resolved some other way.
 *
 * Excel runs one program per workbook: the start-up code, then every Python
 * cell in calculation order (sheets in tab order, then row by row), all in one
 * session. So a plan is all of the cells or none: a cell cannot be run alone,
 * because later cells use what earlier ones define.
 */
import type { XlsxCell, XlsxDocument, XlsxSheet } from './types'

/** What a step reads through `xl()`. Entry `i` of a step's inputs is the script's `%P{i+2}%`. */
export type PythonPlanInput =
  /** A cell or a rectangle of cells on a sheet of this workbook. Rows and columns are 0-based and inclusive. */
  | { kind: 'range'; text: string; sheet: string; top: number; left: number; bottom: number; right: number }
  /** A name that is not a cell reference: a table, a defined name or a connection. The plan does not resolve it. */
  | { kind: 'name'; text: string }
  /** A reference the plan will not hand to a runner. The script gets an error when it reads it. */
  | { kind: 'unavailable'; text: string; why: 'missing-sheet' | 'external' | 'unsupported' }

export interface PythonPlanStep {
  /** The step's position in the run, from 0. */
  id: number
  sheet: string
  ref: string
  /** The script as stored. Cell references stay encoded as `%Px%`. */
  code: string
  returns: 'value' | 'object'
  inputs: PythonPlanInput[]
  /** The cell shows the fresh result. False: the step still runs, for the session's state, and the cell keeps what the file saved. */
  replace: boolean
}

export interface PythonPlan {
  /** The workbook's start-up code, empty when the file carries none. */
  initialization: string
  steps: PythonPlanStep[]
  /** False when no step's result would be shown: the run is skipped, and no sandbox starts. */
  run: boolean
}

/**
 * Why a workbook has no plan. `too-many-cells`: the workbook has more Python
 * cells than the reader lists, and a part of the program cannot stand for the
 * whole. `missing-script`: a cell names a script the part does not hold.
 */
export type PythonPlanRefusal = 'no-python' | 'code-unread' | 'too-many-cells' | 'missing-script'

/** `missing`: a fresh result replaces only a cell with no usable saved one. `always`: every Python cell shows its fresh result. */
export type PythonRunMode = 'missing' | 'always'

/** Saved values that say Excel's own run never finished: the cell has no result to keep. */
const UNFINISHED = new Set(['#BUSY!', '#CONNECT!', '#BLOCKED!'])

const MAX_ROW = 1_048_576, MAX_COL = 16_384

function column(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n
}

const CELL = /^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$/

function cellAt(text: string): [row: number, col: number] | undefined {
  const m = CELL.exec(text)
  if (!m) return undefined
  const col = column(m[1]), row = Number(m[2])
  if (row < 1 || row > MAX_ROW || col < 1 || col > MAX_COL) return undefined
  return [row - 1, col - 1]
}

/** Splits `Sheet1!A1` or `'It''s'!A1` into the sheet's name and the rest. No sheet part: `sheet` is undefined. */
function splitSheet(text: string): { sheet?: string; rest: string } | undefined {
  if (text.startsWith("'")) {
    let name = ''
    for (let i = 1; i < text.length; i++) {
      if (text[i] !== "'") { name += text[i]; continue }
      if (text[i + 1] === "'") { name += "'"; i++; continue }
      return text[i + 1] === '!' ? { sheet: name, rest: text.slice(i + 2) } : undefined
    }
    return undefined
  }
  const bang = text.indexOf('!')
  return bang === -1 ? { rest: text } : { sheet: text.slice(0, bang), rest: text.slice(bang + 1) }
}

/** Reads one `PY` argument as written in the formula of a cell on `home`. */
export function pythonPlanInput(text: string, home: string, sheets: ReadonlyMap<string, XlsxSheet>): PythonPlanInput {
  const split = splitSheet(text)
  if (!split) return { kind: 'unavailable', text, why: 'unsupported' }
  // `[1]Sheet1!A1` and `'[Book.xlsx]Sheet1'!A1` point into another workbook.
  if (split.sheet?.includes('[') || text.startsWith('[')) return { kind: 'unavailable', text, why: 'external' }
  const [first, second, ...more] = split.rest.split(':')
  const a = cellAt(first), b = second === undefined ? a : cellAt(second)
  if (!a || !b || more.length) {
    // Not a cell or a rectangle. With a sheet part it is a form the plan does not read yet (whole rows or columns, a
    // spill reference); without one it is a name for the runner's host to resolve.
    const plainName = split.sheet === undefined && /^[A-Za-z_\\][A-Za-z0-9_.\\]*(\[[^\]]*\])?$/.test(split.rest)
    return plainName ? { kind: 'name', text } : { kind: 'unavailable', text, why: 'unsupported' }
  }
  const name = split.sheet ?? home
  // Sheet names compare without case, as in Excel.
  const sheet = sheets.get(name.toLowerCase())
  if (!sheet) return { kind: 'unavailable', text, why: 'missing-sheet' }
  return { kind: 'range', text, sheet: sheet.name, top: Math.min(a[0], b[0]), left: Math.min(a[1], b[1]), bottom: Math.max(a[0], b[0]), right: Math.max(a[1], b[1]) }
}

/** Finds cells by reference, reading each sheet once however many Python cells it holds. */
function cellFinder(): (sheet: XlsxSheet | undefined, ref: string) => XlsxCell | undefined {
  const indexes = new Map<XlsxSheet, Map<string, XlsxCell>>()
  return (sheet, ref) => {
    if (!sheet) return undefined
    let index = indexes.get(sheet)
    if (!index) {
      index = new Map()
      // The first cell with a reference wins, as a scan from the top would find it.
      for (const row of sheet.rows) for (const cell of row.cells) if (!index.has(cell.ref)) index.set(cell.ref, cell)
      indexes.set(sheet, index)
    }
    return index.get(ref)
  }
}

/** Builds the run plan of a parsed workbook, or says why it has none. Nothing is executed. */
export function pythonRunPlan(doc: Pick<XlsxDocument, 'sheets' | 'python'>, mode: PythonRunMode = 'missing'): { plan: PythonPlan } | { refused: PythonPlanRefusal } {
  const python = doc.python
  if (!python || python.cellCount === 0) return { refused: 'no-python' }
  if (python.unread) return { refused: 'code-unread' }
  if (python.cellCount > python.cells.length) return { refused: 'too-many-cells' }
  if (python.cells.some(cell => cell.missingScript || cell.script >= python.scripts.length)) return { refused: 'missing-script' }
  const sheets = new Map(doc.sheets.map(sheet => [sheet.name.toLowerCase(), sheet]))
  const cellOf = cellFinder()
  const steps = python.cells.map((cell, id): PythonPlanStep => {
    const saved = cellOf(sheets.get(cell.sheet.toLowerCase()), cell.ref)
    const unfinished = saved?.valueIsError === true && typeof saved.value === 'string' && UNFINISHED.has(saved.value)
    return {
      id, sheet: cell.sheet, ref: cell.ref, code: python.scripts[cell.script], returns: cell.returns,
      inputs: cell.args.map(text => pythonPlanInput(text, cell.sheet, sheets)),
      replace: mode === 'always' || !cell.hasSavedResult || unfinished,
    }
  })
  return { plan: { initialization: python.initialization?.code ?? '', steps, run: steps.some(step => step.replace) } }
}
