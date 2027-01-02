/**
 * Runs a workbook's Python cells (sandbox design, "Run protocol"): one
 * connection to the runner service, one sandbox, and the plan's steps in
 * order. This file decides what each script may read, and collects what
 * comes back. It changes nothing in the workbook: the caller places the
 * results.
 *
 * Every value a script reads through `xl()` is read here, from the parsed
 * workbook the viewer is allowed to see, before the step is sent. The sandbox
 * never asks for anything, so a script cannot reach a cell the plan did not
 * name, and a sheet the content policy removed is simply not there.
 *
 * A result replaces what a later step reads from the same cells, as it would
 * in Excel, where each Python cell sees the results above it.
 */
import type { XlsxCell, XlsxDocument, XlsxSheet } from '../../../src/xlsx/types'
import { parseRef } from '../../../src/xlsx/parse'
import { placePythonResult, type PythonPlacement } from '../../../src/xlsx/pythonPlace'
import { pythonRunPlan, type PythonPlan, type PythonPlanInput, type PythonPlanRefusal, type PythonPlanStep, type PythonRunMode } from '../../../src/xlsx/pythonPlan'
import type { RunnerConnection, RunnerRefusal } from './client'
import { CELL_ERRORS, FRAME_MAX_BYTES, type CellError, type Scalar, type StepArg, type StepResult } from './protocol'
import { PythonRun, RUN_LIMITS, type RunEnd, type RunLimits } from './run'
import type { Probe } from './runner'

/** What one run may send into its sandbox, over all of its steps. */
export interface InputLimits { cells: number; bytes: number }
export const INPUT_LIMITS: InputLimits = { cells: 2_000_000, bytes: 10 * 1024 * 1024 }

export type StepOutcome =
  /** The sandbox answered, with a value or with the script's own error. */
  | { kind: 'result'; type: StepResult['type']; ms: number
      /** The value itself: only when nothing took it as it came (no `place`). A run that places its results keeps
       * none of them here, so what it holds does not grow with every picture and grid the workbook returns. */
      result?: StepResult }
  /** The run ended at this step or before it reached it: the cell keeps what the file saved. */
  | { kind: 'not-run' }

export interface PythonRunReport {
  /** What ran the code. Absent when no sandbox was reached. */
  probe?: Probe
  /** One entry per step of the plan, in order. */
  steps: StepOutcome[]
  /** Why the run stopped early, when it did. */
  ended?: { why: RunEnd | RunnerRefusal; detail: string }
  ms: number
}

type SheetIndex = Map<number, XlsxCell>
const at = (row: number, col: number) => row * 16_384 + col

function scalarOf(cell: XlsxCell | undefined): Scalar {
  if (!cell || cell.value === null || cell.value === undefined) return null
  if (cell.valueIsError === true) {
    const text = String(cell.value)
    return { error: (CELL_ERRORS as readonly string[]).includes(text) ? text as CellError : '#VALUE!' }
  }
  if (typeof cell.value === 'number') return Number.isFinite(cell.value) ? cell.value : { error: '#NUM!' }
  return cell.value
}

/**
 * The size of a value on the wire, never less than what it takes there: a run is held to its input budget by it, and
 * a step to the size of one frame.
 */
function weight(value: Scalar): number {
  if (value === null) return 5
  if (typeof value === 'string') return Buffer.byteLength(JSON.stringify(value)) + 1
  if (typeof value === 'object') return 28
  if (typeof value === 'boolean') return 6
  return 26
}

/** Room left in a step's frame for everything that is not a value an argument carries. */
const FRAME_SLACK_BYTES = 64 * 1024

export async function runPythonPlan(
  doc: Pick<XlsxDocument, 'sheets'> & { date1904?: boolean },
  plan: PythonPlan,
  connect: () => Promise<RunnerConnection>,
  options: {
    limits?: RunLimits; input?: InputLimits; clock?: { now(): number }
    /**
     * Puts a step's result in the workbook, and answers with the sheets (by index) that gained or lost cells. With
     * it, later steps read the workbook as it then stands, recalculated formulas included. Without it, they read the
     * saved cells with the fresh results laid over them.
     */
    place?: (step: PythonPlanStep, result: StepResult) => readonly number[]
    /**
     * The cells of a sheet that this viewer may not read although they are in the workbook (the `visible-only`
     * policy: cells under a drawing, whose values no other answer gives), as `row * 16384 + col`, or `'unknown'`
     * when that cannot be told for the sheet. A read that takes in such a cell, or any read of an `'unknown'` sheet,
     * is an error in the script: it never gets the value, and never a blank in its place. Asked again for a sheet
     * after a result changed its shape.
     */
    withheld?: (sheet: XlsxSheet) => ReadonlySet<number> | 'unknown'
    /** Handed a function that ends the run after the current step. */
    stop?: (end: () => void) => void
  } = {},
): Promise<PythonRunReport> {
  const clock = options.clock ?? Date, started = clock.now()
  const input = options.input ?? INPUT_LIMITS
  const steps: StepOutcome[] = plan.steps.map(() => ({ kind: 'not-run' }))
  const report = (extra: Partial<PythonRunReport>): PythonRunReport => ({ steps, ms: clock.now() - started, ...extra })
  if (!plan.run || plan.steps.length === 0) return report({})

  const link = await connect()
  if ('refused' in link) return report({ ended: { why: link.refused, detail: 'the runner service did not start a sandbox' } })

  const sheets = new Map<string, XlsxSheet>(doc.sheets.map(sheet => [sheet.name.toLowerCase(), sheet]))
  const indexes = new Map<XlsxSheet, SheetIndex>()
  const indexOf = (sheet: XlsxSheet): SheetIndex => {
    let index = indexes.get(sheet)
    if (!index) {
      index = new Map()
      for (const row of sheet.rows) for (const cell of row.cells) if (!index.has(at(cell.row, cell.col))) index.set(at(cell.row, cell.col), cell)
      indexes.set(sheet, index)
    }
    return index
  }
  const withheldSets = new Map<XlsxSheet, ReadonlySet<number> | 'unknown'>()
  const withheldOf = (sheet: XlsxSheet) => {
    if (!options.withheld) return undefined
    let cells = withheldSets.get(sheet)
    if (!cells) withheldSets.set(sheet, cells = options.withheld(sheet))
    return cells
  }
  /** Fresh results, by sheet and cell: what a later step reads in place of the saved value. */
  const fresh = new Map<XlsxSheet, Map<number, Scalar>>()
  const place = (sheet: XlsxSheet, row: number, col: number, value: Scalar) => {
    let cells = fresh.get(sheet)
    if (!cells) fresh.set(sheet, cells = new Map())
    cells.set(at(row, col), value)
  }

  let sentCells = 0, sentBytes = 0
  /** What the step being built may still carry: its values travel in one frame, with its code. */
  let stepRoom = 0
  const argOf = (given: PythonPlanInput): StepArg => {
    if (given.kind === 'unavailable') return { unavailable: given.why }
    // Tables, defined names and connections are not resolved yet: the script gets an error for that read.
    if (given.kind === 'name') return { unavailable: 'unresolved-name' }
    const sheet = sheets.get(given.sheet.toLowerCase())
    if (!sheet) return { unavailable: 'missing-sheet' }
    const rows = given.bottom - given.top + 1, cols = given.right - given.left + 1
    const hidden = withheldOf(sheet)
    if (hidden === 'unknown') return { unavailable: 'unsupported' }
    if (rows * cols > input.cells - sentCells) return { unavailable: 'too-large' }
    const index = indexOf(sheet), over = fresh.get(sheet)
    const values: Scalar[][] = []
    let bytes = 2
    for (let r = given.top; r <= given.bottom; r++) {
      bytes += 3
      const line: Scalar[] = []
      for (let c = given.left; c <= given.right; c++) {
        if (hidden?.has(at(r, c))) return { unavailable: 'unsupported' }
        const value = over?.has(at(r, c)) ? over.get(at(r, c))! : scalarOf(index.get(at(r, c)))
        bytes += weight(value)
        line.push(value)
      }
      if (bytes > input.bytes - sentBytes || bytes > stepRoom) return { unavailable: 'too-large' }
      values.push(line)
    }
    sentCells += rows * cols
    sentBytes += bytes
    stepRoom -= bytes
    return { rows, cols, values }
  }

  const run = await PythonRun.open(link.sandbox, { code: plan.initialization, date1904: doc.date1904 === true }, options.limits ?? RUN_LIMITS, clock)
  let stopped = false
  options.stop?.(() => { stopped = true })
  try {
    for (const step of plan.steps) {
      if (run.ended || stopped) break
      const args: Record<string, StepArg> = {}
      stepRoom = FRAME_MAX_BYTES - FRAME_SLACK_BYTES - Buffer.byteLength(JSON.stringify(step.code)) - 64 * step.inputs.length
      step.inputs.forEach((given, i) => { args[String(i + 2)] = argOf(given) })
      const outcome = await run.cell({ id: step.id, returns: step.returns, code: step.code, args })
      if (!('result' in outcome)) break
      steps[step.id] = { kind: 'result', type: outcome.result.type, ms: outcome.ms, ...(options.place ? {} : { result: outcome.result }) }

      if (!step.replace) continue
      if (options.place) {
        for (const index of options.place(step, outcome.result)) { const changed = doc.sheets[index]; if (changed) indexes.delete(changed) }
        // What is withheld follows what is drawn and what is written: a fresh value takes its cell's saved picture
        // away, and text can reach under a shape. So it is worked out again after every result that was placed.
        withheldSets.clear()
        continue
      }
      // What later steps read from this cell, and from the cells a grid spills into.
      const sheet = sheets.get(step.sheet.toLowerCase())
      if (!sheet) continue
      const [row, col] = parseRef(step.ref), cell = { row, col }
      const result = outcome.result
      if (result.type === 'scalar') place(sheet, cell.row, cell.col, result.value)
      else if (result.type === 'grid') result.values.forEach((line, r) => line.forEach((value, c) => place(sheet, cell.row + r, cell.col + c, value)))
      else if (result.type === 'error') place(sheet, cell.row, cell.col, { error: result.error })
      // A picture or an object has no value another script can read through a reference.
      else place(sheet, cell.row, cell.col, { error: '#VALUE!' })
    }
  } finally { run.close() }
  const ended = run.ended && run.ended.detail !== 'the run was closed' ? { why: run.ended.ended, detail: run.ended.detail } : undefined
  return report({ probe: link.probe, ...(ended ? { ended } : {}) })
}

/** How a workbook's Python went, for the notice and the audit entry. No script text and no cell value is in it. */
export interface WorkbookPythonReport extends PythonRunReport {
  /** Cells whose fresh result is now in the workbook. */
  replaced: number
  /** Of those, cells whose script failed, or whose grid had no room: they show an error. */
  failed: number
  /** Cells that ran and returned a picture or an object: they keep what the file saved until those are drawn from a fresh run. */
  kept: number
}

/**
 * Runs the Python cells of a workbook that was read with its formulas evaluated, and puts the results in it. The
 * workbook is changed in place, one cell at a time, so a run that ends early leaves the earlier results and the
 * saved values of the rest.
 */
export async function runWorkbookPython(
  doc: XlsxDocument,
  mode: PythonRunMode,
  connect: () => Promise<RunnerConnection>,
  options: {
    limits?: RunLimits; input?: InputLimits; clock?: { now(): number }
    /** See `runPythonPlan`. */
    withheld?: (sheet: XlsxSheet) => ReadonlySet<number> | 'unknown'
    /** Asked before a result is placed. False: the result is not placed, and the run ends there. */
    record?: (step: PythonPlanStep, result: PythonPlacement) => boolean
    /** What the cell shows, as any text that differs when it differs: read before a result is placed, and handed to `placed`. */
    shown?: (step: PythonPlanStep) => string
    /** Told after a result is placed, with the sheets whose cells the recalculation changed. */
    placed?: (step: PythonPlanStep, before: string, sheets: readonly number[]) => void
  } = {},
): Promise<WorkbookPythonReport | { refused: PythonPlanRefusal }> {
  const planned = pythonRunPlan(doc, mode)
  if ('refused' in planned) return planned
  const sheetIndex = new Map(doc.sheets.map((sheet, i) => [sheet.name.toLowerCase(), i]))
  let replaced = 0, failed = 0, kept = 0
  let stop: (() => void) | undefined, full = false
  const report = await runPythonPlan({ sheets: doc.sheets, date1904: doc.semantics?.dateSystem === '1904' }, planned.plan, connect, {
    ...options,
    stop: (end) => { stop = end },
    place(step, result) {
      if (full) return []
      if (result.type === 'image' || result.type === 'object') { kept++; return [] }
      const index = sheetIndex.get(step.sheet.toLowerCase())
      if (index === undefined) return []
      const placement: PythonPlacement = result.type === 'error' ? { type: 'error', error: result.error } : result.type === 'scalar' ? { type: 'scalar', value: result.value } : { type: 'grid', rows: result.rows, cols: result.cols, values: result.values }
      if (options.record && !options.record(step, placement)) { full = true; stop?.(); return [] }
      const before = options.shown?.(step) ?? ''
      const out = placePythonResult(doc, index, step.ref, placement)
      if (!out.placed) return []
      replaced++
      if (out.blocked || result.type === 'error') failed++
      options.placed?.(step, before, out.changed)
      return out.reshaped
    },
  })
  return { ...report, replaced, failed, kept }
}
