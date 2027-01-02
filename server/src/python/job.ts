/**
 * One Python run of one workbook, from its bytes to a patch.
 *
 * The run works on its own copy of the workbook, read the way a viewer with
 * this content policy would see it, and changes nothing that is being served.
 * What comes out is a patch: the fresh result of each cell, in the order they
 * were placed. Putting the same patch on the same workbook gives the same
 * sheet every time, so a render worker that opens the document later, or
 * opens it again after a restart, shows the run's results without running
 * anything.
 *
 * The patch holds values that came out of a sandbox. They were decoded
 * strictly on the way in, and the patch has its own size limit, so a run
 * cannot fill the server's memory through it.
 */
import { OfficePackage } from '../../../src/core/zip'
import { parseXlsx } from '../../../src/xlsx/parse'
import { placePythonResult, type PythonPlacement } from '../../../src/xlsx/pythonPlace'
import type { PythonPlanRefusal, PythonRunMode } from '../../../src/xlsx/pythonPlan'
import type { XlsxDocument, XlsxSheet } from '../../../src/xlsx/types'
import { cellSourceRow } from '../../../src/xlsx/view/sheetCells'
import { buildSheetGeometry } from '../../../src/xlsx/view/viewport'
import { projectPackage } from '../policy'
import { baseCoverage } from '../sheet/coverage'
import { holdsContent } from '../sheet/snapshot'
import { connectRunner, type RunnerConnection } from './client'
import { runWorkbookPython, type InputLimits, type WorkbookPythonReport } from './execute'
import type { RunLimits } from './run'

/** All the values one run may leave in a workbook, measured roughly as they would travel. */
export const PATCH_MAX_BYTES = 64 * 1024 * 1024

export interface PythonPatchEntry { sheet: number; ref: string; result: PythonPlacement }
export interface PythonPatch {
  entries: PythonPatchEntry[]
  /** Sheets, by index, with a cell this patch changes: the Python cells, their spills, and formulas that read them. */
  sheets: number[]
}

/** What the audit entry and the notice are made from. It holds no script text and no cell value. */
export interface PythonJobReport {
  mode: PythonRunMode
  /** The sandbox that ran the code, as the runner service named it. Absent when none was reached. */
  sandbox?: { kind: string; version: string; image: string; unsafe: boolean }
  /** Python cells in the workbook. */
  cells: number
  /** Cells the sandbox answered for. */
  ran: number
  /** Cells that show a fresh result. */
  replaced: number
  /** Of those, cells that show an error. */
  failed: number
  /** Cells that ran and keep what the file saved (a picture or an object). */
  kept: number
  /** Cells whose fresh result is not what the file had saved. */
  differing: number
  ms: number
  /** Why the run stopped before its last cell, when it did. */
  ended?: string
}

export type PythonJobResult = { patch: PythonPatch; report: PythonJobReport } | { refused: PythonPlanRefusal | 'not-a-workbook' }

function weigh(result: PythonPlacement): number {
  const one = (value: unknown) => typeof value === 'string' ? value.length * 2 + 16 : 16
  if (result.type === 'grid') { let n = 64; for (const line of result.values) for (const value of line) n += one(value); return n }
  return 64 + (result.type === 'scalar' ? one(result.value) : 16)
}

const shownAt = (doc: XlsxDocument, sheet: number, ref: string) => {
  for (const row of doc.sheets[sheet]?.rows ?? []) for (const cell of row.cells) if (cell.ref === ref) return `${cell.valueIsError === true}|${typeof cell.value}|${String(cell.value)}|${cell.arrayRef ?? ''}`
  return ''
}

/**
 * The cells of a sheet a `visible-only` viewer is given by no other answer: those under a drawing, which the sheet
 * snapshot blanks (`blankCovered`). A script run for that viewer must not read them either, or a fresh result would
 * show what the blanking withholds. `'unknown'` when the sheet's coverage cannot be worked out.
 */
export function withheldCells(sheet: XlsxSheet): ReadonlySet<number> | 'unknown' {
  const coverage = baseCoverage(sheet, buildSheetGeometry(sheet))
  if (coverage.kind !== 'known') return 'unknown'
  const cells = new Set<number>()
  if (coverage.count === 0) return cells
  for (const row of sheet.rows) for (const cell of row.cells) if (holdsContent(cell) && coverage.covered(cellSourceRow(row, cell), cell.col)) cells.add(cell.row * 16_384 + cell.col)
  return cells
}

export async function runPythonJob(
  bytes: Uint8Array,
  contentPolicy: 'visible-only' | 'full',
  mode: PythonRunMode,
  runner: string | (() => Promise<RunnerConnection>),
  options: { region?: string; limits?: RunLimits; input?: InputLimits; patchMaxBytes?: number } = {},
): Promise<PythonJobResult> {
  let doc: XlsxDocument
  try {
    const projected = await projectPackage(await OfficePackage.load(bytes), 'xlsx', contentPolicy)
    doc = await parseXlsx(projected.pkg, options.region ? { region: options.region } : {})
  } catch { return { refused: 'not-a-workbook' } }
  const entries: PythonPatchEntry[] = [], touched = new Set<number>()
  let budget = options.patchMaxBytes ?? PATCH_MAX_BYTES, differing = 0, over = false
  const connect = typeof runner === 'string' ? () => connectRunner(runner) : runner
  const sheetIndex = new Map(doc.sheets.map((sheet, i) => [sheet.name.toLowerCase(), i]))
  const out = await runWorkbookPython(doc, mode, connect, {
    ...(options.limits ? { limits: options.limits } : {}), ...(options.input ? { input: options.input } : {}),
    ...(contentPolicy === 'visible-only' ? { withheld: withheldCells } : {}),
    record(step, result) {
      const sheet = sheetIndex.get(step.sheet.toLowerCase())
      if (sheet === undefined) return false
      budget -= weigh(result)
      if (budget < 0) { over = true; return false }
      entries.push({ sheet, ref: step.ref, result })
      return true
    },
    placed(step, before, recomputedSheets) {
      const sheet = sheetIndex.get(step.sheet.toLowerCase())!
      touched.add(sheet)
      for (const index of recomputedSheets) touched.add(index)
      if (before !== shownAt(doc, sheet, step.ref)) differing++
    },
    shown: (step) => shownAt(doc, sheetIndex.get(step.sheet.toLowerCase()) ?? -1, step.ref),
  })
  if ('refused' in out) return out
  const report: PythonJobReport = {
    mode, cells: out.steps.length, ran: out.steps.filter(step => step.kind === 'result').length,
    replaced: out.replaced, failed: out.failed, kept: out.kept, differing, ms: out.ms,
    ...(out.probe ? { sandbox: { ...out.probe } } : {}),
    ...(over ? { ended: 'results-too-large' } : out.ended ? { ended: out.ended.why } : {}),
  }
  return { patch: { entries, sheets: [...touched].sort((a, b) => a - b) }, report }
}

/** Puts a run's results on a workbook read with its formulas evaluated. Entries that no longer name a Python cell change nothing. */
export function applyPythonPatch(doc: XlsxDocument, patch: PythonPatch): void {
  for (const entry of patch.entries) placePythonResult(doc, entry.sheet, entry.ref, entry.result)
}

export type { WorkbookPythonReport }
