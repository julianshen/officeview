/**
 * Compares a desktop Excel VBA capture (scripts/test-vba-excel.ts) with an OfficeView recording of the same inputs.
 *
 *   bun scripts/vba-excel-compare.ts viewer-300.json excel.jsonl [--json report.json]
 *
 * A written cell is one the confirmed action changes in OfficeView. A dependent is a saved formula that OfficeView
 * leaves at its saved value and Excel recalculates; those are reported apart and do not decide an input's outcome.
 */
import { readFileSync, writeFileSync } from 'node:fs'
import { BUSINESS_CASES } from '../tests/helpers/vba-business-cases'
import { VBA_CASES } from '../tests/helpers/vba-cases'
import { functionCells } from './vba-excel-project'
import type { Capture, Cell } from './vba-excel-run'

type Value = number | string | boolean | null
type Viewer = { cases: { id: string; data: Record<string, string>; lines?: Record<string, string>; sheets: { name: string; values: Record<string, Value> }[] }[] }
const [viewerPath, excelPath] = process.argv.slice(2)
const viewer = JSON.parse(readFileSync(viewerPath, 'utf8')) as Viewer
const captures = readFileSync(excelPath, 'utf8').split('\n').filter(Boolean).map(l => JSON.parse(l) as Capture | { id: string; failed: string })
const cases = new Map([...VBA_CASES, ...BUSINESS_CASES].map(c => [c.id, c]))
const seen = new Map(viewer.cases.map(c => [c.id, c]))
const ids = new Set<string>()
for (const { id } of captures) {
  if (!cases.has(id)) throw Error('The capture has an input the benchmark does not: ' + id)
  if (ids.has(id)) throw Error('The capture has an input twice: ' + id)
  ids.add(id)
}

type Diff = { sheet: string; address: string; role: 'written' | 'dependent' | 'other'; value: boolean; display: boolean; officeview: [Value, string] | null; excel: [Value, string] | null }
const rows = captures.map(capture => {
  const item = cases.get(capture.id)!, track = 'button' in item.target ? 'button' : 'function'
  if ('failed' in capture) return { id: item.id, workflow: item.workflow, track, outcome: 'excel-failed' as const, note: capture.failed, diffs: [] as Diff[] }
  const view = seen.get(item.id)!
  const diffs: Diff[] = []
  let ran = false
  for (const [index, sheet] of view.sheets.entries()) {
    const shown = index ? view.lines! : view.data
    const excel: Record<string, Cell> = capture.after[sheet.name] ?? {}, before = capture.before[sheet.name] ?? {}
    const part = index ? item.lines! : item
    const written = new Set(index ? item.lines!.outputs : Object.keys(item.changes))
    for (const address of new Set([...Object.keys(sheet.values), ...Object.keys(excel)])) {
      const ours = address in sheet.values ? [sheet.values[address], shown[address]] as [Value, string] : null
      const cell = excel[address]
      const theirs = cell && cell.kind !== 'blank' ? [cell.value, cell.text] as [Value, string] : null
      // An empty first reading proves nothing about what the action changed.
      if (written.has(address) && Object.keys(before).length && JSON.stringify(before[address]) !== JSON.stringify(cell)) ran = true
      const value = !Object.is(ours?.[0] ?? null, theirs?.[0] ?? null), display = (ours?.[1] ?? '') !== (theirs?.[1] ?? '')
      if (!value && !display) continue
      // A dependent is still a formula in Excel. A formula that Excel's VBA replaced with a constant decides the input.
      const role = written.has(address) ? 'written' : address in part.formulas && cell?.formula ? 'dependent' : 'other'
      diffs.push({ sheet: sheet.name, address, role, value, display, officeview: ours, excel: theirs })
    }
  }
  const decisive = diffs.filter(d => d.role !== 'dependent')
  // A function's cell held a constant and now holds a formula with another result; a button changed a written cell.
  const evidence = track === 'function'
    ? functionCells(item).every(([cell]) => {
      const after = capture.after.Data[cell], saved = capture.before.Data[cell]
      return after?.formula && after.kind !== 'error' && saved !== undefined && (after.kind !== saved.kind || !Object.is(after.value, saved.value))
    })
    : ran
  const outcome = !evidence ? 'excel-failed' : decisive.some(d => d.value) ? 'value-differs' : decisive.length ? 'display-differs' : 'match'
  return { id: item.id, workflow: item.workflow, track, outcome: outcome as 'match' | 'value-differs' | 'display-differs' | 'excel-failed', note: evidence ? undefined : 'no sign that Excel ran the VBA', strict: evidence && !diffs.length, executed: evidence, diffs }
})

// A workflow counts only when every one of its inputs was captured. A value difference already decides it.
const rank = { 'value-differs': 3, 'excel-failed': 2, 'display-differs': 1, match: 0 }
const outcomes = new Map(rows.map(r => [r.id, r.outcome]))
const workflows = new Map<string, { track: string; outcome: keyof typeof rank | 'missing' }>()
for (const item of cases.values()) {
  const w = workflows.get(item.workflow) ?? { track: 'button' in item.target ? 'button' : 'function', outcome: 'match' as const }
  const outcome = outcomes.get(item.id) ?? 'missing'
  if (w.outcome !== 'value-differs' && (outcome === 'missing' || outcome === 'value-differs' || (w.outcome !== 'missing' && rank[outcome] > rank[w.outcome])))
    w.outcome = outcome
  workflows.set(item.workflow, w)
}
const tally = (items: { track: string; outcome: string }[]) => {
  const t: Record<string, Record<string, number>> = {}
  for (const { track, outcome } of items) { t[track] ??= {}; t[track][outcome] = (t[track][outcome] ?? 0) + 1 }
  return t
}
const report = {
  inputs: tally(rows), workflows: tally([...workflows.values()]),
  missing: [...cases.keys()].filter(id => !ids.has(id)).length,
  strict: rows.filter(r => 'strict' in r && r.strict).length,
  notExecuted: rows.filter(r => 'executed' in r && !r.executed).map(r => r.id),
  dependents: rows.reduce((n, r) => n + r.diffs.filter(d => d.role === 'dependent').length, 0),
  differing: rows.filter(r => r.outcome !== 'match'),
}
const json = process.argv.indexOf('--json')
if (json > 0) writeFileSync(process.argv[json + 1], JSON.stringify({ ...report, rows }, null, 1))
console.log(JSON.stringify(report, null, 1))
