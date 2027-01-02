import { afterEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { pythonRunPlan, type PythonPlan } from '../../src/xlsx/pythonPlan'
import { connectRunner, decodeGreeting } from '../src/python/client'
import { runPythonPlan, runWorkbookPython } from '../src/python/execute'
import { withPythonCells, workbookBytes } from './python-workbook'
import { unfilledShapeOverText, unresolvedAnchor } from './sheet-fixtures'
import { applyPythonPatch, runPythonJob, withheldCells } from '../src/python/job'
import { encodeFrame } from '../src/python/protocol'
import { serve, sharedKernelBackend } from '../src/python/pyrunner'
import type { Probe } from '../src/python/runner'

const dirs: string[] = [], stops: Array<() => void> = []
afterEach(() => { for (const stop of stops.splice(0)) stop(); for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true }) })
const socketPath = () => { const dir = mkdtempSync(join(tmpdir(), 'ovpy-')); dirs.push(dir); return join(dir, 'runner.sock') }
const PROBE: Probe = { kind: 'shared-kernel', version: 'test', image: 'none', unsafe: true }
// A Python that has the pinned libraries (server/python/requirements-test.txt). The tests that read a range need
// pandas; CI runs them in the job that installs it, and fails there if any is skipped.
const PYTHON = process.env.OV_TEST_PYTHON
const withLibraries = test.skipIf(!PYTHON)
const service = () => { const path = socketPath(), s = serve({ listen: path, backend: sharedKernelBackend(PYTHON), probe: PROBE }); stops.push(s.stop); return path }
const bytes = (value: unknown) => new TextEncoder().encode(JSON.stringify(value))

const fixture = async () => parseXlsx(await OfficePackage.load(new Uint8Array(readFileSync(join(import.meta.dir, '../../tests/fixtures/xlsx-python/excel-mac-16.118.xlsx')))))
const planOf = (doc: Parameters<typeof pythonRunPlan>[0]): PythonPlan => { const r = pythonRunPlan(doc, 'always'); if ('refused' in r) throw new Error(r.refused); return r.plan }

describe('the greeting of the runner service', () => {
  test('a probe and the two refusals are read; anything else is not a greeting', () => {
    expect(decodeGreeting(bytes({ step: 'runner', ...PROBE }))).toEqual({ probe: PROBE })
    expect(decodeGreeting(bytes({ step: 'runner', refused: 'busy' }))).toEqual({ refused: 'busy' })
    for (const bad of [{ step: 'hello' }, { step: 'runner', refused: 'tired' }, { step: 'runner', ...PROBE, extra: 1 }, { step: 'runner', ...PROBE, kind: 'chroot' }, { step: 'runner', ...PROBE, unsafe: 'no' }, [], 'x'])
      expect(() => decodeGreeting(bytes(bad))).toThrow()
  })

  test('a service that says a shared kernel is safe is not believed', () => {
    expect(decodeGreeting(bytes({ step: 'runner', ...PROBE, unsafe: false }))).toEqual({ probe: PROBE })
  })

  test('no socket, a silent service and a service that sends something else are refusals, not errors', async () => {
    expect(await connectRunner(join(tmpdir(), 'ovpy-nothing-here.sock'))).toEqual({ refused: 'unreachable' })
    const silent = socketPath(), quiet = Bun.listen({ unix: silent, socket: { data() {} } })
    stops.push(() => quiet.stop(true))
    expect(await connectRunner(silent, 100)).toEqual({ refused: 'no-greeting' })
    const wrong = socketPath(), liar = Bun.listen({ unix: wrong, socket: { open(s) { s.write(encodeFrame({ step: 'hello' } as never)) }, data() {} } })
    stops.push(() => liar.stop(true))
    expect(await connectRunner(wrong, 1000)).toEqual({ refused: 'bad-greeting' })
    const huge = socketPath(), flood = Bun.listen({ unix: huge, socket: { open(s) { s.write(new Uint8Array([0, 16, 0, 0])) }, data() {} } })
    stops.push(() => flood.stop(true))
    expect(await connectRunner(huge, 1000)).toEqual({ refused: 'bad-greeting' })
  })
})

describe('running a workbook', () => {
  withLibraries("Excel's own file runs through the service, and each cell gets its answer", async () => {
    const path = service(), doc = await fixture(), plan = planOf(doc)
    const report = await runPythonPlan(doc, plan, () => connectRunner(path))
    expect(report.ended).toBeUndefined()
    expect(report.probe).toEqual(PROBE)
    expect(report.steps.length).toBe(plan.steps.length)
    expect(report.steps.every(step => step.kind === 'result')).toBe(true)
    // The first cell adds up column B of A1:B4: 10 + 20 + 40.
    expect(report.steps[0]).toMatchObject({ kind: 'result', result: { type: 'scalar', value: 70 } })
  })

  withLibraries('a later cell reads the fresh result of an earlier one, not the saved value', async () => {
    const path = service(), doc = await fixture()
    const sheet = doc.sheets[0].name
    const plan: PythonPlan = { initialization: '', run: true, steps: [
      { id: 0, sheet, ref: 'D1', code: '[[5, 6], [7, 8]]', returns: 'value', inputs: [], replace: true },
      { id: 1, sheet, ref: 'D5', code: 'xl(%P2%).values.tolist()', returns: 'value', inputs: [{ kind: 'range', text: 'D1:E2', sheet, top: 0, left: 3, bottom: 1, right: 4 }], replace: true },
    ] }
    const report = await runPythonPlan(doc, plan, () => connectRunner(path))
    expect(report.ended).toBeUndefined()
    expect(report.steps[1]).toMatchObject({ kind: 'result', result: { type: 'grid', values: [[5, 6], [7, 8]] } })
  })

  withLibraries('a read past the input budget is an error in the script, and the rest of the run goes on', async () => {
    const path = service(), doc = await fixture(), sheet = doc.sheets[0].name
    const range = { kind: 'range' as const, text: 'A1:B4', sheet, top: 0, left: 0, bottom: 3, right: 1 }
    const plan: PythonPlan = { initialization: '', run: true, steps: [
      { id: 0, sheet, ref: 'H1', code: 'xl(%P2%).shape[0]', returns: 'value', inputs: [range], replace: true },
      { id: 1, sheet, ref: 'H2', code: 'xl(%P2%).shape[0]', returns: 'value', inputs: [range], replace: true },
      { id: 2, sheet, ref: 'H3', code: '1 + 1', returns: 'value', inputs: [], replace: true },
    ] }
    const report = await runPythonPlan(doc, plan, () => connectRunner(path), { input: { cells: 10, bytes: 1 << 20 } })
    expect(report.steps[0]).toMatchObject({ kind: 'result', result: { type: 'scalar' } })
    expect(report.steps[1]).toMatchObject({ kind: 'result', result: { type: 'error' } })
    expect(report.steps[2]).toMatchObject({ kind: 'result', result: { type: 'scalar', value: 2 } })
  })

  withLibraries('a read that fits the run budget but not one frame is an error in the script, and the run goes on', async () => {
    const path = service()
    // 450,000 long numbers: under the 10 MiB input budget, over the 8 MiB a single step may carry.
    const count = 450_000
    const rows = Array.from({ length: count }, (_, row) => ({ index: row, cells: [{ ref: `A${row + 1}`, row, col: 0, value: 1234567890123456, styleIndex: 0 }] }))
    const doc = { sheets: [{ name: 'Data', rows }] } as unknown as Parameters<typeof runPythonPlan>[0]
    const all = { kind: 'range' as const, text: `A1:A${count}`, sheet: 'Data', top: 0, left: 0, bottom: count - 1, right: 0 }
    const some = { kind: 'range' as const, text: 'A1:A10', sheet: 'Data', top: 0, left: 0, bottom: 9, right: 0 }
    const plan: PythonPlan = { initialization: '', run: true, steps: [
      { id: 0, sheet: 'Data', ref: 'C1', code: 'xl(%P2%).shape[0]', returns: 'value', inputs: [all], replace: true },
      { id: 1, sheet: 'Data', ref: 'C2', code: 'xl(%P2%).shape[0]', returns: 'value', inputs: [some], replace: true },
    ] }
    const report = await runPythonPlan(doc, plan, () => connectRunner(path))
    expect(report.ended).toBeUndefined()
    expect(report.steps[0]).toMatchObject({ kind: 'result', result: { type: 'error' } })
    expect(report.steps[1]).toMatchObject({ kind: 'result', result: { type: 'scalar', value: 10 } })
  }, 60_000)

  test('with no runner nothing runs, and every cell keeps its saved value', async () => {
    const doc = await fixture(), plan = planOf(doc)
    const report = await runPythonPlan(doc, plan, () => connectRunner(join(tmpdir(), 'ovpy-nothing-here.sock')))
    expect(report.ended?.why).toBe('unreachable')
    expect(report.probe).toBeUndefined()
    expect(report.steps.every(step => step.kind === 'not-run')).toBe(true)
  })

  test('a run that dies part way leaves the later cells not run', async () => {
    const path = service(), doc = await fixture(), sheet = doc.sheets[0].name
    const plan: PythonPlan = { initialization: '', run: true, steps: [
      { id: 0, sheet, ref: 'H1', code: '1', returns: 'value', inputs: [], replace: true },
      { id: 1, sheet, ref: 'H2', code: 'import os\nos._exit(3)', returns: 'value', inputs: [], replace: true },
      { id: 2, sheet, ref: 'H3', code: '2', returns: 'value', inputs: [], replace: true },
    ] }
    const report = await runPythonPlan(doc, plan, () => connectRunner(path))
    expect(report.steps.map(step => step.kind)).toEqual(['result', 'not-run', 'not-run'])
    expect(report.ended).toBeDefined()
  })

  test('a plan with nothing to show starts no sandbox', async () => {
    const doc = await fixture()
    let asked = 0
    const report = await runPythonPlan(doc, { ...planOf(doc), run: false }, async () => { asked++; return { refused: 'busy' } })
    expect(asked).toBe(0)
    expect(report.ended).toBeUndefined()
  })
})

const workbook = async (rows: string, scripts: string[]) => parseXlsx(await OfficePackage.load(await workbookBytes(rows, scripts)))
const shown = (doc: Awaited<ReturnType<typeof workbook>>) => Object.fromEntries(doc.sheets[0].rows.flatMap(row => row.cells.filter(cell => cell.value !== null).map(cell => [cell.ref, cell.valueIsError ? `error ${cell.value}` : cell.value])))

describe('a workbook with its results placed', () => {
  withLibraries('each cell reads the sheet as the cells before it left it, formulas recalculated', async () => {
    const path = service()
    // A1 is Python; B1 is a formula over it; C1 is Python that reads the formula; A3 spills; D1 adds the spill up.
    const doc = await workbook(
      `<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c><c r="C1"><f>_xlfn._xlws.PY(1,0,B1)</f><v>11</v></c><c r="D1"><f>SUM(A3:B4)</f><v>0</v></c></row><row r="3"><c r="A3"><f>_xlfn._xlws.PY(2,0,A1:C1)</f><v>0</v></c></row>`,
      ['3 + 4', 'xl(%P2%) + 1', 'v = xl(%P2%).values.tolist()[0]\n[[v[0], v[1]], [v[2], 100]]'])
    const report = await runWorkbookPython(doc, 'always', () => connectRunner(path))
    if ('refused' in report) throw new Error(report.refused)
    expect(report.ended).toBeUndefined()
    expect(report).toMatchObject({ replaced: 3, failed: 0, kept: 0 })
    expect(shown(doc)).toEqual({ A1: 7, B1: 14, C1: 15, A3: 7, B3: 14, A4: 15, B4: 100, D1: 136 })
    // The results went into the workbook as they came: the report says what kind each was, and holds none of them.
    expect(report.steps.map(step => step.kind === 'result' ? [step.type, step.result] : step.kind)).toEqual([['scalar', undefined], ['scalar', undefined], ['grid', undefined]])
  })

  withLibraries('a failed script and a blocked spill are errors in their cells, and the run goes on', async () => {
    const path = service()
    const doc = await workbook(
      `<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="C1"><f>_xlfn._xlws.PY(1,0)</f><v>1</v></c><c r="E1"><f>_xlfn._xlws.PY(2,0)</f><v>1</v></c></row><row r="2"><c r="C2" t="str"><v>in the way</v></c></row>`,
      ['1 / 0', '[[1], [2]]', '"still here"'])
    const report = await runWorkbookPython(doc, 'always', () => connectRunner(path))
    if ('refused' in report) throw new Error(report.refused)
    expect(report).toMatchObject({ replaced: 3, failed: 2 })
    expect(shown(doc)).toEqual({ A1: 'error #PYTHON!', C1: 'error #SPILL!', C2: 'in the way', E1: 'still here' })
  })

  test('with no runner the workbook is exactly as the file saved it', async () => {
    const doc = await workbook(`<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c></row>`, ['7'])
    const report = await runWorkbookPython(doc, 'always', () => connectRunner(join(tmpdir(), 'ovpy-nothing-here.sock')))
    expect(report).toMatchObject({ replaced: 0, ended: { why: 'unreachable' } })
    expect(shown(doc)).toEqual({ A1: 5, B1: 10 })
  })

  test('in the missing mode a workbook whose results are all saved starts no sandbox', async () => {
    const doc = await workbook(`<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c></row>`, ['7'])
    let asked = 0
    const report = await runWorkbookPython(doc, 'missing', async () => { asked++; return { refused: 'busy' } })
    expect(asked).toBe(0)
    expect(report).toMatchObject({ replaced: 0 })
    expect(shown(doc)).toEqual({ A1: 5 })
  })
})

describe('a run as a patch', () => {
  const ROWS = `<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>7</v></c><c r="B1"><f>A1*2</f><v>14</v></c><c r="C1"><f>_xlfn._xlws.PY(1,0,B1)</f><v>11</v></c></row><row r="3"><c r="A3"><f>_xlfn._xlws.PY(2,0)</f><v>0</v></c></row>`
  const SCRIPTS = ['3 + 4', 'secret_name = xl(%P2%) + 1\nsecret_name', '[["north", 1], ["south", 2]]']

  withLibraries('the patch of a run, put on the workbook as first read, gives the sheet the run left', async () => {
    const path = service(), bytes = await workbookBytes(ROWS, SCRIPTS)
    const out = await runPythonJob(bytes, 'visible-only', 'always', path)
    if ('refused' in out) throw new Error(out.refused)
    expect(out.report).toMatchObject({ mode: 'always', cells: 3, ran: 3, replaced: 3, failed: 0, kept: 0, sandbox: { kind: 'shared-kernel', unsafe: true } })
    // A1 is what the file saved (7); C1 was 11 and is 15; A3 was 0 and is a spill.
    expect(out.report.differing).toBe(2)
    expect(out.report.ended).toBeUndefined()
    expect(out.patch.sheets).toEqual([0])
    for (let again = 0; again < 2; again++) {
      const doc = await parseXlsx(await OfficePackage.load(bytes))
      applyPythonPatch(doc, out.patch)
      expect(shown(doc)).toEqual({ A1: 7, B1: 14, C1: 15, A3: 'north', B3: 1, A4: 'south', B4: 2 })
    }
    // The report is what the audit entry is made from: no script text and no cell value is in it.
    const text = JSON.stringify(out.report)
    for (const leak of ['secret_name', 'north', 'south', 'xl(']) expect(text).not.toContain(leak)
  })

  withLibraries('a run whose results outgrow the patch ends there, and the cells after it keep their saved values', async () => {
    const path = service(), bytes = await workbookBytes(ROWS, SCRIPTS)
    const out = await runPythonJob(bytes, 'visible-only', 'always', path, { patchMaxBytes: 200 })
    if ('refused' in out) throw new Error(out.refused)
    expect(out.report.ended).toBe('results-too-large')
    expect(out.report.replaced).toBe(2)
    const doc = await parseXlsx(await OfficePackage.load(bytes))
    applyPythonPatch(doc, out.patch)
    expect(shown(doc)).toEqual({ A1: 7, B1: 14, C1: 15, A3: 0 })
  })

  test('bytes that are not a workbook, and a workbook with no Python, are refused before any sandbox is asked for', async () => {
    let asked = 0
    const never = async () => { asked++; return { refused: 'busy' as const } }
    expect(await runPythonJob(new Uint8Array([1, 2, 3]), 'visible-only', 'always', never)).toEqual({ refused: 'not-a-workbook' })
    const plain = await workbookBytes(`<row r="1"><c r="A1"><v>1</v></c></row>`, [])
    expect(await runPythonJob(plain, 'visible-only', 'always', never)).toEqual({ refused: 'no-python' })
    expect(asked).toBe(0)
  })

  test('a patch entry that names no Python cell changes nothing', async () => {
    const doc = await workbook(`<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1+1</f><v>2</v></c></row>`, [])
    applyPythonPatch(doc, { sheets: [0], entries: [{ sheet: 0, ref: 'A1', result: { type: 'scalar', value: 9 } }, { sheet: 3, ref: 'A1', result: { type: 'scalar', value: 9 } }, { sheet: 0, ref: 'Z9', result: { type: 'grid', rows: 1, cols: 2, values: [[1, 2]] } }] })
    expect(shown(doc)).toEqual({ A1: 1, B1: 2 })
  })
})

describe('what a script may read for a viewer who sees only what is shown', () => {
  // Row 1 gains two Python cells beyond the fixture's A:D: one reads B2, the other A1.
  const CELLS = `<c r="F1"><f>_xlfn._xlws.PY(0,0,B2)</f><v>1</v></c><c r="G1"><f>_xlfn._xlws.PY(1,0,A1)</f><v>2</v></c>`
  const SCRIPTS = ['str(xl(%P2%)) + "!"', 'str(xl(%P2%)) + "!"']
  const results = (out: Awaited<ReturnType<typeof runPythonJob>>) => {
    if ('refused' in out) throw new Error(out.refused)
    return Object.fromEntries(out.patch.entries.map(entry => [entry.ref, entry.result.type === 'scalar' ? entry.result.value : entry.result.type]))
  }

  test('the cells under a drawing are the ones the sheet snapshot blanks; a sheet whose coverage is unknown is said to be', async () => {
    const covered = await parseXlsx(await OfficePackage.load(await unfilledShapeOverText()))
    expect([...withheldCells(covered.sheets[0])]).toEqual([1 * 16_384 + 1])
    const unknown = await parseXlsx(await OfficePackage.load(await unresolvedAnchor()))
    expect(withheldCells(unknown.sheets[0])).toBe('unknown')
  })

  withLibraries('a read of a cell under a drawing is an error in the script; with the full policy it is read', async () => {
    const path = service(), bytes = await withPythonCells(await unfilledShapeOverText(), CELLS, SCRIPTS)
    const shown = results(await runPythonJob(bytes, 'visible-only', 'always', path))
    expect(shown).toEqual({ F1: 'error', G1: 'CELL-1-1!' })
    expect(JSON.stringify(shown)).not.toContain('COVERED')
    expect(results(await runPythonJob(bytes, 'full', 'always', path))).toEqual({ F1: 'COVERED-B2!', G1: 'CELL-1-1!' })
  }, 60_000)

  withLibraries('what is withheld is asked again after every placed result, since a result can change what is drawn', async () => {
    const path = service(), doc = await fixture(), sheet = doc.sheets[0].name
    const a1 = { kind: 'range' as const, text: 'A1', sheet, top: 0, left: 0, bottom: 0, right: 0 }
    const plan: PythonPlan = { initialization: '', run: true, steps: [
      { id: 0, sheet, ref: 'H1', code: 'xl(%P2%)', returns: 'value', inputs: [a1], replace: true },
      { id: 1, sheet, ref: 'H2', code: '1', returns: 'value', inputs: [], replace: true },
      { id: 2, sheet, ref: 'H3', code: 'len(str(xl(%P2%)))', returns: 'value', inputs: [a1], replace: true },
    ] }
    // A1 is withheld until a result has been placed, as a cell under a saved picture is until its fresh value lands.
    let placed = 0, asked = 0
    const kinds: string[] = []
    await runPythonPlan(doc, plan, () => connectRunner(path), {
      withheld: () => { asked++; return placed === 0 ? new Set([0]) : new Set<number>() },
      place: (_step, result) => { placed++; kinds.push(result.type); return [] },
    })
    expect(kinds).toEqual(['error', 'scalar', 'scalar'])
    expect(asked).toBe(2)
  }, 60_000)

  withLibraries('on a sheet whose coverage cannot be told, every read is an error in the script', async () => {
    const path = service(), bytes = await withPythonCells(await unresolvedAnchor(), CELLS, SCRIPTS)
    expect(results(await runPythonJob(bytes, 'visible-only', 'always', path))).toEqual({ F1: 'error', G1: 'error' })
    expect(results(await runPythonJob(bytes, 'full', 'always', path))).toEqual({ F1: 'UNRES-2-2!', G1: 'UNRES-1-1!' })
  }, 60_000)
})
