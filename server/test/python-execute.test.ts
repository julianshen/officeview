import { afterEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { OfficePackage } from '../../src/core/zip'
import { parseXlsx } from '../../src/xlsx/parse'
import { pythonRunPlan, type PythonPlan } from '../../src/xlsx/pythonPlan'
import { connectRunner, decodeGreeting } from '../src/python/client'
import { runPythonPlan } from '../src/python/execute'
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
