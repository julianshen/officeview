import { afterEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { PythonJobReport, PythonJobResult, PythonPatch } from '../src/python/job'
import { serve, sharedKernelBackend } from '../src/python/pyrunner'
import { PythonRuns, pythonDocRef, type PythonJob } from '../src/python/runs'
import { workbookBytes } from './python-workbook'

const dirs: string[] = [], stops: Array<() => void> = []
afterEach(() => { for (const stop of stops.splice(0)) stop(); for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true }) })
const PYTHON = process.env.OV_TEST_PYTHON
const withLibraries = test.skipIf(!PYTHON)

const REPORT: PythonJobReport = { mode: 'always', cells: 1, ran: 1, replaced: 1, failed: 0, kept: 0, differing: 1, ms: 5 }
const patchOf = (value: number): PythonPatch => ({ sheets: [0], entries: [{ sheet: 0, ref: 'A1', result: { type: 'scalar', value } }] })
const ready = (value: number): PythonJobResult => ({ patch: patchOf(value), report: REPORT })
const BYTES = new Uint8Array([1])
const runs = (job: PythonJob, more: Partial<ConstructorParameters<typeof PythonRuns>[0]> = {}) => new PythonRuns({ mode: 'always', runner: '/nowhere', job, ...more })

describe('the Python runs of the stream server', () => {
  test('viewers of one workbook share one run, and its results are kept', async () => {
    let release!: () => void
    const gate = new Promise<void>(resolve => { release = resolve })
    const r = runs(async () => { await gate; return ready(7) })
    expect(r.known('doc', 'visible-only')).toBeUndefined()
    const a = r.run('doc', 'visible-only', BYTES), b = r.run('doc', 'visible-only', BYTES)
    release()
    const [first, second] = await Promise.all([a, b])
    expect(first).toBe(second)
    expect(first).toMatchObject({ state: 'ready', report: REPORT })
    expect(r.started).toBe(1)
    expect(r.known('doc', 'visible-only')).toBe(first)
    expect(await r.run('doc', 'visible-only', BYTES)).toBe(first)
    expect(r.started).toBe(1)
  })

  test('the same workbook under another content policy is another run', async () => {
    const seen: string[] = []
    const r = runs(async (request) => { seen.push(request.contentPolicy); return ready(seen.length) })
    const a = await r.run('doc', 'visible-only', BYTES), b = await r.run('doc', 'full', BYTES)
    expect(seen).toEqual(['visible-only', 'full'])
    expect(a.state === 'ready' && b.state === 'ready' && a.id !== b.id).toBe(true)
  })

  test('no more runs are prepared at once than the limit; the rest wait', async () => {
    let active = 0, most = 0
    const r = runs(async () => { active++; most = Math.max(most, active); await Bun.sleep(20); active--; return ready(1) }, { maxRuns: 2 })
    await Promise.all(['a', 'b', 'c', 'd', 'e'].map(doc => r.run(doc, 'visible-only', BYTES)))
    expect(most).toBe(2)
    expect(r.started).toBe(5)
  })

  test('the line of waiting runs has a length and a weight: a workbook that finds it full is not run now', async () => {
    let release!: () => void
    const gate = new Promise<void>(resolve => { release = resolve })
    const r = runs(async () => { await gate; return ready(1) }, { maxRuns: 1, maxWaiting: 2 })
    const a = r.run('a', 'visible-only', BYTES), b = r.run('b', 'visible-only', BYTES), c = r.run('c', 'visible-only', BYTES)
    // One runs, two wait, the fourth is turned away at once and holds nothing.
    expect(await r.run('d', 'visible-only', BYTES)).toEqual({ state: 'nothing', why: 'busy' })
    expect(r.turnedAway).toBe(1)
    expect(r.known('d', 'visible-only')).toBeUndefined()
    // A viewer of a workbook already in the line joins its run instead.
    const again = r.run('b', 'visible-only', BYTES)
    release()
    expect((await Promise.all([a, b, c, again])).map(o => o.state)).toEqual(['ready', 'ready', 'ready', 'ready'])
    expect(r.started).toBe(3)
    // With the line empty the workbook that was turned away is run.
    expect(await r.run('d', 'visible-only', BYTES)).toMatchObject({ state: 'ready' })

    // By weight: two megabytes may wait, so the second large workbook behind a running one is turned away.
    let free!: () => void
    const hold = new Promise<void>(resolve => { free = resolve })
    const heavy = runs(async () => { await hold; return ready(1) }, { maxRuns: 1, maxWaitingBytes: 2_000_000 })
    const big = new Uint8Array(1_500_000)
    const first = heavy.run('a', 'visible-only', big), second = heavy.run('b', 'visible-only', big)
    expect(await heavy.run('c', 'visible-only', big)).toEqual({ state: 'nothing', why: 'busy' })
    free()
    await Promise.all([first, second])
    expect(await heavy.run('c', 'visible-only', big)).toMatchObject({ state: 'ready' })
  })

  test('a workbook with nothing to run is remembered; a run that failed is tried again', async () => {
    let calls = 0
    const none = runs(async () => { calls++; return { refused: 'no-python' } })
    expect(await none.run('doc', 'visible-only', BYTES)).toEqual({ state: 'nothing', why: 'no-python' })
    await none.run('doc', 'visible-only', BYTES)
    expect(calls).toBe(1)

    let attempt = 0
    const flaky = runs(async () => { if (attempt++ === 0) throw new Error('thread died'); return ready(3) })
    expect(await flaky.run('doc', 'visible-only', BYTES)).toEqual({ state: 'nothing', why: 'failed' })
    expect(flaky.known('doc', 'visible-only')).toBeUndefined()
    expect(await flaky.run('doc', 'visible-only', BYTES)).toMatchObject({ state: 'ready' })

    // No runner: nothing ran, so nothing is kept, and the next open asks again.
    const down = runs(async () => ({ patch: { sheets: [], entries: [] }, report: { ...REPORT, ran: 0, replaced: 0, ended: 'unreachable' } }))
    expect(await down.run('doc', 'visible-only', BYTES)).toMatchObject({ state: 'nothing', why: 'unreachable' })
    expect(down.known('doc', 'visible-only')).toBeUndefined()
  })

  test('kept results stay within their memory, the least recently used dropped first', async () => {
    const big = 'x'.repeat(4000)
    const r = runs(async () => ({ patch: { sheets: [0], entries: [{ sheet: 0, ref: 'A1', result: { type: 'scalar', value: big } }] }, report: REPORT }), { cacheBytes: 20_000 })
    await r.run('a', 'visible-only', BYTES); await r.run('b', 'visible-only', BYTES)
    expect(r.known('a', 'visible-only')).toBeDefined()   // a is now the most recently used
    await r.run('c', 'visible-only', BYTES)
    expect(r.known('b', 'visible-only')).toBeUndefined()
    expect(r.known('a', 'visible-only')).toBeDefined()
    expect(r.known('c', 'visible-only')).toBeDefined()
  })

  test('a workbook shown with results has a reference of its own, per run', () => {
    const doc = 'a1b2c3d4e5f6a1b2c3d4e5f6'
    const one = pythonDocRef(doc, 'run-one'), two = pythonDocRef(doc, 'run-two')
    expect(one).toMatch(/^[0-9a-f]{24}$/)
    expect(new Set([doc, one, two]).size).toBe(3)
    expect(pythonDocRef(doc, 'run-one')).toBe(one)
  })

  withLibraries('a real run, prepared in its own thread, through the runner service', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'ovpy-')); dirs.push(dir)
    const path = join(dir, 'runner.sock'), service = serve({ listen: path, backend: sharedKernelBackend(PYTHON), probe: { kind: 'shared-kernel', version: 'test', image: 'none', unsafe: true } })
    stops.push(service.stop)
    const bytes = await workbookBytes(`<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c></row>`, ['3 + 4'])
    const r = new PythonRuns({ mode: 'always', runner: path })
    const out = await r.run('doc', 'visible-only', bytes)
    expect(out).toMatchObject({ state: 'ready', report: { cells: 1, ran: 1, replaced: 1, differing: 1 }, patch: { entries: [{ sheet: 0, ref: 'A1', result: { type: 'scalar', value: 7 } }] } })
  })

  test('with no runner service the thread still answers: nothing ran', async () => {
    const bytes = await workbookBytes(`<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c></row>`, ['3 + 4'])
    const r = new PythonRuns({ mode: 'always', runner: join(tmpdir(), 'ovpy-nothing-here.sock') })
    expect(await r.run('doc', 'visible-only', bytes)).toMatchObject({ state: 'nothing', why: 'unreachable' })
  })
})
