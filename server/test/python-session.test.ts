/** Python cells through a real session: what a viewer is shown, told and charged with, from HELLO to the audit row. */
import { afterAll, describe, expect, test } from 'bun:test'
import { hiddenFixtures } from '../../scripts/stream-s0/hidden-fixtures'
import { AuditStore } from '../src/audit-store'
import { AuditTable } from '../src/audit'
import type { PythonJobReport, PythonJobResult } from '../src/python/job'
import { PythonRuns } from '../src/python/runs'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { serve, sharedKernelBackend } from '../src/python/pyrunner'
import { Client, disposePool, start } from './harness'
import { workbookBytes } from './python-workbook'

afterAll(async () => { await disposePool() })

const FEATURES = ['sheet-view@1', 'python@1']
// A1 is Python (saved 5); B1 reads it; A3 is Python whose fresh result spills text the file never held.
const ROWS = `<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c></row><row r="3"><c r="A3"><f>_xlfn._xlws.PY(1,0)</f><v>0</v></c></row>`
const book = () => workbookBytes(ROWS, ['3 + 4', '[["north", 1], ["south", 2]]'])
const REPORT: PythonJobReport = { mode: 'always', sandbox: { kind: 'firecracker', version: '1.17.0', image: 'sha256:test', unsafe: false }, cells: 2, ran: 2, replaced: 2, failed: 0, kept: 0, differing: 2, ms: 40 }
const RESULT: PythonJobResult = { report: REPORT, patch: { sheets: [0], entries: [
  { sheet: 0, ref: 'A1', result: { type: 'scalar', value: 7 } },
  { sheet: 0, ref: 'A3', result: { type: 'grid', rows: 2, cols: 2, values: [['north', 1], ['south', 2]] } },
] } }
/** Runs whose job is held until `release()`, so a test sees the session while the run is in progress. */
function heldRuns(result: PythonJobResult = RESULT) {
  let release!: () => void
  const gate = new Promise<void>(resolve => { release = resolve })
  const runs = new PythonRuns({ mode: 'always', runner: '/nowhere', job: async () => { await gate; return result } })
  return { runs, release }
}
const audited = () => new AuditTable({ store: AuditStore.open(':memory:') })

async function open(url: string, features: readonly string[] = FEATURES) {
  const c = new Client(url)
  const m = await c.hello({ features })
  await c.ready()
  return { c, m }
}
let rq = 100
async function finds(c: Client, query: string): Promise<number[][]> {
  const a = await c.text({ reqId: ++rq, type: 'sheet-find', query }, { partial: ['sheet-find-result'] }) as { parts: Array<{ text: Record<string, any> }>; end: Record<string, any> }
  expect(a.end.type).toBe('sheet-find-done')
  return a.parts.flatMap(p => p.text.hits as number[][])
}
const state = async (c: Client) => (await c.next(m => 'text' in m && m.text.type === 'python-state') as { text: Record<string, any> }).text

describe('Python cells in a session', () => {
  test('a server that does not run Python says nothing new about a workbook that has it', async () => {
    const h = await start({ doc: await book() })
    const { c, m } = await open(h.url)
    expect(m.notices.filter(n => n.startsWith('python'))).toEqual([])
    expect(await finds(c, 'north')).toEqual([])
    c.close(); await h.stop()
  }, 60_000)

  test('the first viewer sees saved results and is told when fresh ones are ready; the next open shows them', async () => {
    const { runs, release } = heldRuns(), audit = audited()
    const h = await start({ doc: await book(), python: runs, audit })
    const first = await open(h.url)
    expect(first.m.notices).toContain('python-running')
    expect(await finds(first.c, 'north')).toEqual([])
    release()
    expect(await state(first.c)).toEqual({ type: 'python-state', state: 'ready' })
    // The session that was open is not changed under the viewer: it still shows the saved workbook.
    expect(await finds(first.c, 'north')).toEqual([])

    const second = await open(h.url)
    expect(second.m.notices).toContain('python-ran')
    expect(second.m.notices).not.toContain('python-running')
    expect(second.m.docRef).not.toBe(first.m.docRef)
    expect(await finds(second.c, 'north')).toEqual([[0, 2, 0]])
    expect(await finds(second.c, '14')).toEqual([[0, 0, 1]])   // B1 = A1*2, recalculated from the fresh 7
    expect(runs.started).toBe(1)

    // The audit rows: what each session was shown, and for the fresh one the run, with no code and no values.
    expect(audit.get(first.m.session.sid)?.python).toEqual({ shown: 'saved', state: 'running' })
    const row = audit.get(second.m.session.sid)?.python
    expect(row).toEqual({ shown: 'fresh', run: REPORT })
    expect(JSON.stringify(row)).not.toContain('north')
    first.c.close(); second.c.close(); await h.stop()
  }, 60_000)

  test('a viewer whose policy says no, and a client that cannot react, get the saved results and start nothing', async () => {
    const { runs } = heldRuns(), audit = audited()
    const denied = await start({ doc: await book(), python: runs, audit, policy: { python: false } })
    const a = await open(denied.url)
    expect(a.m.notices).toContain('python-not-run')
    expect(audit.get(a.m.session.sid)?.python).toEqual({ shown: 'saved', state: 'not-run', why: 'policy' })
    a.c.close(); await denied.stop()

    const allowed = await start({ doc: await book(), python: runs, audit })
    const b = await open(allowed.url, ['sheet-view@1'])
    expect(b.m.notices).toContain('python-not-run')
    expect(audit.get(b.m.session.sid)?.python).toEqual({ shown: 'saved', state: 'not-run', why: 'client' })
    b.c.close(); await allowed.stop()
    expect(runs.started).toBe(0)
  }, 60_000)

  test('a policy that says no still gets saved results after another viewer ran the workbook', async () => {
    const { runs, release } = heldRuns()
    release()
    const bytes = await book()
    let python: boolean | undefined
    const h = await start({ doc: bytes, python: runs, authorize: async () => ({ viewerId: 'v', policy: python === undefined ? {} : { python } }) })
    const one = await open(h.url)
    expect(await state(one.c)).toMatchObject({ state: 'ready' })
    python = false
    const two = await open(h.url)
    expect(two.m.notices).toContain('python-not-run')
    expect(two.m.docRef).toBe(one.m.docRef)
    expect(await finds(two.c, 'north')).toEqual([])
    one.c.close(); two.c.close(); await h.stop()
  }, 60_000)

  test('a run that changes nothing, or cannot reach a sandbox, leaves the saved results and says so', async () => {
    const down = heldRuns({ patch: { sheets: [], entries: [] }, report: { ...REPORT, sandbox: undefined as never, ran: 0, replaced: 0, differing: 0, ended: 'unreachable' } })
    down.release()
    const h = await start({ doc: await book(), python: down.runs })
    const { c, m } = await open(h.url)
    expect(m.notices).toContain('python-running')
    expect(await state(c)).toEqual({ type: 'python-state', state: 'saved' })
    // Nothing was kept: the next open tries again.
    const again = await open(h.url)
    expect(again.m.notices).toContain('python-running')
    expect(await state(again.c)).toMatchObject({ state: 'saved' })
    expect(down.runs.started).toBe(2)
    c.close(); again.c.close(); await h.stop()
  }, 60_000)

  test('fresh results are charged with their file: ones that cannot fit the document budget are not shown', async () => {
    const large: PythonJobResult = { report: REPORT, patch: { sheets: [0], entries: [{ sheet: 0, ref: 'A1', result: { type: 'scalar', value: 'north'.repeat(40_000) } }] } }
    const { runs, release } = heldRuns(large), audit = audited()
    // The file fits this budget many times over; the file with its 200 KB of results does not.
    const h = await start({ doc: await book(), python: runs, audit, documentCacheBytes: 1024 * 1024 })
    const first = await open(h.url)
    expect(first.m.notices).toContain('python-running')
    release()
    await state(first.c)
    const second = await open(h.url)
    expect(second.m.docRef).toBe(first.m.docRef)
    expect(second.m.notices).toContain('python-not-run')
    expect(second.m.notices).not.toContain('python-ran')
    expect(await finds(second.c, 'north')).toEqual([])
    expect(audit.get(second.m.session.sid)?.python).toEqual({ shown: 'saved', state: 'not-run', why: 'results-too-large' })
    expect(runs.started).toBe(1)
    first.c.close(); second.c.close(); await h.stop()
  }, 60_000)

  test('a run cut short is shown as mixed results', async () => {
    const partial = heldRuns({ ...RESULT, report: { ...REPORT, ran: 1, replaced: 1, ended: 'run-timeout' } })
    partial.release()
    const h = await start({ doc: await book(), python: partial.runs })
    const one = await open(h.url)
    expect(await state(one.c)).toMatchObject({ state: 'ready' })
    const two = await open(h.url)
    expect(two.m.notices).toContain('python-partial')
    one.c.close(); two.c.close(); await h.stop()
  }, 60_000)

  test('a document that is not a workbook, and a workbook with no Python, are opened as ever', async () => {
    const { runs } = heldRuns()
    const plain = await workbookBytes(`<row r="1"><c r="A1"><v>1</v></c></row>`, [])
    const h = await start({ doc: plain, python: runs })
    const { c, m } = await open(h.url)
    expect(m.notices.filter(n => n.startsWith('python'))).toEqual([])
    c.close(); await h.stop()
    const deck = await start({ doc: (await hiddenFixtures()).find(f => f.kind === 'pptx')!.withHidden, python: runs })
    const d = await open(deck.url)
    expect(d.m.kind).toBe('pptx')
    expect(d.m.notices.filter(n => n.startsWith('python'))).toEqual([])
    d.c.close(); await deck.stop()
    expect(runs.started).toBe(0)
  }, 60_000)
})

// The whole path with nothing stood in: a session, the run thread, the runner service and real Python with the
// pinned libraries. The sandbox here is the development one (no isolation); the escape tests cover the real one.
const PYTHON = process.env.OV_TEST_PYTHON
describe('Python cells in a session, run for real', () => {
  test.skipIf(!PYTHON)('a workbook is run through the runner service and the next open shows what Python computed', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'ovpy-')), path = join(dir, 'runner.sock')
    const service = serve({ listen: path, backend: sharedKernelBackend(PYTHON), probe: { kind: 'shared-kernel', version: 'test', image: 'none', unsafe: true } })
    const audit = audited()
    // A1 computes 7 where the file saved 5; B1 doubles it; A3 reads both through xl() and spills a table of text.
    const bytes = await workbookBytes(
      `<row r="1"><c r="A1"><f>_xlfn._xlws.PY(0,0)</f><v>5</v></c><c r="B1"><f>A1*2</f><v>10</v></c></row><row r="3"><c r="A3"><f>_xlfn._xlws.PY(1,0,A1:B1)</f><v>0</v></c></row>`,
      ['3 + 4', 'v = xl(%P2%).values.tolist()[0]\n[["north", v[0]], ["south", v[1]]]'])
    const h = await start({ doc: bytes, python: new PythonRuns({ mode: 'always', runner: path }), audit })
    try {
      const first = await open(h.url)
      expect(first.m.notices).toContain('python-running')
      expect(await state(first.c)).toEqual({ type: 'python-state', state: 'ready' })
      const second = await open(h.url)
      expect(second.m.notices).toContain('python-ran')
      expect(await finds(second.c, 'north')).toEqual([[0, 2, 0]])
      expect(await finds(second.c, 'south')).toEqual([[0, 3, 0]])
      // B4 is the second value Python read: B1, recalculated from the fresh A1 before the second cell ran.
      expect(await finds(second.c, '14')).toEqual([[0, 0, 1], [0, 3, 1]])
      expect(audit.get(second.m.session.sid)?.python).toMatchObject({ shown: 'fresh', run: { mode: 'always', cells: 2, ran: 2, replaced: 2, failed: 0, differing: 2, sandbox: { kind: 'shared-kernel', unsafe: true } } })
      first.c.close(); second.c.close()
    } finally { await h.stop(); service.stop(); rmSync(dir, { recursive: true, force: true }) }
  }, 120_000)
})
