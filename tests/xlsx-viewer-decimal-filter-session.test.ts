/**
 * The restricted display lane of an Equals number condition (V60), on the real
 * DocumentSession with the worker filter evaluator: its bytes and slot are
 * charged to the session's prepared counter and pool, a lane a filter still
 * reads is never dropped for another, and everything is returned at the end.
 * The outside review of PR 378 found a version that dropped leased lanes here.
 */
import { describe, expect, it } from 'vitest'
import { DISPLAY_LANE_SLOT_BYTES, DisplayTextLaneCache } from '../src/worker/displayTextLane'
import { createWorkerFilterEvaluator } from '../src/worker/viewerFilterEvaluator'
import { DocumentSession, PREPARED_COLUMN_OVERHEAD, PREPARED_STRING_OVERHEAD, type FilterEvaluator } from '../src/worker/viewerSession'
import { createObjectWorkbookSource } from '../src/xlsx/view/source'
import { semanticsFor } from '../src/xlsx/view/semanticsFor'
import type { ColumnQuery, ColumnRule, FilterSpec, SourceStore, WorkbookFormatting } from '../src/xlsx/view/contracts'
import type { XlsxCellStyle, XlsxDocument } from '../src/xlsx/types'

const n = 64
const styles: XlsxCellStyle[] = [{ numFmtId: 0 }, { numFmtId: 0, formatCode: '0.0' }]
const formatting: WorkbookFormatting = { dateSystem: '1900', styles }
/** Column 0, body rows 1..n: 0.34 shown as 0.3 in odd rows, 0.36 shown as 0.4 in even rows. */
function makeDoc(sheetIds: readonly string[]): XlsxDocument {
  const rows = Array.from({ length: n + 1 }, (_v, r) => ({ index: r, cells: [{ row: r, col: 0, ref: '', value: r === 0 ? 'H' : r % 2 ? 0.34 : 0.36, styleIndex: r === 0 ? 0 : 1, style: styles[r === 0 ? 0 : 1] }] }))
  return { sheets: sheetIds.map((sheetId, workbookIndex) => ({ name: sheetId, sheetId, workbookIndex, rows, cols: [], merges: [], mergeRanges: [], semantics: semanticsFor('1900') })), tables: [] } as unknown as XlsxDocument
}
const spec = (rule: ColumnRule): FilterSpec => ({ range: { r0: 0, r1: n, c0: 0, c1: 0, headerRows: 1, totalsRows: 0 }, columns: new Map([[0, rule]]) })
const eq = (first: number): ColumnRule => ({ kind: 'number', op: 'eq', first })
const signal = () => new AbortController().signal
/** One restricted lane of this column: its row slots and one three-character operand. */
const LANE = PREPARED_COLUMN_OVERHEAD + n * DISPLAY_LANE_SLOT_BYTES + 3 * 2 + PREPARED_STRING_OVERHEAD

function gate() {
  let open!: () => void, reach!: () => void, held = false
  const opened = new Promise<void>(resolve => { open = resolve })
  const reached = new Promise<void>(resolve => { reach = resolve })
  return { reached, open, get held() { return held }, hold: () => { held = true; reach(); return opened } }
}
/** The real evaluator, pausing once after a read of `sheet` while it holds its lane lease. */
function evaluatorHeldOn(lanes: DisplayTextLaneCache, g: ReturnType<typeof gate>, sheet: string, armed: () => boolean): FilterEvaluator {
  const evaluate = createWorkerFilterEvaluator(() => new Map(), formatting, 'en-US', { lanes })
  let lanesAtRead = 0
  return input => evaluate({ ...input, store: new Proxy(input.store, { get(store, prop) {
    if (prop === 'queryColumn') return async (...args: Parameters<SourceStore['queryColumn']>) => {
      const page = await store.queryColumn(...args)
      // The matching pass is the first read after the lane exists.
      if (!g.held && armed() && store.stamp.sheetId === sheet && (args[0] as ColumnQuery).col === 0 && lanes.builds > lanesAtRead) await g.hold()
      lanesAtRead = lanes.builds
      return page
    }
    const value = Reflect.get(store, prop)
    return typeof value === 'function' ? value.bind(store) : value
  } }) })
}
function session(sheets: readonly string[], lanes: DisplayTextLaneCache, evaluator?: FilterEvaluator, budget = { maxColumns: 4, maxBytes: 64 * 1024 }) {
  return new DocumentSession('d', createObjectWorkbookSource(makeDoc(sheets), 'd'), {
    now: () => 0, yield: async () => {}, preparedBudget: budget,
    filterEvaluator: evaluator ?? createWorkerFilterEvaluator(() => new Map(), formatting, 'en-US', { lanes }),
  })
}
/** Rows a committed outcome hides, or the kind of any other outcome. */
const hidden = (outcome: Awaited<ReturnType<DocumentSession['filter']>>) => outcome.kind === 'committed' ? outcome.view.counts.total - outcome.view.counts.visible : outcome.kind

describe('an Equals number condition in a worker session', () => {
  it('charges its lane to the session, reuses it, and returns it on release', async () => {
    const lanes = new DisplayTextLaneCache()
    const s = session(['a'], lanes)
    const idle = s.memoryStats().preparedBytes
    expect(hidden(await s.filter(s.identity('a'), spec(eq(0.3)), 0, signal()))).toBe(n / 2)
    expect(lanes.bytes).toBe(LANE)
    expect(s.memoryStats().preparedBytes - idle).toBe(LANE)
    // Does Not Equal 0.3 reads the same lane.
    expect(hidden(await s.filter(s.identity('a'), spec({ kind: 'number', op: 'neq', first: 0.3 }), 0, signal()))).toBe(n / 2)
    expect(lanes.builds).toBe(1)
    // Another operand builds another lane; the session, not the cache, decides what to evict.
    expect((await s.filter(s.identity('a'), spec(eq(0.4)), 0, signal())).kind).toBe('committed')
    expect(lanes.builds).toBe(2)
    expect(s.memoryStats().preparedBytes - idle).toBe(lanes.bytes)
    // An ordering condition builds nothing.
    expect((await s.filter(s.identity('a'), spec({ kind: 'number', op: 'gt', first: 0.35 }), 0, signal())).kind).toBe('committed')
    expect(lanes.builds).toBe(2)
    await s.release()
    expect(lanes.bytes).toBe(0)
  })

  it('evicts idle lanes for room instead of refusing, within the prepared budget', async () => {
    const lanes = new DisplayTextLaneCache()
    const limit = LANE + LANE / 2
    const s = session(['a'], lanes, undefined, { maxColumns: 4, maxBytes: limit })
    for (const operand of [0.3, 0.4, 0.3, 0.4]) {
      expect((await s.filter(s.identity('a'), spec(eq(operand)), 0, signal())).kind).toBe('committed')
      expect(lanes.bytes).toBe(LANE)
      expect(s.memoryStats().preparedBytes).toBeLessThanOrEqual(limit)
    }
    expect(lanes.builds).toBe(4)
    await s.release()
    expect(lanes.bytes).toBe(0)
  })

  it('a lane a filter still reads survives other filters, and the accounts return to zero (review sequence)', async () => {
    const lanes = new DisplayTextLaneCache()
    const g = gate()
    let armed = true
    const s = session(['a', 'b'], lanes, evaluatorHeldOn(lanes, g, 'a', () => armed))
    const idle = s.memoryStats().preparedBytes
    // Filter 1 on sheet a holds its lane lease mid-scan.
    const first = s.filter(s.identity('a'), spec(eq(0.3)), 0, signal())
    await g.reached
    armed = false
    expect(lanes.bytes).toBe(LANE)
    // Filter 2 on sheet b asks for another restricted lane.
    expect(hidden(await s.filter(s.identity('b'), spec(eq(0.4)), 0, signal()))).toBe(n / 2)
    expect(lanes.size).toBe(2)
    expect(lanes.bytes).toBe(2 * LANE)
    expect(s.memoryStats().preparedBytes - idle).toBe(2 * LANE)
    // Filter 3 supersedes filter 1 with the same operand before filter 1 unwinds: the leased lane is reused, not rebuilt.
    const third = s.filter(s.identity('a'), spec(eq(0.3)), 0, signal())
    const thirdResult = await third
    expect(lanes.builds).toBe(2)
    g.open()
    const firstResult = await first
    expect([hidden(firstResult), hidden(thirdResult)]).toContain(n / 2)
    // Every lease has ended: what the cache holds is what the session charges.
    expect(lanes.bytes).toBe(2 * LANE)
    expect(s.memoryStats().preparedBytes - idle).toBe(lanes.bytes)
    // The session can still evict both for room: no bytes were stranded.
    const again = await s.filter(s.identity('b'), spec(eq(0.3)), 0, signal())
    expect(again.kind).toBe('committed')
    expect(s.memoryStats().preparedBytes - idle).toBe(lanes.bytes)
    await s.release()
    expect(lanes.bytes).toBe(0)
    expect(s.memoryStats().preparedBytes).toBe(0)
  })
})
