/**
 * Number conditions against Excel's measured behaviour
 * (validation/vba-native/2027-01-01/V60.md): Equals keeps a number cell that
 * shows the number, and ordering compares at 15 significant digits.
 */
import { describe, expect, it } from 'vitest'
import { createWorkerFilterEvaluator } from '../src/worker/viewerFilterEvaluator'
import { DISPLAY_LANE_SLOT_BYTES, DisplayTextLaneCache, displayDemand, shownNumberTexts } from '../src/worker/displayTextLane'
import { PREPARED_COLUMN_OVERHEAD, PREPARED_STRING_OVERHEAD, type FilterEvaluation } from '../src/worker/viewerSession'
import { viewerControls } from '../src/components/xlsx/viewerControlsClient'
import { createObjectWorkbookSource } from '../src/xlsx/view/source'
import { createIdentityOrder } from '../src/xlsx/view/order'
import { createIntervalSet, visibilityFromHidden } from '../src/xlsx/view/visibility'
import { emptyGridSelection } from '../src/xlsx/view/selection'
import { semanticsFor } from '../src/xlsx/view/semanticsFor'
import { FilterEngine, type ColumnClassification, type PreparedValue } from '../src/xlsx/view/filter'
import type { ColumnRule, FilterSpec, NumberOp, SheetView, WorkbookFormatting } from '../src/xlsx/view/contracts'
import type { XlsxCellStyle, XlsxDocument } from '../src/xlsx/types'

const styles: XlsxCellStyle[] = [{ numFmtId: 0 }, { numFmtId: 0, formatCode: '0.0' }, { numFmtId: 2 }, { numFmtId: 0, formatCode: '0.0000000' }, { numFmtId: 0, formatCode: '0E+00' }, { numFmtId: 0, formatCode: '0.0"  "' }, { numFmtId: 14 }, { numFmtId: 1 }, { numFmtId: 0, formatCode: '0'.repeat(40) + '.0' }]
const formatting: WorkbookFormatting = { dateSystem: '1900', styles }
/** The column measured in Excel for the web, plus 0.36 and 0.3 shown as 0.30. */
const body: [number | string, number][] = [
  [0.3, 0],        // row 1
  [0.1 + 0.2, 0],  // row 2: stored 0.30000000000000004
  [0.34, 1],       // row 3: shows 0.3
  [0.36, 1],       // row 4: shows 0.4
  [1.5, 0],        // row 5
  [2, 0],          // row 6
  [0.3, 2],        // row 7: shows 0.30
  [0.3 - 1e-16, 0],// row 8: stored just below 0.3
]
const N = body.length
function makeDoc(extra: [number | string, number][] = []): XlsxDocument {
  const cell = (row: number, value: number | string, styleIndex: number) => ({ ref: '', row, col: 0, value, styleIndex, style: styles[styleIndex] })
  const rows = [{ index: 0, cells: [cell(0, 'amount', 0)] }, ...[...body, ...extra].map(([value, style], i) => ({ index: i + 1, cells: [cell(i + 1, value, style)] }))]
  return { sheets: [{ name: 'S', sheetId: '1', workbookIndex: 0, cols: [], merges: [], mergeRanges: [], rows, semantics: semanticsFor('1900') } as never], tables: [] } as XlsxDocument
}
const rangeOf = (rows: number): FilterSpec['range'] => ({ r0: 0, r1: rows, c0: 0, c1: 0, headerRows: 1, totalsRows: 0 })
const number = (op: NumberOp, first: number, second?: number): ColumnRule => ({ kind: 'number', op, first, ...(second === undefined ? {} : { second }) })
const spec = (rule: ColumnRule, rows = N): FilterSpec => ({ range: rangeOf(rows), columns: new Map([[0, rule]]) })
function rowsOf(result: FilterEvaluation, filter: FilterSpec): number[] {
  if (result.kind !== 'complete') throw new Error(`not complete: ${JSON.stringify(result)}`)
  const rows: number[] = []
  for (let row = 1; row <= filter.range.r1; row++) if (result.matches(row, filter)) rows.push(row)
  return rows
}
const cases: [string, ColumnRule, number[]][] = [
  ['Equals 0.3 keeps every number that shows 0.3 or is 0.3', number('eq', 0.3), [1, 2, 3, 7, 8]],
  ['Does Not Equal 0.3 is its complement', number('neq', 0.3), [4, 5, 6]],
  ['Greater Than 0.3 ignores a rounding error', number('gt', 0.3), [3, 4, 5, 6]],
  ['Greater Than Or Equal To 0.3 ignores a rounding error', number('gte', 0.3), [1, 2, 3, 4, 5, 6, 7, 8]],
  ['Less Than 0.3 ignores a rounding error', number('lt', 0.3), []],
  ['Less Than Or Equal To 0.3 ignores a rounding error', number('lte', 0.3), [1, 2, 7, 8]],
  ['Between 0.3 and 0.3 ignores a rounding error', number('between', 0.3, 0.3), [1, 2, 7, 8]],
  ['Equals 0.4 keeps 0.36 shown as 0.4', number('eq', 0.4), [4]],
  ['Equals 0.34 keeps the stored number', number('eq', 0.34), [3]],
  ['two Equals conditions share one lane', { kind: 'compound', connective: 'or', first: number('eq', 0.3), second: number('eq', 0.4) } as ColumnRule, [1, 2, 3, 4, 7, 8]],
]

describe('number conditions follow Excel on decimals', () => {
  it.each(cases)('worker: %s', async (_name, rule, expected) => {
    const evaluate = createWorkerFilterEvaluator(() => new Map(), formatting, 'en-US')
    const filter = spec(rule)
    expect(rowsOf(await evaluate({ store: createObjectWorkbookSource(makeDoc(), 'doc-1').store('1'), spec: filter, nowMs: 0, signal: new AbortController().signal }), filter)).toEqual(expected)
  })

  it.each(cases)('main thread: %s', async (_name, rule, expected) => {
    const doc = makeDoc(), source = createObjectWorkbookSource(doc, 'doc-1')
    let view: SheetView = { sheetId: '1', revision: 0, order: createIdentityOrder(), baseHidden: createIntervalSet([]), visibility: visibilityFromHidden(createIntervalSet([])), sort: null, filter: null, selection: emptyGridSelection() }
    let viewGen = 0, applied: FilterSpec | null = null
    const owner = () => ({ docId: 'doc-1', sheetId: '1', valueGen: source.store('1').stamp.valueGen, fontGen: 0, viewGen })
    const snapshot = () => ({ owner: owner(), filter: applied, sort: null, records: { visible: N + 1, total: N + 1, completeness: 'complete' as const } })
    const controls = await viewerControls({ doc, source, sheetId: '1', snapshot, view: () => view, publish: next => { view = { ...view, ...next }; applied = next.filter; viewGen++; return snapshot() } }, new AbortController().signal)
    try {
      const outcome = await controls.client.filter(owner(), spec(rule), new AbortController().signal)
      expect(outcome.kind).toBe('committed')
      const shown: number[] = []
      for (let row = 1; row <= N; row++) if (view.visibility.visible(row)) shown.push(row)
      expect(shown).toEqual(expected)
    } finally { controls.dispose() }
  })

  // Inputs from the outside reviews of PR 378, through both evaluators' shared
  // lane and engine: [value, style] cells after the measured column.
  const extras: [string, [number | string, number][], ColumnRule, number[]][] = [
    ['a text cell that reads 0.3 still fails a number condition', [['0.3', 0]], number('eq', 0.3), []],
    ['a General cell shows 11 characters, so 0.3000000000001 shows 0.3', [[0.3000000000001, 0]], number('eq', 0.3), [1]],
    ['and it is still greater than 0.3 by its stored number', [[0.3000000000001, 0]], number('gt', 0.3), [1]],
    ['a tiny operand is compared as a number, not as the text 1e-7', [[1.0000000000001e-7, 3]], number('eq', 0.0000001), [1]],
    ['so is a huge one', [[1.04e21, 4]], number('eq', 1e21), [1]],
    ['a cell that shows -0 shows zero', [[-0.4, 7]], number('eq', 0), [1]],
    ['an operand with a rounding error reads as the number it rounds to', [[0.34, 1], [0.3, 0], [0.36, 1]], number('eq', 0.1 + 0.2), [1, 2]],
    ['Between accepts bounds that differ only by a rounding error', [[0.3, 0], [0.34, 1]], number('between', 0.1 + 0.2, 0.3), [1]],
    ['the fifteenth digit still counts', [[0.300000000000001, 0]], number('gt', 0.3), [1]],
    ['padding in a format is ignored', [[0.34, 5], [0.34, 5]], number('eq', 0.3), [1, 2]],
    ['Does Not Equal hides a cell that shows the number', [[0.34, 5], [7, 0]], number('neq', 0.3), [2]],
    ['a date cell matches by its serial, and by its text only if that is the number', [[46089, 6], [0.34, 1]], number('eq', 0.3), [2]],
    ['a date cell that shows a date does not show its serial', [[46089.5, 6]], number('eq', 46089), []],
    ['a date cell matches Equals by its stored serial', [[46089, 6], [46089.5, 6]], number('eq', 46089), [1]],
    ['a numeral of any length reads as a number', [[0.34, 8]], number('eq', 0.3), [1]],
    ['a cell that stores the number but shows another is kept by Equals', [[0.3, 7]], number('eq', 0.3), [1]],
    ['and hidden by Does Not Equal for both numbers', [[0.3, 7], [5, 0]], number('neq', 0), [2]],
    ['Does Not Equal keeps no text, blank or boolean', [['x', 0], [true as never, 0], ['', 0], [5, 0]], number('neq', 0.3), [4]],
    ['a number condition joined to an ordering one', [[0.34, 1], [0.36, 1], [9, 0]], { kind: 'compound', connective: 'or', first: number('eq', 0.3), second: number('gt', 5) } as ColumnRule, [1, 3]],
    ['two Does Not Equal conditions', [[0.34, 1], [0.36, 1], [9, 0]], { kind: 'compound', connective: 'and', first: number('neq', 0.3), second: number('neq', 0.4) } as ColumnRule, [3]],
  ]
  it.each(extras)('worker: %s', async (_name, cells, rule, expected) => {
    const evaluate = createWorkerFilterEvaluator(() => new Map(), formatting, 'en-US')
    const filter = spec(rule, N + cells.length)
    const store = createObjectWorkbookSource(makeDoc(cells), 'doc-1').store('1')
    // Only the extra cells are compared: 1 is the first of them.
    expect(rowsOf(await evaluate({ store, spec: filter, nowMs: 0, signal: new AbortController().signal }), filter).filter(row => row > N).map(row => row - N)).toEqual(expected.filter(row => row > 0))
  })

  it('the lane of an Equals condition keeps only the texts it looks for', async () => {
    const lanes = new DisplayTextLaneCache()
    const evaluate = createWorkerFilterEvaluator(() => new Map(), formatting, 'en-US', { lanes })
    const store = createObjectWorkbookSource(makeDoc(), 'doc-1').store('1')
    const run = (rule: ColumnRule) => evaluate({ store, spec: spec(rule), nowMs: 0, signal: new AbortController().signal })
    await run(number('eq', 0.3))
    expect(lanes.builds).toBe(1)
    expect(lanes.bytes).toBe(PREPARED_COLUMN_OVERHEAD + N * DISPLAY_LANE_SLOT_BYTES + '0.3'.length * 2 + PREPARED_STRING_OVERHEAD)
    await run(number('neq', 0.3))
    expect(lanes.builds).toBe(1)
    await run(number('eq', 0.4))
    expect(lanes.builds).toBe(2)
    // An idle restricted lane goes when another is asked for.
    expect(lanes.size).toBe(1)
    expect(lanes.bytes).toBe(PREPARED_COLUMN_OVERHEAD + N * DISPLAY_LANE_SLOT_BYTES + '0.4'.length * 2 + PREPARED_STRING_OVERHEAD)
    for (const op of ['gt', 'gte', 'lt', 'lte'] as const) await run(number(op, 0.3))
    await run(number('between', 0.3, 2))
    expect(lanes.builds).toBe(2)
  })

  it('a leased restricted lane is not dropped by a request for another', async () => {
    const lanes = new DisplayTextLaneCache()
    const key = (only: string[]) => ({ docId: 'd', sheetId: '1', valueGen: 0, styleOwner: styles, col: 0, r0: 1, r1: 4, only })
    const first = await lanes.lease(key(['0.3']), async sink => sink.add(0, '0.3'))
    const second = await lanes.lease(key(['0.4']), async sink => sink.add(1, '0.4'))
    expect(lanes.size).toBe(2)
    expect(first.lane.text(0)).toBe('0.3')
    const again = await lanes.lease(key(['0.3']), async () => { throw new Error('rebuilt a leased lane') })
    expect(again.lane).toBe(first.lane)
    for (const lease of [first, second, again]) lease.release()
    const third = await lanes.lease(key(['0.5']), async () => {})
    expect(lanes.size).toBe(1)
    third.release()
    lanes.close()
    expect(lanes.bytes).toBe(0)
  })

  it('a restricted lane stores one spelling however the cells pad the number', async () => {
    const lanes = new DisplayTextLaneCache()
    const evaluate = createWorkerFilterEvaluator(() => new Map(), { dateSystem: '1900', styles: [...styles, ...Array.from({ length: 20 }, (_, i) => ({ numFmtId: 0, formatCode: `0.0"${' '.repeat(i + 1)}"` }))] }, 'en-US', { lanes })
    const cells = Array.from({ length: 20 }, (_, i): [number, number] => [0.34, styles.length + i])
    const doc = makeDoc(cells)
    for (const row of doc.sheets[0].rows) for (const cell of row.cells) if (cell.styleIndex! >= styles.length) cell.style = { numFmtId: 0, formatCode: `0.0"${' '.repeat(cell.styleIndex! - styles.length + 1)}"` }
    const filter = spec(number('eq', 0.3), N + 20)
    expect(rowsOf(await evaluate({ store: createObjectWorkbookSource(doc, 'doc-1').store('1'), spec: filter, nowMs: 0, signal: new AbortController().signal }), filter)).toHaveLength(5 + 20)
    expect(lanes.bytes).toBe(PREPARED_COLUMN_OVERHEAD + (N + 20) * DISPLAY_LANE_SLOT_BYTES + '0.3'.length * 2 + PREPARED_STRING_OVERHEAD)
  })

  it('shownNumberTexts and displayDemand', () => {
    const numeric: ColumnClassification = { kind: 'number', hasNumeric: true }, mixed: ColumnClassification = { kind: 'text', hasNumeric: true }
    expect(shownNumberTexts(number('eq', 0.3), numeric)).toEqual(['0.3'])
    expect(shownNumberTexts(number('eq', 0.1 + 0.2), numeric)).toEqual(['0.3'])
    expect(shownNumberTexts(number('neq', -0), mixed)).toEqual(['0'])
    expect(shownNumberTexts({ kind: 'compound', connective: 'and', first: number('neq', 2), second: number('eq', 10) } as ColumnRule, numeric)).toEqual(['10', '2'])
    expect(shownNumberTexts(number('gt', 0.3), numeric)).toEqual([])
    expect(shownNumberTexts(number('eq', 45000), { kind: 'date', hasNumeric: true })).toEqual(['45000'])
    expect(shownNumberTexts(number('eq', 1), { kind: 'loading', hasNumeric: false })).toEqual([])
    expect(displayDemand(number('eq', 0.3), { kind: 'text', hasNumeric: false }).fill).toBe(false)
    expect(shownNumberTexts({ kind: 'text', op: 'eq', first: '0.3', wildcards: false }, mixed)).toEqual([])
    const whole = displayDemand({ kind: 'compound', connective: 'or', first: number('eq', 0.3), second: { kind: 'text', op: 'eq', first: 'a', wildcards: false } } as ColumnRule, mixed)
    expect(whole.only).toBeUndefined()
    expect(whole.pick(' anything ')).toBe(' anything ')
    const restricted = displayDemand(number('eq', 0.3), numeric)
    for (const text of [' 0.3 ', '0.30', '.3', '3E-01', '+0.3']) expect(restricted.pick(text), text).toBe('0.3')
    expect(displayDemand(number('eq', 0), numeric).pick('-0.000')).toBe('0')
    expect(displayDemand(number('eq', 0), numeric).pick('1E-400')).toBeUndefined()
    for (const text of ['0.4', '30%', '$0.3', '0,3', '0.3 kg', '', 'Infinity', '0x1', '1E+400', '.', 'e3']) expect(restricted.pick(text), text).toBeUndefined()
    expect(displayDemand(number('gt', 0.3), numeric).fill).toBe(false)
  })

  it('compares at 15 significant digits and not more loosely', () => {
    const engine = new FilterEngine({ locale: 'en-US', dateSystem: '1900', timeZone: 'UTC', nowMs: 0 })
    const numeric: ColumnClassification = { kind: 'number', hasNumeric: true }
    const n = (value: number, displayText?: string): PreparedValue => ({ kind: 'number', value, displayText })
    // Without a display lane, equality is by stored number alone.
    expect(engine.compileRule(number('eq', 0.3), numeric)(n(0.3000000000001))).toBe(false)
    expect(engine.compileRule(number('eq', 0.3), numeric)(n(0.300000000000001))).toBe(false)
    expect(engine.compileRule(number('eq', 0.3), numeric)(n(0.3000000000000001))).toBe(true)
    expect(engine.compileRule(number('gt', 0.3), numeric)(n(0.300000000000001))).toBe(true)
    expect(engine.compileRule(number('lt', 0.3), numeric)(n(0.299999999999999))).toBe(true)
    expect(engine.compileRule(number('eq', 0.1 + 0.2), numeric)(n(0.3))).toBe(true)
    expect(engine.compileRule(number('gt', 1e20), numeric)(n(1e20 + 2 ** 14))).toBe(false)
    expect(engine.compileRule(number('eq', 0), numeric)(n(-0))).toBe(true)
    expect(engine.compileRule(number('gt', 0), numeric)(n(5e-324))).toBe(true)
    expect(() => engine.compileRule(number('between', 0.3, 0.1 + 0.2), numeric)).not.toThrow()
    expect(() => engine.compileRule(number('between', 0.31, 0.3), numeric)).toThrow(/reversed/i)
    expect(engine.compileRule(number('eq', 10, 5), numeric)(n(10))).toBe(true)
  })
})
