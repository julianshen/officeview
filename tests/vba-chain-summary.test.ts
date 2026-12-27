import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits, MAX_SUMMARY_RANGES, summaryKinds } from '../src/worker/vba/wire'
import { addr, expectUnsupportedNoEcho, makeWorkbook, names, rangeArgs, rect, sheetMap, tables, udfs } from './helpers/vba-lookup-plan'

// A5 and everything below it is absent.
const data: Record<string, CellInfo> = {
  A1: { value: 'SECRET' }, A2: { value: null }, A3: { value: true }, A4: { value: '7' },
  B1: { value: 10 }, B2: { value: 20 },
  C1: { value: 1 }, C2: { value: 3 }, C3: { value: 5 },
}
const plan = (formula: string, cells: Record<string, CellInfo> = data) =>
  planChain(addr('H1'), makeWorkbook({ 0: { ...cells, H1: { formula, value: 0 } } }), udfs({ Fee: 0 }))
const opsOf = (formula: string, cells = data) => plan(formula, cells).cells.at(-1)!.ops
const n = (...values: number[]) => values.map(value => ({ kind: 'number', value }))
const ignored = (count: number) => Array.from({ length: count }, () => ({ kind: 'ignored' }))
const range = (first: string, last = first, sheet = 0) => ({ kind: 'range', first: addr(first, sheet), last: addr(last, sheet) })
const fee = { kind: 'call', name: 'Fee', module: 0, argc: 1 }
const refused = (reason: string) => new RegExp(`^MacroUnsupportedError \\(${reason}\\)$`)
const list = (count: number) => Array(count).fill('B1:B2').join(', ')

describe.each(summaryKinds)('planChain reviewed %s (E15)', fn => {
  const NAME = fn.toUpperCase()
  const summary = (argc: number) => ({ kind: 'summary', fn, argc })

  it('packs each range, then counts them, in any letter case', () => {
    expect(opsOf(`=Fee(${NAME}(B1:B2))`)).toEqual([...n(10, 20), range('B1', 'B2'), summary(1), fee])
    expect(opsOf(`=Fee(${fn}($C$3:$B$1))`)).toEqual([
      ...n(10, 1, 20, 3), ...ignored(1), ...n(5), range('B1', 'C3'), summary(1), fee,
    ])
  })

  it('takes ranges of different shapes and single cells', () => {
    expect(opsOf(`=Fee(${NAME}(B1:B2, C1:C3, B1:C1, C2))`)).toEqual([
      ...n(10, 20), range('B1', 'B2'), ...n(1, 3, 5), range('C1', 'C3'),
      ...n(10, 1), range('B1', 'C1'), ...n(3), range('C2'), summary(4), fee,
    ])
  })

  it('marks text, blank, Boolean and absent cells without their contents', () => {
    const chain = plan(`=Fee(${NAME}(A1:A5, B1))`)
    expect(chain.cells[0]!.ops).toEqual([...ignored(5), range('A1', 'A5'), ...n(10), range('B1'), summary(2), fee])
    expect(JSON.stringify(chain)).not.toContain('SECRET')
    for (const value of ['', 'x'.repeat(300), '#N/A', 'caf\u00e9', false])
      expect(opsOf(`=Fee(${NAME}(A1))`, { A1: { value } }), String(value)).toEqual([...ignored(1), range('A1'), summary(1), fee])
    // The worker decides what a range without numbers means.
    expect(opsOf(`=Fee(${NAME}(J1:J3))`)).toEqual([...ignored(3), range('J1', 'J3'), summary(1), fee])
  })

  it('distinguishes text entered by a Sub from saved text', () => {
    const formula = '=Fee(' + fn + '(A1:A2))'
    expect(() => plan(formula, { A1: { value: '7', writtenText: true } })).toThrow(refused('summary text'))
    expect(() => plan(formula, { A1: { value: '7' } })).not.toThrow()
  })

  it('refuses dates, errors and numbers that are not finite', () => {
    const cases: [CellInfo, string][] = [
      [{ value: 45000, date: true }, 'date cell'], [{ value: null, date: true }, 'date cell'], [{ value: 'SECRET', date: true }, 'date cell'],
      [{ value: '#N/A', error: true }, 'error input'], [{ value: null, error: true }, 'error input'],
      [{ value: Infinity }, 'non-numeric input'], [{ value: NaN }, 'non-numeric input'],
    ]
    for (const [cell, reason] of cases) for (const ref of ['B1', 'B2'])
      expect(() => plan(`=Fee(${NAME}(B1:B2))`, { ...data, [ref]: cell }), `${ref} ${reason}`).toThrow(refused(reason))
  })

  it('recalculates formula cells whatever their saved value', () => {
    const stale: CellInfo[] = [{ value: '#N/A', error: true }, { value: 'SECRET' }, { value: null }, { value: false }]
    for (const cell of stale) {
      const chain = plan(`=${NAME}(B1:B2, B2)`, { B1: { value: 1 }, B2: { ...cell, formula: '=Fee(B1)' } })
      expect(chain.cells.map(item => item.cell), String(cell.value)).toEqual([addr('B2'), addr('H1')])
      expect(chain.cells[1]!.ops).toEqual([
        ...n(1), { kind: 'ref', index: 0 }, range('B1', 'B2'), { kind: 'ref', index: 0 }, range('B2'), summary(2),
      ])
    }
    expect(() => plan(`=Fee(${NAME}(C1, H1))`)).toThrow(refused('formula cycle'))
    expectUnsupportedNoEcho(() => plan(`=Fee(${NAME}(B1:B2))`, { B1: { value: 1 }, B2: { value: 2, formula: '=A1', date: true } }))
  })

  it('takes 1 to 30 ranges', () => {
    expect(MAX_SUMMARY_RANGES).toBe(30)
    expect(opsOf(`=Fee(${NAME}(${list(30)}))`).at(-2)).toEqual(summary(30))
    expect(() => plan(`=Fee(${NAME}(${list(31)}))`)).toThrow(refused(`${NAME} arguments`))
    expect(() => plan(`=Fee(${NAME}())`)).toThrow(refused(`${NAME} arguments`))
  })

  it('refuses holes and anything that is not a plain range', () => {
    for (const args of [',', 'B1:B2,', ', B1:B2', 'B1:B2, , C1:C2', '5', 'B1:B2, 5', '"SECRET"', 'TRUE', '(B1:B2)', '-B1', '--B1:B2', 'B1+C1',
      'B1:B2*C1:C2', 'B1:B2>5', 'Fee(1)', 'SUM(B1:B2)', `${NAME}(B1:B2)`, 'B1:B2 C1:C2', 'B1:B2; C1:C2', '{1,2}', 'B:B', '1:1', 'Missing'])
      expectUnsupportedNoEcho(() => plan(`=Fee(${NAME}(${args}))`), ['SECRET'], args)
    for (const name of [`_xlfn.${NAME}`, `_XLFN.${NAME}`, `${NAME}A`, `${NAME}.X`])
      expect(() => plan(`=Fee(${name}(B1:B2))`), name).toThrow(refused('function'))
  })

  it('still needs a VBA function, and is not a range argument itself', () => {
    const chain = (formula: string, resolve = udfs({ Fee: 0, Score: 0 })) =>
      planChain(addr('H1'), makeWorkbook({ 0: { ...data, H1: { formula, value: 0 } } }), resolve, undefined, rangeArgs({ Score: [0] }))
    expect(() => chain(`=${NAME}(B1:B2)`)).toThrow(refused('no UDF in chain'))
    // A VBA function of the same name never replaces the worksheet function.
    expect(() => chain(`=${NAME}(B1:B2)`, () => 0)).toThrow(refused('no UDF in chain'))
    expectUnsupportedNoEcho(() => chain(`=Score(${NAME}(B1:B2))`))
  })

  it('keeps ignored cells on other sheets, in names and in tables in the review', () => {
    const read = makeWorkbook({
      0: { ...data, H1: { formula: `=Fee(${NAME}(Notes, 'Order Lines'!$A$1:$A$3, Orders[Amount]))`, value: 0 } },
      1: { A1: { value: 'SECRET' }, A2: { value: 4 } },
    })
    const chain = planChain(addr('H1'), read, udfs({ Fee: 0 }), names({ Notes: rect('A1', 'A2') }), undefined, sheetMap({ 'Order Lines': 1 }),
      tables({ Orders: { Amount: rect('B2', 'B3', 2) } }))
    expect(chain.cells[0]!.ops).toEqual([
      ...ignored(2), range('A1', 'A2'), ...ignored(1), ...n(4), ...ignored(1), range('A1', 'A3', 1),
      ...ignored(2), range('B2', 'B3', 2), summary(3), fee,
    ])
    // Without these entries a range of ignored cells would lose its sheet name.
    expect(chain.externalInputs).toEqual([addr('A1', 1), addr('A2', 1), addr('A3', 1), addr('B2', 2), addr('B3', 2)])
    expect(chain.tableInputs).toEqual([{ name: 'Orders', column: 'Amount', ...rect('B2', 'B3', 2) }])
  })

  it('refuses a sheet or table that does not exist before reading its cells', () => {
    const attempt = (ref: string, sheet?: (name: string) => number | undefined, table?: Parameters<typeof planChain>[6]) => {
      const read = vi.fn((cell: Address): CellInfo | undefined =>
        cell.sheet === 0 && cell.col === 7 ? { formula: `=Fee(${NAME}(${ref}))`, value: 0 } : undefined)
      expectUnsupportedNoEcho(() => planChain(addr('H1'), read, udfs({ Fee: 0 }), undefined, undefined, sheet, table), ['Gone'], ref)
      expect(read, ref).toHaveBeenCalledTimes(1)
    }
    for (const ref of ['Gone!A1', "'Gone'!A1:A2", 'Gone[Amount]', '[Gone.xlsx]Data!A1', 'A1048577', 'XFE1']) attempt(ref)
    for (const index of [undefined, -1, 1.5, NaN, -0, Infinity]) {
      attempt('Gone!A1', () => index)
      attempt('Gone[Amount]', undefined, () => index === undefined ? undefined : rect('A1', 'A2', index))
    }
  })

  it('shares the call and size limits, before reading a refused range', () => {
    const many = (count: number) => '=Fee(1) + ' + Array(count).fill(`${NAME}(B1:B2)`).join(' + ')
    expect(plan(many(chainLimits.calls - 1)).cells).toHaveLength(1)
    expect(() => plan(many(chainLimits.calls))).toThrow(/^MacroLimitError \(UDF calls\)$/)
    // 1024 cells and their range, the summary and the call.
    expect(opsOf(`=Fee(${NAME}(J1:J${chainLimits.rangeCells}))`)).toHaveLength(chainLimits.rangeCells + 3)
    for (const [args, error] of [
      [`B1:B${chainLimits.rangeCells + 1}`, /^MacroLimitError \(range cells\)$/],
      ['A1:A1024, B1:B1024', /^MacroLimitError \(total ops\)$/],
    ] as const) {
      const read = vi.fn((cell: Address): CellInfo | undefined =>
        cell.col === 7 ? { formula: `=Fee(${NAME}(${args}))`, value: 0 } : undefined)
      expect(() => planChain(addr('H1'), read, udfs({ Fee: 0 })), args).toThrow(error)
      expect(read.mock.calls.some(([cell]) => cell.col === 1), args).toBe(false)
    }
  })
})

it('combines summaries with arithmetic and other calls', () => {
  expect(opsOf('=Fee(1) * (MAX(B1:B2) - MIN(C1:C3)) / COUNT(A1:B1)')).toEqual([
    ...n(1), fee, ...n(10, 20), range('B1', 'B2'), { kind: 'summary', fn: 'max', argc: 1 },
    ...n(1, 3, 5), range('C1', 'C3'), { kind: 'summary', fn: 'min', argc: 1 }, { kind: '-' }, { kind: '*' },
    ...ignored(1), ...n(10), range('A1', 'B1'), { kind: 'summary', fn: 'count', argc: 1 }, { kind: '/' },
  ])
  expect(opsOf('=Fee(ROUND(AVERAGE(B1:B2), 0))').slice(-4)).toEqual([
    { kind: 'summary', fn: 'average', argc: 1 }, ...n(0), { kind: 'rounding', fn: 'round' }, fee,
  ])
})

it('ignores cells only for summaries', () => {
  for (const ref of ['A1', 'A2', 'A3', 'A5']) for (const call of [`SUM(${ref})`, `SUMPRODUCT(${ref})`, `INDEX(${ref}, 1)`, `COUNTIF(${ref}, 1)`, ref])
    expectUnsupportedNoEcho(() => plan(`=Fee(${call})`), ['SECRET'], call)
})
