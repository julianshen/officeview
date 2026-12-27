import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits, MAX_PRODUCT_RANGES } from '../src/worker/vba/wire'
import { addr, expectUnsupportedNoEcho, makeWorkbook, names, rangeArgs, rect, sheetMap, tables, udfs } from './helpers/vba-lookup-plan'

const data: Record<string, CellInfo> = {
  A1: { value: 'SECRET' }, A2: { value: 'West' },
  B1: { value: 10 }, B2: { value: 20 },
  C1: { value: 1 }, C2: { value: 3 }, C3: { value: 5 },
}
const plan = (formula: string, cells: Record<string, CellInfo> = data) =>
  planChain(addr('H1'), makeWorkbook({ 0: { ...cells, H1: { formula, value: 0 } } }), udfs({ Fee: 0 }))
const opsOf = (formula: string) => plan(formula).cells.at(-1)!.ops
const n = (...values: number[]) => values.map(value => ({ kind: 'number', value }))
const range = (first: string, last: string) => ({ kind: 'range', first: addr(first), last: addr(last) })
const product = (argc: number) => ({ kind: 'sumproduct', argc })
const fee = { kind: 'call', name: 'Fee', module: 0, argc: 1 }
const refused = (reason: string) => new RegExp(`^MacroUnsupportedError \\(${reason}\\)$`)
const list = (count: number, ref = 'B1:B2') => Array(count).fill(ref).join(', ')

describe('planChain reviewed SUMPRODUCT (E13)', () => {
  it('packs each range, then counts them', () => {
    expect(opsOf('=Fee(SUMPRODUCT(B1:B2, $C$2:$C$1))')).toEqual([
      ...n(10, 20), range('B1', 'B2'), ...n(1, 3), range('C1', 'C2'), product(2), fee,
    ])
    expect(opsOf('=Fee(sumproduct(B1:C2))')).toEqual([...n(10, 1, 20, 3), range('B1', 'C2'), product(1), fee])
    expect(opsOf('=Fee(SUMPRODUCT(B1, C1))')).toEqual([...n(10), range('B1', 'B1'), ...n(1), range('C1', 'C1'), product(2), fee])
  })

  it('plans a weighted average and leaves SUM as it was', () => {
    expect(opsOf('=Fee(SUMPRODUCT(B1:B2, C1:C2) / SUM(C1:C2))')).toEqual([
      ...n(10, 20), range('B1', 'B2'), ...n(1, 3), range('C1', 'C2'), product(2),
      ...n(1, 3), { kind: '+' }, { kind: '/' }, fee,
    ])
    // A zero total is left to the ordinary division fault.
    const zero = { ...data, C1: { value: 0 }, C2: { value: 0 } }
    expect(plan('=Fee(SUMPRODUCT(B1:B2, C1:C2) / SUM(C1:C2))', zero).cells).toHaveLength(1)
  })

  it('takes 1 to 30 ranges', () => {
    expect(MAX_PRODUCT_RANGES).toBe(30)
    expect(opsOf(`=Fee(SUMPRODUCT(${list(30)}))`).at(-2)).toEqual(product(30))
    expect(() => plan(`=Fee(SUMPRODUCT(${list(31)}))`)).toThrow(refused('SUMPRODUCT arguments'))
    expect(() => plan('=Fee(SUMPRODUCT())')).toThrow(refused('SUMPRODUCT arguments'))
  })

  it('refuses unequal shapes, even with the same number of cells', () => {
    for (const args of ['B1:B2, C1:C3', 'B1:B2, B1:C1', 'B1:C2, B1:B2', 'B1:B2, C1', 'B1:B2, C1:C2, C1:C3'])
      expect(() => plan(`=Fee(SUMPRODUCT(${args}))`), args).toThrow(refused('SUMPRODUCT dimensions'))
  })

  it('refuses holes and anything that is not a plain range', () => {
    for (const args of [',', 'B1:B2,', ', B1:B2', 'B1:B2, , C1:C2', '5', 'B1:B2, 5', '"SECRET"', '(B1:B2)', '--B1:B2', 'B1:B2*C1:C2',
      '(B1:B2>5)*C1:C2', 'Fee(1)', 'SUM(B1:B2)', 'SUMPRODUCT(B1:B2)', 'B1:B2 C1:C2', 'B1:B2; C1:C2', '{1,2}', 'B:B', 'Missing'])
      expectUnsupportedNoEcho(() => plan(`=Fee(SUMPRODUCT(${args}))`), ['SECRET'], args)
  })

  it('refuses text, blanks, Booleans, dates and errors in any range', () => {
    const bad: CellInfo[] = [{ value: 'SECRET' }, { value: '7' }, { value: null }, { value: true }, { value: 45000, date: true },
      { value: '#N/A', error: true }, { value: Infinity }, { value: NaN }]
    for (const ref of ['B1', 'B2', 'C2']) for (const cell of bad)
      expectUnsupportedNoEcho(() => plan('=Fee(SUMPRODUCT(B1:B2, C1:C2))', { ...data, [ref]: cell }), ['SECRET'], `${ref} ${String(cell.value)}`)
    expectUnsupportedNoEcho(() => plan('=Fee(SUMPRODUCT(B1:B2, C3:C4))'), [], 'cell outside the data')
  })

  it('refuses every prefixed name', () => {
    for (const name of ['_xlfn.SUMPRODUCT', '_XLFN.SUMPRODUCT', '_xlfn._xlws.SUMPRODUCT']) {
      const read = makeWorkbook({ 0: { ...data, H1: { formula: `=Fee(${name}(B1:B2))`, value: 0 } } })
      expect(() => planChain(addr('H1'), read, () => 0), name).toThrow(refused('function'))
    }
  })

  it('does not count as the VBA function a chain needs, or as a range argument', () => {
    const read = makeWorkbook({ 0: { ...data, H1: { formula: '=SUMPRODUCT(B1:B2, C1:C2)', value: 0 } } })
    expect(() => planChain(addr('H1'), read, () => 0)).toThrow(refused('no UDF in chain'))
    const nested = makeWorkbook({ 0: { ...data, H1: { formula: '=Score(SUMPRODUCT(B1:B2))', value: 0 } } })
    expectUnsupportedNoEcho(() => planChain(addr('H1'), nested, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
  })

  it('keeps formula precedents, other sheets, names and tables in the review', () => {
    const read = makeWorkbook({
      0: { B1: { value: 1 }, B2: { formula: '=Fee(B1)', value: 0 }, H1: {
        formula: "=SUMPRODUCT(Rates, 'Order Lines'!$A$1:$A$2, Orders[Amount]) / SUM(Rates)", value: 0,
      } },
      1: { A1: { value: 2 }, A2: { value: 4 } },
      2: { B2: { value: 100 }, B3: { value: 200 } },
    })
    const chain = planChain(addr('H1'), read, udfs({ Fee: 0 }), names({ Rates: rect('B1', 'B2') }), undefined, sheetMap({ 'Order Lines': 1 }),
      tables({ Orders: { Amount: rect('B2', 'B3', 2) } }))
    expect(chain.cells.map(item => item.cell)).toEqual([addr('B2'), addr('H1')])
    expect(chain.cells[1]!.ops).toEqual([
      ...n(1), { kind: 'ref', index: 0 }, range('B1', 'B2'),
      ...n(2, 4), { kind: 'range', first: addr('A1', 1), last: addr('A2', 1) },
      ...n(100, 200), { kind: 'range', first: addr('B2', 2), last: addr('B3', 2) },
      product(3), ...n(1), { kind: 'ref', index: 0 }, { kind: '+' }, { kind: '/' },
    ])
    expect(chain.externalInputs).toEqual([addr('A1', 1), addr('A2', 1), addr('B2', 2), addr('B3', 2)])
    expect(chain.tableInputs).toEqual([{ name: 'Orders', column: 'Amount', ...rect('B2', 'B3', 2) }])
  })

  it('shares the call, cycle and size limits, before reading a refused range', () => {
    const many = (count: number) => '=Fee(1) + ' + Array(count).fill('SUMPRODUCT(B1:B2)').join(' + ')
    expect(plan(many(chainLimits.calls - 1)).cells).toHaveLength(1)
    expect(() => plan(many(chainLimits.calls))).toThrow(/^MacroLimitError \(UDF calls\)$/)
    expect(() => plan('=Fee(SUMPRODUCT(C1:C1, H1:H1))')).toThrow(refused('formula cycle'))
    for (const [args, error] of [
      [`B1:B${chainLimits.rangeCells + 1}`, /^MacroLimitError \(range cells\)$/],
      ['A1:A2, B1:B50', refused('SUMPRODUCT dimensions')],
      ['A1:A1024, B1:B1024', /^MacroLimitError \(total ops\)$/],
    ] as const) {
      const read = vi.fn((cell: Address): CellInfo => cell.col === 7 ? { formula: `=Fee(SUMPRODUCT(${args}))`, value: 0 } : { value: 1 })
      expect(() => planChain(addr('H1'), read, udfs({ Fee: 0 })), args).toThrow(error)
      expect(read.mock.calls.some(([cell]) => cell.col === 1), args).toBe(false)
    }
  })
})
