import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { addr, expectUnsupportedNoEcho, makeWorkbook, names, rangeArgs, rect, sheetMap, tables, udfs } from './helpers/vba-lookup-plan'

const IFS = ['AVERAGEIFS', 'MINIFS', 'MAXIFS'] as const
const data: Record<string, CellInfo> = {
  A1: { value: 'East' }, A2: { value: 'West' },
  B1: { value: 10 }, B2: { value: 20 },
  C1: { value: 1 }, C2: { value: 2 }, C3: { value: 3 },
  D1: { value: 'east' }, D2: { value: '>5' }, D3: { value: '<>West' },
}
const plan = (formula: string, cells: Record<string, CellInfo> = data) =>
  planChain(addr('H1'), makeWorkbook({ 0: { ...cells, H1: { formula, value: 0 } } }), udfs({ Fee: 0 }))
const opsOf = (formula: string) => plan(formula).cells.at(-1)!.ops
const n = (...values: number[]) => values.map(value => ({ kind: 'number', value }))
const text = (...values: string[]) => values.map(value => ({ kind: 'lookupText', value }))
const range = (first: string, last: string) => ({ kind: 'range', first: addr(first), last: addr(last) })
const fee = { kind: 'call', name: 'Fee', module: 0, argc: 1 }

describe('planChain reviewed AVERAGEIF/AVERAGEIFS/MINIFS/MAXIFS (E11)', () => {
  it('plans AVERAGEIF with and without its average range', () => {
    expect(opsOf('=Fee(AVERAGEIF(B1:B2, D2))')).toEqual([
      ...n(10, 20), range('B1', 'B2'), { kind: 'lookupText', value: '>5', cell: addr('D2') },
      { kind: 'aggregate', fn: 'averageif', argc: 2 }, fee,
    ])
    expect(opsOf('=Fee(averageif($A$2:$A$1, "east", B1:B2))')).toEqual([
      ...text('East', 'West'), range('A1', 'A2'), ...text('east'), ...n(10, 20), range('B1', 'B2'),
      { kind: 'aggregate', fn: 'averageif', argc: 3 }, fee,
    ])
  })

  it.each(IFS)('plans %s with its value range first and up to 8 pairs', name => {
    const fn = name.toLowerCase()
    expect(opsOf(`=Fee(${name}(B1:B2, A1:A2, D3, C1:C2, ">=1"))`)).toEqual([
      ...n(10, 20), range('B1', 'B2'),
      ...text('East', 'West'), range('A1', 'A2'), { kind: 'lookupText', value: '<>West', cell: addr('D3') },
      ...n(1, 2), range('C1', 'C2'), ...text('>=1'),
      { kind: 'aggregate', fn, argc: 5 }, fee,
    ])
    const pairs = (count: number) => Array(count).fill('A1:A2, D1').join(', ')
    expect(opsOf(`=Fee(${name}(B1:B2, ${pairs(8)}))`).at(-2)).toEqual({ kind: 'aggregate', fn, argc: 17 })
    expect(() => plan(`=Fee(${name}(B1:B2, ${pairs(9)}))`)).toThrow(/^MacroUnsupportedError \(aggregate arguments\)$/)
  })

  it('accepts the saved prefix for MINIFS and MAXIFS only', () => {
    for (const name of ['MINIFS', 'MAXIFS']) {
      const plain = opsOf(`=Fee(${name}(B1:B2, A1:A2, "east"))`)
      for (const prefix of ['_xlfn.', '_XLFN.']) expect(opsOf(`=Fee(${prefix}${name}(B1:B2, A1:A2, "east"))`)).toEqual(plain)
    }
    // Refused even when the resolver would accept any name.
    const anyName = () => 0
    for (const name of ['_xlfn.SUMIFS', '_xlfn.SUMIF', '_xlfn.COUNTIFS', '_xlfn.AVERAGEIF', '_xlfn.AVERAGEIFS', '_xlfn.Fee',
      '_xlfn.SUM', '_xlfn.MATCH', '_xlfn._xlws.MINIFS', '_xlfn._xlfn.MINIFS', '_xlfn.MINIFS.', '_xlfn.MINIF']) {
      const cells = { ...data, H1: { formula: `=Fee(${name}(B1:B2, A1:A2, "east"))`, value: 0 } }
      expect(() => planChain(addr('H1'), makeWorkbook({ 0: cells }), anyName), name).toThrow(/^MacroUnsupportedError \(function\)$/)
    }
    for (const name of ['xlfn.MINIFS', '_xlfnMINIFS', '_xlfn.$MINIFS', '_xlfn. MINIFS', '_xlfn.MINIFS ', '_xlfn!MINIFS', '@MINIFS'])
      expectUnsupportedNoEcho(() => plan(`=Fee(${name}(B1:B2, A1:A2, "east"))`), ['east'], name)
  })

  it('does not count an aggregate as the VBA function a chain needs', () => {
    for (const formula of ['=AVERAGEIF(B1:B2, 10)', ...IFS.map(name => `=${name}(B1:B2, C1:C2, 1)`), '=_xlfn.MAXIFS(B1:B2, C1:C2, 1)'])
      expect(() => planChain(addr('H1'), makeWorkbook({ 0: { ...data, H1: { formula, value: 0 } } }), () => 0), formula)
        .toThrow(/^MacroUnsupportedError \(no UDF in chain\)$/)
  })

  it('refuses bad arities, types and shapes', () => {
    const arity = ['AVERAGEIF()', 'AVERAGEIF(B1:B2)', 'AVERAGEIF(B1:B2, 1, C1:C2, 1)', 'AVERAGEIF(B1:B2, )', 'AVERAGEIF(B1:B2, 1, )',
      ...IFS.flatMap(name => [`${name}()`, `${name}(B1:B2)`, `${name}(B1:B2, C1:C2)`, `${name}(B1:B2, C1:C2, 1, C1:C2)`])]
    const types = ['AVERAGEIF(A1:A2, "east")', 'AVERAGEIF(A1:A2, "east", A1:A2)', 'AVERAGEIF(B1:B2, "east")', 'AVERAGEIF(A1:A2, 1, B1:B2)',
      'AVERAGEIF(A1:A2, "*", B1:B2)', 'AVERAGEIF(B1:B2, (D2))', 'AVERAGEIF(1, 1)',
      ...IFS.flatMap(name => [`${name}(A1:A2, B1:B2, 10)`, `${name}(B1:B2, A1:A2, 10)`, `${name}(B1:B2, C1:C2, "east")`,
        `${name}(B1:B2, A1:A2, ">east")`, `${name}(5, A1:A2, "east")`, `${name}(B1:B2, SUM(B1:B2), 1)`])]
    for (const text of [...arity, ...types]) expectUnsupportedNoEcho(() => plan(`=Fee(${text})`), ['east', 'East'], text)
    for (const text of ['AVERAGEIF(B1:B2, 1, C1:C3)', 'AVERAGEIF(B1:C1, 1, B1:B2)', ...IFS.map(name => `${name}(B1:B2, C1:C3, 1)`)])
      expect(() => plan(`=Fee(${text})`), text).toThrow(/^MacroUnsupportedError \(aggregate dimensions\)$/)
    const score = (formula: string) => planChain(addr('H1'), makeWorkbook({ 0: { ...data, H1: { formula, value: 0 } } }),
      udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }))
    expectUnsupportedNoEcho(() => score('=Score(AVERAGEIF(B1:B2, 10))'))
  })

  it.each(['AVERAGEIF(A1:A2, "east", B1:B2)', ...IFS.map(name => `${name}(B1:B2, A1:A2, "east")`)])(
    'checks every value and criterion cell of %s, even without a match', text => {
      const bad: CellInfo[] = [{ value: null }, { value: true }, { value: 45000, date: true }, { value: '#N/A', error: true }]
      for (const ref of ['A2', 'B2']) for (const cell of bad)
        expectUnsupportedNoEcho(() => plan(`=Fee(${text})`, { ...data, [ref]: cell }), ['east'], `${ref} ${JSON.stringify(cell)}`)
      expectUnsupportedNoEcho(() => plan(`=Fee(${text})`, { ...data, A2: { value: 5 } }))
      expectUnsupportedNoEcho(() => plan(`=Fee(${text})`, { ...data, B2: { value: 'SECRET' } }), ['SECRET'])
    })

  it('keeps formula precedents, other sheets, names and tables in the review', () => {
    const read = makeWorkbook({
      0: { B1: { value: 1 }, B2: { formula: '=B1 * 2', value: 0 }, H1: {
        formula: "=Fee(_xlfn.MAXIFS(Orders[Amount], Orders[Sku], KeyName) + AVERAGEIF(B1:B2, 'Limits'!$A$1))", value: 0,
      }, G1: { value: 'SKU-1' } },
      1: { A1: { value: '>0' } },
      2: { A2: { value: 'SKU-1' }, B2: { value: 100 } },
    })
    const chain = planChain(addr('H1'), read, udfs({ Fee: 0 }), names({ KeyName: rect('G1') }), undefined, sheetMap({ Limits: 1 }),
      tables({ Orders: { Sku: rect('A2', 'A2', 2), Amount: rect('B2', 'B2', 2) } }))
    expect(chain.cells.map(item => item.cell)).toEqual([addr('B2'), addr('H1')])
    expect(chain.externalInputs).toEqual([addr('B2', 2), addr('A2', 2), addr('A1', 1)])
    expect(chain.tableInputs?.map(item => item.column)).toEqual(['Amount', 'Sku'])
    expect(chain.cells[1]!.ops).toContainEqual({ kind: 'lookupText', value: 'SKU-1', cell: addr('G1') })
  })

  it('shares the call, cycle and size limits, before reading a mismatched range', () => {
    const many = (count: number) => '=Fee(1) + ' + Array(count).fill('AVERAGEIF(B1:B2, 10)').join(' + ')
    expect(plan(many(chainLimits.calls - 1)).cells).toHaveLength(1)
    expect(() => plan(many(chainLimits.calls))).toThrow(/^MacroLimitError \(UDF calls\)$/)
    expect(() => plan('=Fee(MINIFS(H1:H1, C1:C1, 1))')).toThrow(/^MacroUnsupportedError \(formula cycle\)$/)
    for (const [text, error] of [
      [`MAXIFS(A1:A${chainLimits.rangeCells + 1}, B1:B2, 1)`, /^MacroLimitError \(range cells\)$/],
      ['MAXIFS(A1:A2, B1:B50, 1)', /^MacroUnsupportedError \(aggregate dimensions\)$/],
      ['AVERAGEIF(A1:A2, 1, B1:B50)', /^MacroUnsupportedError \(aggregate dimensions\)$/],
      ['MINIFS(A1:A1024, B1:B1024, 1)', /^MacroLimitError \(total ops\)$/],
    ] as const) {
      const read = vi.fn((cell: Address): CellInfo => cell.col === 7 ? { formula: `=Fee(${text})`, value: 0 } : { value: 1 })
      expect(() => planChain(addr('H1'), read, udfs({ Fee: 0 })), text).toThrow(error)
      expect(read.mock.calls.some(([cell]) => cell.col === 1), text).toBe(false)
    }
  })
})
