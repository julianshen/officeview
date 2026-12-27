import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { addr, expectUnsupportedNoEcho, makeWorkbook, names, rangeArgs, rect, sheetMap, tables, udfs } from './helpers/vba-lookup-plan'

const data: Record<string, CellInfo> = {
  A1: { value: 'SKU-1' }, A2: { value: 'SKU-2' },
  B1: { value: 10 }, B2: { value: 20 },
  C1: { value: 1 }, C2: { value: 2 }, C3: { value: 3 },
  D1: { value: 'sku-2' }, D2: { value: 20 },
}
const plan = (formula: string, cells: Record<string, CellInfo> = data) =>
  planChain(addr('H1'), makeWorkbook({ 0: { ...cells, H1: { formula, value: 0 } } }), udfs({ Fee: 0 }))
const opsOf = (formula: string) => plan(formula).cells.at(-1)!.ops
const n = (...values: number[]) => values.map(value => ({ kind: 'number', value }))
const text = (...values: string[]) => values.map(value => ({ kind: 'lookupText', value }))
const range = (first: string, last: string) => ({ kind: 'range', first: addr(first), last: addr(last) })
const fee = { kind: 'call', name: 'Fee', module: 0, argc: 1 }
const index = (argc: number) => ({ kind: 'index', argc })
const refused = (reason: string) => new RegExp(`^MacroUnsupportedError \\(${reason}\\)$`)
const badCells: CellInfo[] = [{ value: null }, { value: true }, { value: 45000, date: true }, { value: '#N/A', error: true }]

describe('planChain reviewed INDEX (E12)', () => {
  it('plans the range, then one or two positions', () => {
    expect(opsOf('=Fee(INDEX(B1:C2, 2, 1))')).toEqual([...n(10, 1, 20, 2), range('B1', 'C2'), ...n(2, 1), index(3), fee])
    expect(opsOf('=Fee(index($C$3:$C$1, 3))')).toEqual([...n(1, 2, 3), range('C1', 'C3'), ...n(3), index(2), fee])
  })

  it('takes numeric expressions, a nested MATCH and a function result as positions', () => {
    expect(opsOf('=Fee(INDEX(B1:C2, MATCH(D1, A1:A2, 0), C1 + 1))')).toEqual([
      ...n(10, 1, 20, 2), range('B1', 'C2'),
      { kind: 'lookupText', value: 'sku-2', cell: addr('D1') }, ...text('SKU-1', 'SKU-2'), range('A1', 'A2'), { kind: 'match' },
      ...n(1, 1), { kind: '+' }, index(3), fee,
    ])
    expect(opsOf('=INDEX(B1:B2, Fee(1)) * 2')).toEqual([...n(10, 20), range('B1', 'B2'), ...n(1), fee, index(2), ...n(2), { kind: '*' }])
  })

  it('needs a column unless the range has one column', () => {
    for (const area of ['B1:C2', 'B1:C1']) expect(() => plan(`=Fee(INDEX(${area}, 1))`), area).toThrow(refused('INDEX column'))
    expect(opsOf('=Fee(INDEX(B1, 1))').at(-2)).toEqual(index(2))
  })

  it('refuses holes, bad arities and operands that are not a numeric range', () => {
    for (const args of ['', 'B1:B2', 'B1:B2,', 'B1:B2, ,1', 'B1:B2, 1,', 'B1:B2, 1, 1, 1', ', 1', '5, 1', '(B1:B2), 1', 'SUM(B1:B2), 1',
      'B1:B2, "SKU-1"', 'B1:B2, D1', 'B1:B2, C1:C2', 'A1:A2, 1', 'A1:B2, 1, 2', '(B1:B2,C1:C2), 1, 1, 1'])
      expectUnsupportedNoEcho(() => plan(`=Fee(INDEX(${args}))`), ['SKU'], args)
  })
})

describe('planChain reviewed XLOOKUP (E12)', () => {
  const xlookup = (args: string) => opsOf(`=Fee(XLOOKUP(${args}))`).at(-2)

  it('plans the key and both vectors, for text and numbers, down or across', () => {
    expect(opsOf('=Fee(XLOOKUP(D1, A1:A2, B1:B2))')).toEqual([
      { kind: 'lookupText', value: 'sku-2', cell: addr('D1') }, ...text('SKU-1', 'SKU-2'), range('A1', 'A2'),
      ...n(10, 20), range('B1', 'B2'), { kind: 'xlookup' }, fee,
    ])
    expect(opsOf('=Fee(xlookup(C1 + 9, B1:C1, B2:C2))')).toEqual([
      ...n(1, 9), { kind: '+' }, ...n(10, 1), range('B1', 'C1'), ...n(20, 2), range('B2', 'C2'), { kind: 'xlookup' }, fee,
    ])
  })

  it('folds a signed decimal fallback and drops the checked modes', () => {
    expect(xlookup('D2, B1:B2, C1:C2')).not.toHaveProperty('fallback')
    for (const [literal, fallback] of [['0', 0], ['-1', -1], ['- 2.5', -2.5], ['+3', 3], ['.5', 0.5]] as const)
      for (const modes of ['', ', 0', ', 0 , 1 ']) {
        const args = `D2, B1:B2, C1:C2, ${literal}${modes}`
        expect(xlookup(args), args).toStrictEqual({ kind: 'xlookup', fallback })
      }
    expect(xlookup('D2, B1:B2, C1:C2, -0')).toStrictEqual({ kind: 'xlookup', fallback: 0 })
  })

  it('refuses fallback expressions, other modes, holes and bad arities', () => {
    for (const fallback of ['1+1', '--1', '-', '(1)', '1%', '1e5', '1.', 'C1', '"none"', 'Fee(1)', 'TRUE', '9007199254740992'])
      expectUnsupportedNoEcho(() => plan(`=Fee(XLOOKUP(D2, B1:B2, C1:C2, ${fallback}))`), ['none'], fallback)
    for (const mode of ['1', '-1', '2', '00', '0.0', '-0', 'FALSE', 'C1', '0+0', '(0)'])
      expect(() => plan(`=Fee(XLOOKUP(D2, B1:B2, C1:C2, 0, ${mode}))`), mode).toThrow(refused('XLOOKUP mode'))
    for (const search of ['-1', '2', '-2', '0', '01', '1.0', 'TRUE', 'C1', '1, 1'])
      expect(() => plan(`=Fee(XLOOKUP(D2, B1:B2, C1:C2, 0, 0, ${search}))`), search).toThrow(refused('XLOOKUP search'))
    for (const args of ['', 'D2', 'D2, B1:B2', 'D2, B1:B2,', ', B1:B2, C1:C2', 'D2, , C1:C2', 'D2, B1:B2, C1:C2,', 'D2, B1:B2, C1:C2, , 0',
      'D2, B1:B2, C1:C2, 0,', 'D2, B1:B2, C1:C2, 0, , 1', 'D2, B1:B2, C1:C2, 0, 0,'])
      expectUnsupportedNoEcho(() => plan(`=Fee(XLOOKUP(${args}))`), [], args)
  })

  it('refuses rectangles, unequal vectors and mixed types', () => {
    expect(() => plan('=Fee(XLOOKUP(1, B1:C2, B1:C2))')).toThrow(refused('XLOOKUP vector'))
    for (const args of ['1, C1:C3, B1:B2', '1, B1:C1, B1:B2', '1, B1:B2, B1:C2'])
      expect(() => plan(`=Fee(XLOOKUP(${args}))`), args).toThrow(/^MacroUnsupportedError \(XLOOKUP (dimensions|vector)\)$/)
    for (const args of ['"SKU-1", B1:B2, C1:C2', '1, A1:A2, B1:B2', '1, B1:B2, A1:A2', '"SKU*", A1:A2, B1:B2', '(D1), A1:A2, B1:B2', '1, 5, B1'])
      expectUnsupportedNoEcho(() => plan(`=Fee(XLOOKUP(${args}))`), ['SKU'], args)
  })
})

describe('planChain INDEX and XLOOKUP shared safeguards (E12)', () => {
  it('accepts the saved prefix for XLOOKUP only', () => {
    const plain = opsOf('=Fee(XLOOKUP(D1, A1:A2, B1:B2))')
    for (const prefix of ['_xlfn.', '_XLFN.']) expect(opsOf(`=Fee(${prefix}XLOOKUP(D1, A1:A2, B1:B2))`)).toEqual(plain)
    for (const call of ['_xlfn.INDEX(B1:B2, 1)', '_xlfn._xlws.XLOOKUP(D1, A1:A2, B1:B2)', '_xlfn.XLOOKUP.(D1, A1:A2, B1:B2)', '_xlfn.XMATCH(D1, A1:A2)']) {
      const cells = { ...data, H1: { formula: `=Fee(${call})`, value: 0 } }
      expect(() => planChain(addr('H1'), makeWorkbook({ 0: cells }), () => 0), call).toThrow(refused('function'))
    }
  })

  it('does not count either as the VBA function a chain needs, or as a range argument', () => {
    for (const call of ['INDEX(B1:B2, 1)', 'XLOOKUP(10, B1:B2, C1:C2)', '_xlfn.XLOOKUP(10, B1:B2, C1:C2)']) {
      const read = makeWorkbook({ 0: { ...data, H1: { formula: `=${call}`, value: 0 } } })
      expect(() => planChain(addr('H1'), read, () => 0), call).toThrow(refused('no UDF in chain'))
      const nested = makeWorkbook({ 0: { ...data, H1: { formula: `=Score(${call})`, value: 0 } } })
      expectUnsupportedNoEcho(() => planChain(addr('H1'), nested, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })), [], call)
    }
  })

  it('checks every cell, including ones that are not picked', () => {
    for (const cell of badCells) {
      const label = JSON.stringify(cell)
      expectUnsupportedNoEcho(() => plan('=Fee(INDEX(B1:C2, 1, 1))', { ...data, C2: cell }), [], label)
      for (const ref of ['A2', 'B2'])
        expectUnsupportedNoEcho(() => plan('=Fee(XLOOKUP("SKU-1", A1:A2, B1:B2))', { ...data, [ref]: cell }), ['SKU'], `${ref} ${label}`)
      expectUnsupportedNoEcho(() => plan('=Fee(XLOOKUP(10, B1:B2, C1:C2))', { ...data, B2: cell }), [], label)
    }
    expectUnsupportedNoEcho(() => plan('=Fee(XLOOKUP("SKU-1", A1:A2, B1:B2))', { ...data, A2: { formula: '="SECRET"', value: 'SECRET' } }), ['SECRET'])
  })

  it('keeps formula precedents, other sheets, names and tables in the review', () => {
    const read = makeWorkbook({
      0: { B1: { value: 1 }, B2: { formula: '=B1 * 2', value: 0 }, G1: { value: 'SKU-1' }, H1: {
        formula: "=Fee(XLOOKUP(KeyName, Orders[Sku], Orders[Amount], -1) + INDEX(B1:B2, 'Limits'!$A$1))", value: 0,
      } },
      1: { A1: { value: 2 } },
      2: { A2: { value: 'SKU-1' }, B2: { value: 100 } },
    })
    const chain = planChain(addr('H1'), read, udfs({ Fee: 0 }), names({ KeyName: rect('G1') }), undefined, sheetMap({ Limits: 1 }),
      tables({ Orders: { Sku: rect('A2', 'A2', 2), Amount: rect('B2', 'B2', 2) } }))
    expect(chain.cells.map(item => item.cell)).toEqual([addr('B2'), addr('H1')])
    expect(chain.externalInputs).toEqual([addr('A2', 2), addr('B2', 2), addr('A1', 1)])
    expect(chain.tableInputs?.map(item => item.column)).toEqual(['Sku', 'Amount'])
    expect(chain.cells[1]!.ops).toContainEqual({ kind: 'lookupText', value: 'SKU-1', cell: addr('G1') })
    expect(chain.cells[1]!.ops).toContainEqual({ kind: 'ref', index: 0 })
  })

  it('shares the call, cycle and size limits, before reading a refused range', () => {
    for (const call of ['INDEX(B1:B2, 1)', 'XLOOKUP(10, B1:B2, C1:C2)']) {
      const many = (count: number) => '=Fee(1) + ' + Array(count).fill(call).join(' + ')
      expect(plan(many(chainLimits.calls - 1)).cells).toHaveLength(1)
      expect(() => plan(many(chainLimits.calls)), call).toThrow(/^MacroLimitError \(UDF calls\)$/)
    }
    expect(() => plan('=Fee(INDEX(H1:H1, 1))')).toThrow(refused('formula cycle'))
    expect(() => plan('=Fee(XLOOKUP(1, C1:C1, H1:H1))')).toThrow(refused('formula cycle'))
    for (const [call, error] of [
      [`INDEX(B1:B${chainLimits.rangeCells + 1}, 1)`, /^MacroLimitError \(range cells\)$/],
      [`XLOOKUP(1, B1:B${chainLimits.rangeCells + 1}, C1:C2)`, /^MacroLimitError \(range cells\)$/],
      ['XLOOKUP(1, A1:A2, B1:B50)', refused('XLOOKUP dimensions')],
      ['XLOOKUP(1, A1:A1024, B1:B1024)', /^MacroLimitError \(total ops\)$/],
    ] as const) {
      const read = vi.fn((cell: Address): CellInfo => cell.col === 7 ? { formula: `=Fee(${call})`, value: 0 } : { value: 1 })
      expect(() => planChain(addr('H1'), read, udfs({ Fee: 0 })), call).toThrow(error)
      expect(read.mock.calls.some(([cell]) => cell.col === 1), call).toBe(false)
    }
  })
})
