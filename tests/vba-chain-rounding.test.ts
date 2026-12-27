import { describe, expect, it } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import { chainLimits, roundingKinds, type RoundingKind } from '../src/worker/vba/wire'
import { addr, expectUnsupportedNoEcho, makeWorkbook, names, rangeArgs, rect, sheetMap, udfs } from './helpers/vba-lookup-plan'

const data: Record<string, CellInfo> = {
  A1: { value: 'SECRET' },
  B1: { value: 12.345 }, B2: { value: 20 },
  C1: { value: 2 }, C2: { value: 3 },
}
const plan = (formula: string, cells: Record<string, CellInfo> = data) =>
  planChain(addr('H1'), makeWorkbook({ 0: { ...cells, H1: { formula, value: 0 } } }), udfs({ Fee: 0 }))
const opsOf = (formula: string) => plan(formula).cells.at(-1)!.ops
const n = (...values: number[]) => values.map(value => ({ kind: 'number', value }))
const rounding = (fn: RoundingKind) => ({ kind: 'rounding', fn })
const fee = (argc = 1) => ({ kind: 'call', name: 'Fee', module: 0, argc })
const neg = { kind: 'neg' }
const refused = (reason: string) => new RegExp(`^MacroUnsupportedError \\(${reason}\\)$`)

describe('planChain reviewed ROUND, ROUNDUP and ROUNDDOWN (E14)', () => {
  it('plans the number, then the digits, in any letter case', () => {
    expect(roundingKinds).toEqual(['round', 'roundup', 'rounddown'])
    for (const fn of roundingKinds) for (const name of [fn, fn.toUpperCase(), fn[0]!.toUpperCase() + fn.slice(1)])
      expect(opsOf(`=${name}( Fee(B1) , 2 )`), name).toEqual([...n(12.345), fee(), ...n(2), rounding(fn)])
  })

  it('takes negative, cell and computed digits', () => {
    expect(opsOf('=ROUND(Fee(B1), -2)')).toEqual([...n(12.345), fee(), ...n(2), neg, rounding('round')])
    expect(opsOf('=ROUNDUP(Fee(B1), $C$1)')).toEqual([...n(12.345), fee(), ...n(2), rounding('roundup')])
    expect(opsOf('=ROUNDDOWN(B1, Fee(1) - (C1 + 1))')).toEqual([
      ...n(12.345, 1), fee(), ...n(2, 1), { kind: '+' }, { kind: '-' }, rounding('rounddown'),
    ])
    expect(opsOf('=Fee(ROUND(B1, MATCH(3, C1:C2, 0)))')).toEqual([
      ...n(12.345, 3, 2, 3), { kind: 'range', first: addr('C1'), last: addr('C2') }, { kind: 'match' }, rounding('round'), fee(),
    ])
  })

  it('leaves the size and wholeness of the digits to the worker', () => {
    for (const digits of [15, 16, 400, 1.5]) {
      expect(opsOf(`=ROUND(Fee(1), ${digits})`)).toEqual([...n(1), fee(), ...n(digits), rounding('round')])
      expect(opsOf(`=ROUND(Fee(1), -${digits})`)).toEqual([...n(1), fee(), ...n(digits), neg, rounding('round')])
    }
  })

  it('nests, and works inside arithmetic and other calls', () => {
    expect(opsOf('=ROUND(ROUNDUP(B1, 2) * SUM(C1:C2), ROUNDDOWN(1.5, 0)) / Fee(1)')).toEqual([
      ...n(12.345, 2), rounding('roundup'), ...n(2, 3), { kind: '+' }, { kind: '*' },
      ...n(1.5, 0), rounding('rounddown'), rounding('round'), ...n(1), fee(), { kind: '/' },
    ])
    expect(opsOf('=-Fee(ROUND(B1, 1), 5)')).toEqual([...n(12.345, 1), rounding('round'), ...n(5), fee(2), neg])
  })

  it('needs exactly two arguments, without holes', () => {
    for (const fn of roundingKinds) {
      for (const args of ['', ',', ', 2', 'B1,', 'B1, ', ',,'])
        expect(() => plan(`=Fee(${fn}(${args}))`), `${fn}(${args})`).toThrow(refused('missing argument'))
      for (const args of ['B1', 'B1, 2, 3', 'B1, 2,', 'B1; 2', 'B1 2'])
        expect(() => plan(`=Fee(${fn}(${args}))`), `${fn}(${args})`).toThrow(refused(`${fn.toUpperCase()} arguments`))
    }
    for (const formula of ['=Fee(1) + ROUND(B1, 2', '=Fee(1) + ROUND(B1', '=Fee(1) + ROUND(', '=Fee(1) + ROUND (B1, 2)', '=Fee(1) + ROUND'])
      expectUnsupportedNoEcho(() => plan(formula), [], formula)
  })

  it('refuses ranges, text, Booleans and other non-numeric operands in either place', () => {
    const bad = ['B1:B2', '(B1:B2)', 'B:B', '"SECRET"', '"2"', 'TRUE', '{1,2}', '+2', 'A1', 'Missing', 'D9', '50%', '2^2', 'B1>2']
    for (const fn of roundingKinds) for (const operand of bad) {
      expectUnsupportedNoEcho(() => plan(`=Fee(${fn}(${operand}, 2))`), ['SECRET'], `${fn} number ${operand}`)
      expectUnsupportedNoEcho(() => plan(`=Fee(${fn}(B1, ${operand}))`), ['SECRET'], `${fn} digits ${operand}`)
    }
    const cells: CellInfo[] = [{ value: 'SECRET' }, { value: '2' }, { value: null }, { value: true }, { value: '#N/A', error: true }, { value: NaN }]
    for (const ref of ['B1', 'C1']) for (const cell of cells)
      expectUnsupportedNoEcho(() => plan('=Fee(ROUND(B1, C1))', { ...data, [ref]: cell }), ['SECRET'], `${ref} ${String(cell.value)}`)
  })

  it('refuses named ranges and range arguments, but takes a one-cell name', () => {
    const run = (formula: string, isRange?: ReturnType<typeof rangeArgs>) => planChain(
      addr('H1'), makeWorkbook({ 0: { ...data, H1: { formula, value: 0 } } }), udfs({ Fee: 0, Score: 0 }),
      names({ Rates: rect('B1', 'B2'), Places: rect('C1') }), isRange)
    expect(run('=ROUND(Fee(1), Places)').cells[0]!.ops).toEqual([...n(1), fee(), ...n(2), rounding('round')])
    for (const formula of ['=Fee(ROUND(Rates, 2))', '=Fee(ROUND(B1, Rates))']) expectUnsupportedNoEcho(() => run(formula), ['Rates'], formula)
    expectUnsupportedNoEcho(() => run('=Score(ROUND(B1, 2))', rangeArgs({ Score: [0] })))
  })

  it('refuses prefixed and similar names, even with a permissive resolver for prefixes', () => {
    for (const fn of roundingKinds) for (const name of [`_xlfn.${fn}`, `_XLFN.${fn.toUpperCase()}`, `_xlfn._xlws.${fn}`]) {
      const read = makeWorkbook({ 0: { ...data, H1: { formula: `=Fee(1) + ${name}(B1, 2)`, value: 0 } } })
      expect(() => planChain(addr('H1'), read, () => 0), name).toThrow(refused('function'))
    }
    for (const name of ['MROUND', 'ROUNDED', 'ROUND.UP']) expect(() => plan(`=Fee(1) + ${name}(B1, 2)`), name).toThrow(refused('function'))
  })

  it('is always the Excel function and never the VBA function a chain needs', () => {
    for (const fn of roundingKinds) {
      const read = makeWorkbook({ 0: { ...data, H1: { formula: `=${fn}(B1, 2)`, value: 0 } } })
      expect(() => planChain(addr('H1'), read, () => 0), fn).toThrow(refused('no UDF in chain'))
    }
  })

  it('keeps formula precedents, other sheets and cycles in the review', () => {
    const read = makeWorkbook({
      0: { B1: { value: 7 }, B2: { formula: '=Fee(B1)', value: 0 }, H1: { formula: "=ROUND(B2, 'Order Lines'!$A$1)", value: 0 } },
      1: { A1: { value: 1 } },
    })
    const chain = planChain(addr('H1'), read, udfs({ Fee: 0 }), undefined, undefined, sheetMap({ 'Order Lines': 1 }))
    expect(chain.cells.map(item => item.cell)).toEqual([addr('B2'), addr('H1')])
    expect(chain.cells[1]!.ops).toEqual([{ kind: 'ref', index: 0 }, ...n(1), rounding('round')])
    expect(chain.externalInputs).toEqual([addr('A1', 1)])
    expect(() => plan('=Fee(ROUND(B1, H1))')).toThrow(refused('formula cycle'))
  })

  it('counts every rounding toward the call, depth and operation limits', () => {
    for (const fn of roundingKinds) {
      const many = (count: number) => '=Fee(1) + ' + Array(count).fill(`${fn}(1, 0)`).join(' + ')
      expect(plan(many(chainLimits.calls - 1)).cells).toHaveLength(1)
      expect(() => plan(many(chainLimits.calls))).toThrow(/^MacroLimitError \(UDF calls\)$/)
    }
    const nested = (count: number) => '=' + 'ROUND('.repeat(count) + 'Fee(1)' + ', 0)'.repeat(count)
    expect(opsOf(nested(30))).toHaveLength(62)
    expect(() => plan(nested(32))).toThrow(/^MacroLimitError \(/)
    // 1 + Fee + (terms - 1) * 2 + digits + rounding.
    const long = (terms: number) => '=ROUND(Fee(1)' + '+1'.repeat(terms - 1) + ', 0)'
    expect(opsOf(long(chainLimits.ops / 2 - 1))).toHaveLength(chainLimits.ops)
    expect(() => plan(long(chainLimits.ops / 2))).toThrow(/^MacroLimitError \(total ops\)$/)
  })
})
