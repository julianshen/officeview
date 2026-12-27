import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo, type NamedRange } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { MAX_COLS, MAX_ROWS } from '../src/xlsx/view/coordinates'
import { addr, expectUnsupportedNoEcho, makeSheet, names, rect, udfs } from './helpers/vba-chain'

function rangeArgs(spec: Record<string, readonly number[]>) {
  const lower = new Map(Object.entries(spec).map(([k, v]) => [k.toLowerCase(), new Set(v)]))
  return (_mod: number, name: string, index: number) => lower.get(name.toLowerCase())?.has(index) ?? false
}

describe('planChain ByVal Range arguments', () => {
  it('plans A1 single-cell and rectangle range arguments in row-major order with module 0 and passes exact isRange args', () => {
    const read = makeSheet({
      A1: { value: 10 },
      B1: { value: 20 },
      A2: { value: 30 },
      B2: { value: 40 },
      C1: { value: 5 },
      D1: { formula: '=Score($A$1:B$2, $C$1, 2) + SUM(A1:B1)', value: 0 },
    })
    const isRangeSpy = vi.fn((mod: number, name: string, index: number) =>
      mod === 0 && name === 'Score' && (index === 0 || index === 1))

    const chain = planChain(addr('D1'), read, udfs({ Score: 0 }), undefined, isRangeSpy)

    expect(isRangeSpy.mock.calls).toEqual([
      [0, 'Score', 0],
      [0, 'Score', 1],
      [0, 'Score', 2],
    ])
    expect(chain).toEqual({
      cells: [{
        cell: addr('D1'),
        ops: [
          { kind: 'number', value: 10 },
          { kind: 'number', value: 20 },
          { kind: 'number', value: 30 },
          { kind: 'number', value: 40 },
          { kind: 'range', first: addr('A1'), last: addr('B2') },
          { kind: 'number', value: 5 },
          { kind: 'range', first: addr('C1'), last: addr('C1') },
          { kind: 'number', value: 2 },
          { kind: 'call', name: 'Score', module: 0, argc: 3 },
          { kind: 'number', value: 10 },
          { kind: 'number', value: 20 },
          { kind: '+' },
          { kind: '+', final: true },
        ],
      }],
    })
  })

  it('normalizes reversed A1 corners and emits cells in canonical row-major order', () => {
    const baseEntries: Record<string, CellInfo> = {
      A1: { value: 1 }, B1: { value: 2 },
      A2: { value: 3 }, B2: { value: 4 },
    }
    const expectedOps = [
      { kind: 'number', value: 1 },
      { kind: 'number', value: 2 },
      { kind: 'number', value: 3 },
      { kind: 'number', value: 4 },
      { kind: 'range', first: addr('A1'), last: addr('B2') },
      { kind: 'call', name: 'Total', module: 1, argc: 1 },
    ]

    for (const ref of ['$B$2:$A$1', 'B1:A2', 'A2:B1', 'b2:a1']) {
      const read = makeSheet({ ...baseEntries, C1: { formula: `=Total(${ref})`, value: 0 } })
      const chain = planChain(addr('C1'), read, udfs({ Total: 1 }), undefined, rangeArgs({ Total: [0] }))
      expect(chain.cells[0]!.ops).toEqual(expectedOps)
    }
  })

  it('accepts named single cells and rectangles via E3 callback while keeping A1 precedence', () => {
    const read = makeSheet({
      A1: { value: 11 },
      B1: { value: 22 },
      A2: { value: 33 },
      B2: { value: 44 },
      C1: { value: 99 },
      D1: { formula: '=Combine(Deposits, Principal, A1)', value: 0 },
    }, 2)
    const rangeSpy = vi.fn((name: string): NamedRange | undefined => {
      if (name === 'Deposits') return rect('A1', 'B2', 2)
      if (name === 'Principal') return rect('C1', 'C1', 2)
      if (name === 'A1') return rect('C1', 'C1', 2)
      return undefined
    })

    const chain = planChain(
      addr('D1', 2),
      read,
      udfs({ Combine: 3 }),
      rangeSpy,
      rangeArgs({ Combine: [0, 1, 2] }),
    )

    // A1 must never consult the named-range callback.
    expect(rangeSpy.mock.calls.map(([n]) => n)).toEqual(['Deposits', 'Principal'])
    expect(chain).toEqual({
      cells: [{
        cell: addr('D1', 2),
        ops: [
          { kind: 'number', value: 11 },
          { kind: 'number', value: 22 },
          { kind: 'number', value: 33 },
          { kind: 'number', value: 44 },
          { kind: 'range', first: addr('A1', 2), last: addr('B2', 2) },
          { kind: 'number', value: 99 },
          { kind: 'range', first: addr('C1', 2), last: addr('C1', 2) },
          { kind: 'number', value: 11 },
          { kind: 'range', first: addr('A1', 2), last: addr('A1', 2) },
          { kind: 'call', name: 'Combine', module: 3, argc: 3 },
        ],
      }],
    })
  })

  it('recomputes formula precedents inside range arguments, ignores stale errors, shares DAG refs, and supports nested range UDFs', () => {
    const read = makeSheet({
      A1: { value: 5 },
      A2: { formula: '=Inner(A1:A1)', value: '#NAME?', error: true },
      B1: { formula: '=A2 * 2', value: '#VALUE!', error: true },
      B2: { value: 8 },
      C1: { formula: '=Outer(A1:B2, B1:B2, OuterScalar(Inner(A1:A1) + 1))', value: 0 },
    })

    const chain = planChain(
      addr('C1'),
      read,
      udfs({ Inner: 0, Outer: 1, OuterScalar: 2 }),
      undefined,
      rangeArgs({ Inner: [0], Outer: [0, 1] }),
    )

    expect(chain.cells.map(c => c.cell)).toEqual([addr('A2'), addr('B1'), addr('C1')])
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 5 },
      { kind: 'range', first: addr('A1'), last: addr('A1') },
      { kind: 'call', name: 'Inner', module: 0, argc: 1 },
    ])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 2 },
      { kind: '*' },
    ])
    expect(chain.cells[2]!.ops).toEqual([
      { kind: 'number', value: 5 },
      { kind: 'ref', index: 1 },
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 8 },
      { kind: 'range', first: addr('A1'), last: addr('B2') },
      { kind: 'ref', index: 1 },
      { kind: 'number', value: 8 },
      { kind: 'range', first: addr('B1'), last: addr('B2') },
      { kind: 'number', value: 5 },
      { kind: 'range', first: addr('A1'), last: addr('A1') },
      { kind: 'call', name: 'Inner', module: 0, argc: 1 },
      { kind: 'number', value: 1 },
      { kind: '+' },
      { kind: 'call', name: 'OuterScalar', module: 2, argc: 1 },
      { kind: 'call', name: 'Outer', module: 1, argc: 3 },
    ])
  })

  it('refuses date-styled cells inside range arguments (non-formula, formula, and previously planned formula) while leaving scalar calls unchanged', () => {
    // Non-formula date cell in A1 range and named range
    const readScalarDate = makeSheet({
      A1: { value: 45000, date: true },
      A2: { value: 10 },
      B1: { formula: '=Score(A1:A2)', value: 0 },
      C1: { formula: '=Score(DatedRect)', value: 0 },
      D1: { formula: '=ScalarFee(A1) + SUM(A1:A2)', value: 0 },
    })
    const rng = names({ DatedRect: rect('A1', 'A2') })
    expect(() => planChain(addr('B1'), readScalarDate, udfs({ Score: 0 }), rng, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroUnsupportedError \(date cell\)$/)
    expect(() => planChain(addr('C1'), readScalarDate, udfs({ Score: 0 }), rng, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroUnsupportedError \(date cell\)$/)

    // Scalar calls and SUM remain unchanged when reading date-styled cells.
    const scalarChain = planChain(addr('D1'), readScalarDate, udfs({ ScalarFee: 0 }), rng, rangeArgs({ Score: [0] }))
    expect(scalarChain.cells).toHaveLength(1)

    // Formula cell with date: true inside range (even with stale error)
    const readFormulaDate = makeSheet({
      A1: { value: 1 },
      A2: { formula: '=ScalarFee(A1)', value: '#NAME?', error: true, date: true },
      B1: { formula: '=Score(A1:A2)', value: 0 },
    })
    expect(() => planChain(addr('B1'), readFormulaDate, udfs({ ScalarFee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroUnsupportedError \(date cell\)$/)

    // Already-planned date-styled formula cell (planned via scalar ref first, then passed inside Range arg)
    const readCachedDate = makeSheet({
      A1: { value: 1 },
      A2: { formula: '=ScalarFee(A1)', value: 45000, date: true },
      B1: { formula: '=A2 + Score(A1:A2)', value: 0 },
    })
    expect(() => planChain(addr('B1'), readCachedDate, udfs({ ScalarFee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroUnsupportedError \(date cell\)$/)
  })

  it('rejects scalar, grouped, implicit, mixture, external, and malformed arguments for Range parameters without echoing tokens', () => {
    const range = names({
      Principal: rect('A1'),
      Rate: rect('A2'),
      Deposits: rect('A1', 'A2'),
    })
    const badFormulas = [
      '=Score(1)',
      '=Score(1.5)',
      '=Score(-1)',
      '=Score(-A1)',
      '=Score(+A1)',
      '=Score(A1 + 1)',
      '=Score(A1:A2 + 1)',
      '=Score((A1))',
      '=Score((A1:A2))',
      '=Score((Deposits))',
      '=Score((A1:A2, B1:B2))',
      '=Score(A1 A2)',
      '=Score(Deposits Rate)',
      '=Score(Fee(A1))',
      '=Score(SUM(A1:A2))',
      '=Score(Deposits(1))',
      '=Score(A1(1))',
      '=Score(A1:A2#)',
      '=Score(@A1:A2)',
      '=Score("A1:A2")',
      '=Score(A:A)',
      '=Score(1:1)',
      '=Score(A1:)',
      '=Score(:A1)',
      '=Score(A1:A2:B2)',
      '=Score(Deposits:A2)',
      '=Score(A1:Deposits)',
      '=Score(Deposits:Rate)',
      '=Score(Principal:Rate)',
      '=Score(Deposits : A2)',
      '=Score(A1 : Deposits)',
      '=Score(Sheet2!A1)',
      '=Score(Sheet2!A1:A2)',
      "=Score('Sheet 2'!A1:A2)",
      '=Score([Book1]Sheet1!A1:A2)',
      '=Score(A1:Sheet2!A2)',
      '=Score(Sheet2!Deposits)',
      "=Score('Sheet 2'!Deposits)",
      '=Score([Book1]Sheet1!Deposits)',
      '=Score(Deposits[1])',
      '=Score($Deposits)',
      '=Score(TRUE)',
      '=Score(R1C1)',
      '=Score(ZZZ1)',
      '=Score(Foo.Bar)',
      '=Score(, A1)',
      '=Score(A1, )',
      '=Score(A1, , A2)',
      '=Score(UnknownSecretRange)',
    ]

    for (const formula of badFormulas) {
      const read = makeSheet({
        A1: { value: 1 },
        A2: { value: 2 },
        B1: { value: 3 },
        B2: { value: 4 },
        C1: { formula, value: 0 },
      })
      expectUnsupportedNoEcho(
        () => planChain(addr('C1'), read, udfs({ Score: 0, Fee: 1 }), range, rangeArgs({ Score: [0, 1, 2] })),
        'UnknownSecretRange',
      )
    }
  })

  it('rejects bad named-range coordinates and mismatched sheets for Range parameters', () => {
    const badRanges: NamedRange[] = [
      { first: { sheet: 1, row: 0, col: 0 }, last: { sheet: 1, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 1, row: 0, col: 0 } },
      { first: { sheet: -0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 2, col: 0 }, last: { sheet: 0, row: 1, col: 0 } },
      { first: { sheet: 0, row: 0, col: 2 }, last: { sheet: 0, row: 0, col: 1 } },
      { first: { sheet: 0, row: -1, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: MAX_ROWS, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: MAX_COLS } },
    ]
    const read = makeSheet({ A1: { value: 1 }, B1: { formula: '=Score(BadRange)', value: 0 } })
    for (const bad of badRanges) {
      expectUnsupportedNoEcho(
        () => planChain(addr('B1'), read, udfs({ Score: 0 }), () => bad, rangeArgs({ Score: [0] })),
        'BadRange',
      )
    }
  })

  it('rejects invalid non-formula leaves and cycles inside Range arguments', () => {
    const badLeaves: (CellInfo | undefined)[] = [
      undefined,
      { value: null },
      { value: '#DIV/0!', error: true },
      { value: 'abc' },
      { value: false },
      { value: Number.NaN },
    ]
    for (const leaf of badLeaves) {
      const entries: Record<string, CellInfo> = {
        A1: { value: 1 },
        B1: { formula: '=Score(A1:A2)', value: 0 },
      }
      if (leaf) entries.A2 = leaf
      expectUnsupportedNoEcho(() =>
        planChain(addr('B1'), makeSheet(entries), udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
    }

    // Direct self-cycle via Range arg
    const readSelf = makeSheet({
      A1: { value: 1 },
      A2: { formula: '=Score(A1:A2)', value: 0 },
    })
    expect(() => planChain(addr('A2'), readSelf, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // Indirect cycle through Range arg
    const readIndirect = makeSheet({
      A1: { formula: '=B1 + 1', value: 0 },
      B1: { formula: '=Score(A1:A1)', value: 0 },
    })
    expect(() => planChain(addr('B1'), readIndirect, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)
  })

  it('enforces per-argument rangeCells limit (1024) in O(1) before reading any range cells', () => {
    // Exact boundary: 1024 cells (32 x 32) passes.
    const okRead = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 40) return { formula: '=Score(A1:AF32)', value: 0 }
      return { value: 1 }
    })
    const okChain = planChain(addr('AO1'), okRead, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }))
    expect(okChain.cells[0]!.ops).toHaveLength(chainLimits.rangeCells + 2) // 1024 numbers + 1 range + 1 call
    expect(okRead).toHaveBeenCalledTimes(chainLimits.rangeCells + 1)

    // 1025 cells (A1:A1025) fails before reading ANY range cell.
    const overRead = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 1) return { formula: `=Score(A1:A${chainLimits.rangeCells + 1})`, value: 0 }
      return { value: 1 }
    })
    expect(() => planChain(addr('B1'), overRead, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroLimitError \(range cells\)$/)
    expect(overRead).toHaveBeenCalledTimes(1)

    // Full-sheet A1 and named range fail in O(1) with zero range reads.
    const hugeA1Read = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 1) return { formula: '=Score(A1:XFD1048576)', value: 0 }
      return { value: 1 }
    })
    expect(() => planChain(addr('B1'), hugeA1Read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroLimitError \(range cells\)$/)
    expect(hugeA1Read).toHaveBeenCalledTimes(1)

    const hugeNamedRead = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 1) return { formula: '=Score(HugeNamed)', value: 0 }
      return { value: 1 }
    })
    const hugeNamed: NamedRange = {
      first: { sheet: 0, row: 0, col: 0 },
      last: { sheet: 0, row: MAX_ROWS - 1, col: MAX_COLS - 1 },
    }
    expect(() => planChain(addr('B1'), hugeNamedRead, udfs({ Score: 0 }), () => hugeNamed, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroLimitError \(range cells\)$/)
    expect(hugeNamedRead).toHaveBeenCalledTimes(1)
  })

  it('enforces cumulative 2048 total ops precharge across multiple Range arguments before reading an overflowing range', () => {
    // Arg 0: 1024 cells -> 1025 ops. Arg 1: 1021 cells -> 1022 ops. Call -> 1 op. Total = 2048 (exact max).
    const okRead = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 2) return { formula: '=Pair(A1:A1024, B1:B1021)', value: 0 }
      return { value: 1 }
    })
    const okChain = planChain(addr('C1'), okRead, udfs({ Pair: 0 }), undefined, rangeArgs({ Pair: [0, 1] }))
    expect(okChain.cells[0]!.ops).toHaveLength(chainLimits.ops)

    // Arg 0: 1024 cells -> 1025 ops. Arg 1: 1024 cells -> needs 1025 -> 2050 > 2048 -> fails BEFORE reading col B!
    const prechargeRead = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 2) return { formula: '=Pair(A1:A1024, B1:B1024)', value: 0 }
      return { value: 1 }
    })
    expect(() => planChain(addr('C1'), prechargeRead, udfs({ Pair: 0 }), undefined, rangeArgs({ Pair: [0, 1] })))
      .toThrow(/^MacroLimitError \(total ops\)$/)
    expect(prechargeRead).toHaveBeenCalledTimes(1025) // target C1 + 1024 cells of col A only
    expect(prechargeRead.mock.calls.some(([c]) => c.col === 1)).toBe(false)

    // Arg 0: 1024 (1025 ops) + Arg 1: 1022 (1023 ops) = 2048, then Call op pushes 2049 > 2048.
    const callOverRead = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 2) return { formula: '=Pair(A1:A1024, B1:B1022)', value: 0 }
      return { value: 1 }
    })
    expect(() => planChain(addr('C1'), callOverRead, udfs({ Pair: 0 }), undefined, rangeArgs({ Pair: [0, 1] })))
      .toThrow(/^MacroLimitError \(total ops\)$/)
  })

  it('enforces recursion depth and formula cell limits through Range arguments', () => {
    // 128 formula cells inside A1:A128 + target C1 = 129 > chainLimits.cells (128).
    const entries: Record<string, CellInfo> = {
      B1: { value: 1 },
      C1: { formula: '=Score(A1:A128)', value: 0 },
    }
    for (let r = 1; r <= chainLimits.cells; r++) {
      entries[`A${r}`] = { formula: '=B1 + 1', value: 0 }
    }
    expect(() => planChain(addr('C1'), makeSheet(entries), udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroLimitError \(formula cells\)$/)

    // Combined recursion depth: 16 chained range-UDF formula cells = 1 + 15*2 + 1 = 32 passes; 17 fails.
    function makeRangeDepth(count: number) {
      const cells: Record<string, CellInfo> = { A1: { value: 1 } }
      for (let i = 1; i <= count; i++) {
        const prev = i === 1 ? 'A1' : `B${i - 1}`
        cells[`B${i}`] = { formula: `=Score(${prev}:${prev})`, value: 0 }
      }
      return { read: makeSheet(cells), target: addr(`B${count}`) }
    }
    const ok = makeRangeDepth(16)
    expect(planChain(ok.target, ok.read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })).cells).toHaveLength(16)
    const tooDeep = makeRangeDepth(17)
    expect(() => planChain(tooDeep.target, tooDeep.read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })))
      .toThrow(/^MacroLimitError \(recursion depth\)$/)
  })

  it('keeps scalar UDF calls unchanged when isRange is omitted', () => {
    const read = makeSheet({
      A1: { value: 7 },
      B1: { formula: '=Fee(A1 + 1, A1)', value: 0 },
    })
    const chain = planChain(addr('B1'), read, udfs({ Fee: 0 }))
    expect(chain).toEqual({
      cells: [{
        cell: addr('B1'),
        ops: [
          { kind: 'number', value: 7 },
          { kind: 'number', value: 1 },
          { kind: '+' },
          { kind: 'number', value: 7 },
          { kind: 'call', name: 'Fee', module: 0, argc: 2 },
        ],
      }],
    })
  })
})
