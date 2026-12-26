import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo, type NamedRange } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { MAX_COLS, MAX_ROWS } from '../src/xlsx/view/coordinates'
import { addr, evalOps, makeSheet, udfs } from './helpers/vba-chain'

function rect(firstRef: string, lastRef: string = firstRef, sheet = 0): NamedRange {
  return { first: addr(firstRef, sheet), last: addr(lastRef, sheet) }
}

const names = (table: Record<string, NamedRange>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

function expectUnsupportedNoEcho(fn: () => unknown, forbiddenToken?: string) {
  let caught: unknown
  try {
    fn()
  } catch (err) {
    caught = err
  }
  expect(caught).toBeInstanceOf(Error)
  const msg = (caught as Error).message
  expect(msg).toMatch(/^MacroUnsupportedError \(/)
  if (forbiddenToken) {
    expect(msg).not.toContain(forbiddenToken)
  }
}

describe('planChain named references', () => {
  it('plans bare single-cell named operands in UDF calls and arithmetic', () => {
    const read = makeSheet({
      A1: { value: 1000 },
      B1: { value: 0.05 },
      C1: { formula: '=Fee(Principal) * Rate - -Principal', value: 0 },
    })
    const range = names({
      Principal: rect('A1'),
      Rate: rect('B1'),
    })
    const chain = planChain(addr('C1'), read, udfs({ Fee: 0 }), range)
    expect(chain).toEqual({
      cells: [{
        cell: addr('C1'),
        ops: [
          { kind: 'number', value: 1000 },
          { kind: 'call', name: 'Fee', module: 0, argc: 1 },
          { kind: 'number', value: 0.05 },
          { kind: '*' },
          { kind: 'number', value: 1000 },
          { kind: 'neg' },
          { kind: '-' },
        ],
      }],
    })
  })

  it('plans transitive named formula precedents, shares DAG nodes with A1 refs, and ignores stale formula errors', () => {
    const read = makeSheet({
      A1: { value: 200 },
      B1: { formula: '=Tax(Principal)', value: '#NAME?', error: true },
      C1: { formula: '=BaseTax + B1 * 2', value: '#VALUE!', error: true },
    }, 3)
    const range = names({
      Principal: rect('A1', 'A1', 3),
      BaseTax: rect('B1', 'B1', 3),
    })
    const chain = planChain(addr('C1', 3), read, udfs({ Tax: 1 }), range)
    expect(chain.cells.map(c => c.cell)).toEqual([addr('B1', 3), addr('C1', 3)])
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 200 },
      { kind: 'call', name: 'Tax', module: 1, argc: 1 },
    ])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'ref', index: 0 },
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 2 },
      { kind: '*' },
      { kind: '+' },
    ])
  })

  it('desugars named rectangles and single-cell names inside SUM in row-major order alongside A1 ranges', () => {
    const read = makeSheet({
      A1: { value: 10 },
      B1: { value: 20 },
      A2: { formula: '=Bonus(A1)', value: '#N/A', error: true },
      B2: { value: 40 },
      C1: { value: 5 },
      D1: { value: 1 },
      D2: { value: 2 },
      E1: { formula: '=Fee(SUM(Deposits, Adjustment, D1:D2))', value: 0 },
    })
    const range = names({
      Deposits: rect('A1', 'B2'),
      Adjustment: rect('C1'),
    })
    const chain = planChain(addr('E1'), read, udfs({ Bonus: 0, Fee: 2 }), range)
    expect(chain.cells.map(c => c.cell)).toEqual([addr('A2'), addr('E1')])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'number', value: 10 },
      { kind: 'number', value: 20 },
      { kind: '+' },
      { kind: 'ref', index: 0 },
      { kind: '+' },
      { kind: 'number', value: 40 },
      { kind: '+' },
      { kind: 'number', value: 5 },
      { kind: '+' },
      { kind: 'number', value: 1 },
      { kind: '+' },
      { kind: 'number', value: 2 },
      { kind: '+' },
      { kind: 'call', name: 'Fee', module: 2, argc: 1 },
    ])
    const r0 = evalOps(chain.cells[0]!.ops, [], (_n, _m, [x]) => x! * 3)
    const r1 = evalOps(chain.cells[1]!.ops, [r0], (_n, _m, [s]) => s! + 100)
    expect(r1).toBe(10 + 20 + 30 + 40 + 5 + 1 + 2 + 100)
  })

  it('gives A1 precedence over range callback both outside and inside SUM', () => {
    const read = makeSheet({
      A1: { value: 7 },
      B1: { value: 8 },
      C1: { value: 999 },
      D1: { formula: '=Fee(A1, $B$1) + SUM(A1:B1, A1)', value: 0 },
    })
    const rangeSpy = vi.fn((name: string): NamedRange | undefined => {
      if (name.toUpperCase() === 'A1' || name.toUpperCase() === 'B1') return rect('C1')
      return undefined
    })
    const chain = planChain(addr('D1'), read, udfs({ Fee: 0 }), rangeSpy)
    expect(rangeSpy).not.toHaveBeenCalled()
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 7 },
      { kind: 'number', value: 8 },
      { kind: 'call', name: 'Fee', module: 0, argc: 2 },
      { kind: 'number', value: 7 },
      { kind: 'number', value: 8 },
      { kind: '+' },
      { kind: 'number', value: 7 },
      { kind: '+' },
      { kind: '+' },
    ])
  })

  it('guards range lookup with isRangeName for invalid, out-of-grid A1, R1C1, boolean, dotted, prefixed, and overlong tokens', () => {
    const invalidTokens = [
      'TRUE',
      'FALSE',
      'R',
      'C',
      'R1C1',
      'RC',
      'R2C',
      'RC3',
      'ZZZ1',
      'A1048577',
      'A0',
      'Foo.Bar',
      '$Principal',
      'A'.repeat(65),
    ]
    for (const token of invalidTokens) {
      const rangeSpy = vi.fn(() => rect('A1'))
      const readBare = makeSheet({
        A1: { value: 1 },
        B1: { formula: `=Fee(${token})`, value: 0 },
      })
      expectUnsupportedNoEcho(() => planChain(addr('B1'), readBare, udfs({ Fee: 0 }), rangeSpy), token)
      expect(rangeSpy).not.toHaveBeenCalled()

      const readSum = makeSheet({
        A1: { value: 1 },
        B1: { formula: `=Fee(SUM(${token}))`, value: 0 },
      })
      expectUnsupportedNoEcho(() => planChain(addr('B1'), readSum, udfs({ Fee: 0 }), rangeSpy), token)
      expect(rangeSpy).not.toHaveBeenCalled()
    }
  })

  it('rejects multi-cell named rectangles outside SUM without echoing the name', () => {
    const range = names({ SecretDeposits: rect('A1', 'A3') })
    for (const formula of ['=Fee(SecretDeposits)', '=SecretDeposits + Fee(1)', '=-SecretDeposits']) {
      const read = makeSheet({
        A1: { value: 1 },
        A2: { value: 2 },
        A3: { value: 3 },
        B1: { formula, value: 0 },
      })
      expectUnsupportedNoEcho(() => planChain(addr('B1'), read, udfs({ Fee: 0 }), range), 'SecretDeposits')
    }
  })

  it('rejects name:A1, A1:name, name:name mixtures and external/malformed syntax both outside and inside SUM', () => {
    const range = names({
      Principal: rect('A1'),
      Rate: rect('A2'),
      Deposits: rect('A1', 'A2'),
    })
    const badFormulas = [
      '=Fee(Principal:A2)',
      '=Fee(A1:Rate)',
      '=Fee(Principal:Rate)',
      '=Fee(Principal : A2)',
      '=Fee(SUM(Deposits:A3))',
      '=Fee(SUM(A1:Deposits))',
      '=Fee(SUM(Deposits:Rate))',
      '=Fee(SUM(Principal:Rate))',
      '=Fee(SUM(Deposits : A3))',
      '=Fee(SUM(A1 : Deposits))',
      '=Fee(SUM(Deposits + 1))',
      '=Fee(SUM(Deposits(1)))',
      '=Fee(SUM(Sheet2!Deposits))',
      "=Fee(SUM('Sheet 2'!Deposits))",
      '=Fee(SUM([Book1]Sheet1!Deposits))',
      '=Fee(Sheet2!Principal)',
      "=Fee('Sheet 2'!Principal)",
      '=Fee([Book1]Sheet1!Principal)',
      '=Fee(Principal[1])',
      '=Fee(SUM(Deposits[1]))',
    ]
    for (const formula of badFormulas) {
      const read = makeSheet({
        A1: { value: 1 },
        A2: { value: 2 },
        A3: { value: 3 },
        B1: { formula, value: 0 },
      })
      expectUnsupportedNoEcho(() => planChain(addr('B1'), read, udfs({ Fee: 0 }), range))
    }
  })

  it('rejects unknown names and omitted range callback without echoing the untrusted name', () => {
    const readBare = makeSheet({ B1: { formula: '=Fee(UnknownSecretName)', value: 0 } })
    const readSum = makeSheet({ B1: { formula: '=Fee(SUM(UnknownSecretRange))', value: 0 } })

    expectUnsupportedNoEcho(() => planChain(addr('B1'), readBare, udfs({ Fee: 0 })), 'UnknownSecretName')
    expectUnsupportedNoEcho(() => planChain(addr('B1'), readBare, udfs({ Fee: 0 }), () => undefined), 'UnknownSecretName')
    expectUnsupportedNoEcho(() => planChain(addr('B1'), readSum, udfs({ Fee: 0 })), 'UnknownSecretRange')
    expectUnsupportedNoEcho(() => planChain(addr('B1'), readSum, udfs({ Fee: 0 }), () => undefined), 'UnknownSecretRange')
  })

  it('rejects bad resolved coordinates, inverted corners, and malformed range results', () => {
    const badRanges: NamedRange[] = [
      { first: { sheet: 0, row: -1, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: -1 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: MAX_ROWS, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: MAX_COLS } },
      { first: { sheet: 0, row: Number.NaN, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: Number.POSITIVE_INFINITY }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0.5, col: 0 }, last: { sheet: 0, row: 1, col: 0 } },
      { first: { sheet: 0, row: -0, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: -0 } },
      // Inverted corners
      { first: { sheet: 0, row: 2, col: 0 }, last: { sheet: 0, row: 1, col: 0 } },
      { first: { sheet: 0, row: 0, col: 3 }, last: { sheet: 0, row: 0, col: 1 } },
      // Malformed runtime shapes
      null as unknown as NamedRange,
      { first: undefined as unknown as Address, last: addr('A1') },
    ]
    const readBare = makeSheet({ A1: { value: 1 }, B1: { formula: '=Fee(BadCoord)', value: 0 } })
    const readSum = makeSheet({ A1: { value: 1 }, B1: { formula: '=Fee(SUM(BadCoord))', value: 0 } })

    for (const bad of badRanges) {
      expectUnsupportedNoEcho(() => planChain(addr('B1'), readBare, udfs({ Fee: 0 }), () => bad), 'BadCoord')
      expectUnsupportedNoEcho(() => planChain(addr('B1'), readSum, udfs({ Fee: 0 }), () => bad), 'BadCoord')
    }
  })

  it('rejects mismatched or invalid resolved sheets', () => {
    const badSheetRanges: NamedRange[] = [
      { first: { sheet: 2, row: 0, col: 0 }, last: { sheet: 2, row: 0, col: 0 } },
      { first: { sheet: 1, row: 0, col: 0 }, last: { sheet: 2, row: 0, col: 0 } },
      { first: { sheet: 2, row: 0, col: 0 }, last: { sheet: 1, row: 0, col: 0 } },
      { first: { sheet: Number.NaN, row: 0, col: 0 }, last: { sheet: 1, row: 0, col: 0 } },
      { first: { sheet: 1.5, row: 0, col: 0 }, last: { sheet: 1.5, row: 0, col: 0 } },
    ]
    const readBare = makeSheet({ A1: { value: 1 }, B1: { formula: '=Fee(OtherSheet)', value: 0 } }, 1)
    const readSum = makeSheet({ A1: { value: 1 }, B1: { formula: '=Fee(SUM(OtherSheet))', value: 0 } }, 1)

    for (const bad of badSheetRanges) {
      expectUnsupportedNoEcho(() => planChain(addr('B1', 1), readBare, udfs({ Fee: 0 }), () => bad), 'OtherSheet')
      expectUnsupportedNoEcho(() => planChain(addr('B1', 1), readSum, udfs({ Fee: 0 }), () => bad), 'OtherSheet')
    }

    // Negative zero sheet rejected even on sheet 0
    const readZero = makeSheet({ A1: { value: 1 }, B1: { formula: '=Fee(NegZero)', value: 0 } }, 0)
    const negZeroRange: NamedRange = { first: { sheet: -0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: 0 } }
    expectUnsupportedNoEcho(() => planChain(addr('B1', 0), readZero, udfs({ Fee: 0 }), () => negZeroRange), 'NegZero')
  })

  it('enforces leaf validation, cycle detection, and UDF requirement through named references', () => {
    // Missing, blank, error, and non-numeric leaves via bare name and SUM named range
    const badLeaves: (CellInfo | undefined)[] = [
      undefined,
      { value: null },
      { value: '#DIV/0!', error: true },
      { value: 'text' },
      { value: true },
      { value: Number.NaN },
    ]
    for (const leaf of badLeaves) {
      const entries: Record<string, CellInfo> = {
        A1: { value: 1 },
        B1: { formula: '=Fee(BadLeaf)', value: 0 },
        C1: { formula: '=Fee(SUM(BadRect))', value: 0 },
      }
      if (leaf) entries.A2 = leaf
      const read = makeSheet(entries)
      const range = names({ BadLeaf: rect('A2'), BadRect: rect('A1', 'A2') })
      expectUnsupportedNoEcho(() => planChain(addr('B1'), read, udfs({ Fee: 0 }), range))
      expectUnsupportedNoEcho(() => planChain(addr('C1'), read, udfs({ Fee: 0 }), range))
    }

    // Direct self-cycle via single-cell named ref
    const readSelf = makeSheet({ A1: { formula: '=Fee(SelfCell)', value: 0 } })
    expect(() => planChain(addr('A1'), readSelf, udfs({ Fee: 0 }), names({ SelfCell: rect('A1') })))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // Cycle through named rectangle in SUM
    const readSumCycle = makeSheet({
      A1: { value: 10 },
      A2: { formula: '=Fee(B1)', value: 0 },
      B1: { formula: '=SUM(LoopRange)', value: 0 },
    })
    expect(() => planChain(addr('B1'), readSumCycle, udfs({ Fee: 0 }), names({ LoopRange: rect('A1', 'A2') })))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // No UDF in chain still rejected
    const readNoUdf = makeSheet({
      A1: { value: 1 },
      A2: { value: 2 },
      B1: { formula: '=SUM(Deposits) + Adjustment', value: 0 },
    })
    expect(() => planChain(addr('B1'), readNoUdf, udfs({ Fee: 0 }), names({ Deposits: rect('A1', 'A2'), Adjustment: rect('A1') })))
      .toThrow(/^MacroUnsupportedError \(no UDF in chain\)$/)
  })

  it('rejects huge named SUM rectangles in O(1) before reading any range cells', () => {
    const readSpy = vi.fn((cell: Address): CellInfo | undefined => {
      if (cell.row === 0 && cell.col === 1) return { formula: '=Fee(SUM(HugeRange))', value: 0 }
      return { value: 1 }
    })

    // Full-sheet rectangle: 1,048,576 * 16,384 cells
    const fullSheet: NamedRange = {
      first: { sheet: 0, row: 0, col: 0 },
      last: { sheet: 0, row: MAX_ROWS - 1, col: MAX_COLS - 1 },
    }
    expect(() => planChain(addr('B1'), readSpy, udfs({ Fee: 0 }), () => fullSheet))
      .toThrow(/^MacroLimitError \(total ops\)$/)
    expect(readSpy).toHaveBeenCalledTimes(1)

    // Minimal overflow: 1025 cells -> 2*1025 - 1 = 2049 > 2048 ops
    readSpy.mockClear()
    const justOver: NamedRange = {
      first: { sheet: 0, row: 0, col: 0 },
      last: { sheet: 0, row: 1024, col: 0 },
    }
    expect(() => planChain(addr('B1'), readSpy, udfs({ Fee: 0 }), () => justOver))
      .toThrow(/^MacroLimitError \(total ops\)$/)
    expect(readSpy).toHaveBeenCalledTimes(1)
  })

  it('rejects a second named SUM rectangle before reading its cells when cumulative ops exceed chainLimits.ops', () => {
    const readSpy = vi.fn((cell: Address): CellInfo | undefined => {
      if (cell.row === 0 && cell.col === 2) return { formula: '=Fee(SUM(FirstHalf, SecondHalf))', value: 0 }
      return { value: 1 }
    })
    // FirstHalf: 600 cells -> 1199 ops. SecondHalf: 500 cells -> +1000 ops -> 2199 > 2048.
    const range = names({
      FirstHalf: { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 599, col: 0 } },
      SecondHalf: { first: { sheet: 0, row: 0, col: 1 }, last: { sheet: 0, row: 499, col: 1 } },
    })
    expect(() => planChain(addr('C1'), readSpy, udfs({ Fee: 0 }), range))
      .toThrow(/^MacroLimitError \(total ops\)$/)
    // Only C1 (target) + 600 cells of FirstHalf read; zero cells read from col 1 (SecondHalf).
    expect(readSpy).toHaveBeenCalledTimes(601)
    expect(readSpy.mock.calls.some(([c]) => c.col === 1)).toBe(false)
  })

  it('enforces recursion depth and distinct formula cell limits across named references', () => {
    // 31 chained named formula cells ending in Fee(Step_0) reaches exact combined depth 32; 32 fails at depth 33.
    function makeNamedChain(count: number) {
      const entries: Record<string, CellInfo> = { A1: { value: 1 } }
      const rangeMap: Record<string, NamedRange> = { Step_0: rect('A1') }
      for (let i = 1; i <= count; i++) {
        const ref = `B${i}`
        const prev = `Step_${i - 1}`
        entries[ref] = { formula: i === 1 ? `=Fee(${prev})` : `=${prev} + 1`, value: 0 }
        rangeMap[`Step_${i}`] = rect(ref)
      }
      return { read: makeSheet(entries), range: names(rangeMap), target: addr(`B${count}`) }
    }

    const ok = makeNamedChain(31)
    expect(planChain(ok.target, ok.read, udfs({ Fee: 0 }), ok.range).cells).toHaveLength(31)

    const tooDeep = makeNamedChain(32)
    expect(() => planChain(tooDeep.target, tooDeep.read, udfs({ Fee: 0 }), tooDeep.range))
      .toThrow(/^MacroLimitError \(recursion depth\)$/)

    // Exceeding chainLimits.cells (128) via SUM of named rectangle of formula cells
    const entries: Record<string, CellInfo> = {
      A1: { value: 1 },
      C1: { formula: '=Fee(SUM(FormulaCol))', value: 0 },
    }
    for (let r = 1; r <= chainLimits.cells; r++) {
      entries[`B${r}`] = { formula: '=A1 + 1', value: 0 }
    }
    // C1 + 128 formulas in B1:B128 = 129 formula cells > 128
    expect(() => planChain(
      addr('C1'),
      makeSheet(entries),
      udfs({ Fee: 0 }),
      names({ FormulaCol: rect('B1', `B${chainLimits.cells}`) }),
    )).toThrow(/^MacroLimitError \(formula cells\)$/)
  })
})
