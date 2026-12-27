import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { addr, expectUnsupportedNoEcho, makeWorkbook, names, rangeArgs, rect, sheetMap, tables, udfs } from './helpers/vba-lookup-plan'

describe('planChain reviewed SUMIF/COUNTIF/SUMIFS/COUNTIFS (E10)', () => {
  it('plans SUMIF (2-arg numeric & 3-arg text/numeric) and COUNTIF in source argument order', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 10 }, A2: { value: 25 },
        B1: { value: 'SKU-1' }, B2: { value: 'A"B' },
        C1: { value: 100 }, C2: { formula: '=A2 * 2', value: '#VALUE!', error: true },
        D1: { value: '<>SKU-1' },
        D2: { value: '>10' },
        E1: {
          formula: '=Fee(SUMIF(A1:A2, D2) + sumif(B1:B2, D1, C1:C2) + CountIf($B$2:$B$1, "A""B") + COUNTIF(A1:A2, A1 + 15))',
          value: 0,
        },
      },
    })
    const chain = planChain(addr('E1'), read, udfs({ Fee: 0 }))
    expect(chain).toEqual({
      cells: [
        {
          cell: addr('C2'),
          ops: [
            { kind: 'number', value: 25 },
            { kind: 'number', value: 2 },
            { kind: '*' },
          ],
        },
        {
          cell: addr('E1'),
          ops: [
            // 2-arg numeric SUMIF with plain text leaf criterion (>10) carrying cell
            { kind: 'number', value: 10 },
            { kind: 'number', value: 25 },
            { kind: 'range', first: addr('A1'), last: addr('A2') },
            { kind: 'lookupText', value: '>10', cell: addr('D2') },
            { kind: 'aggregate', fn: 'sumif', argc: 2 },
            // 3-arg text-criteria SUMIF with formula precedent in sum_range
            { kind: 'lookupText', value: 'SKU-1' },
            { kind: 'lookupText', value: 'A"B' },
            { kind: 'range', first: addr('B1'), last: addr('B2') },
            { kind: 'lookupText', value: '<>SKU-1', cell: addr('D1') },
            { kind: 'number', value: 100 },
            { kind: 'ref', index: 0 },
            { kind: 'range', first: addr('C1'), last: addr('C2') },
            { kind: 'aggregate', fn: 'sumif', argc: 3 },
            { kind: '+' },
            // Text COUNTIF with reversed corners and quoted escaped literal (no cell)
            { kind: 'lookupText', value: 'SKU-1' },
            { kind: 'lookupText', value: 'A"B' },
            { kind: 'range', first: addr('B1'), last: addr('B2') },
            { kind: 'lookupText', value: 'A"B' },
            { kind: 'aggregate', fn: 'countif', argc: 2 },
            { kind: '+' },
            // Numeric COUNTIF with numeric expression criterion
            { kind: 'number', value: 10 },
            { kind: 'number', value: 25 },
            { kind: 'range', first: addr('A1'), last: addr('A2') },
            { kind: 'number', value: 10 },
            { kind: 'number', value: 15 },
            { kind: '+' },
            { kind: 'aggregate', fn: 'countif', argc: 2 },
            { kind: '+' },
            { kind: 'call', name: 'Fee', module: 0, argc: 1 },
          ],
        },
      ],
    })
  })

  it('keeps numeric MATCH keys as serial numbers even when the key cell has a date style', () => {
    const read = makeWorkbook({ 0: {
      A1: { value: 45000 }, B1: { value: 45000, date: true },
      C1: { formula: '=Fee(MATCH(B1,A1:A1,0))', value: 0 },
    } })
    const plan = planChain(addr('C1'), read, udfs({ Fee: 0 }))
    expect(plan.cells[0].ops[0]).toEqual({ kind: 'number', value: 45000 })
  })

  it('plans SUMIFS and COUNTIFS with mixed text/numeric pairs, 2D rectangles, nested expressions, and max 8 pairs', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 10 }, B1: { value: 20 }, A2: { value: 30 }, B2: { value: 40 },
        C1: { value: 'east' }, D1: { value: 'west' }, C2: { value: 'EAST' }, D2: { value: 'north' },
        E1: { value: 1 }, F1: { value: 2 }, E2: { value: 3 }, F2: { value: 4 },
        G1: { value: ' east ' },
        H1: {
          formula: '=Fee(SUMIFS($B$2:$A$1, C1:D2, "east", E1:F2, "<=3") + COUNTIFS(C1:D2, "<>west", E1:F2, COUNTIF(E1:F2, ">1")))',
          value: 0,
        },
      },
    })
    const chain = planChain(addr('H1'), read, udfs({ Fee: 2 }))
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 10 }, { kind: 'number', value: 20 },
      { kind: 'number', value: 30 }, { kind: 'number', value: 40 },
      { kind: 'range', first: addr('A1'), last: addr('B2') },
      { kind: 'lookupText', value: 'east' }, { kind: 'lookupText', value: 'west' },
      { kind: 'lookupText', value: 'EAST' }, { kind: 'lookupText', value: 'north' },
      { kind: 'range', first: addr('C1'), last: addr('D2') },
      { kind: 'lookupText', value: 'east' },
      { kind: 'number', value: 1 }, { kind: 'number', value: 2 },
      { kind: 'number', value: 3 }, { kind: 'number', value: 4 },
      { kind: 'range', first: addr('E1'), last: addr('F2') },
      { kind: 'lookupText', value: '<=3' },
      { kind: 'aggregate', fn: 'sumifs', argc: 5 },
      { kind: 'lookupText', value: 'east' }, { kind: 'lookupText', value: 'west' },
      { kind: 'lookupText', value: 'EAST' }, { kind: 'lookupText', value: 'north' },
      { kind: 'range', first: addr('C1'), last: addr('D2') },
      { kind: 'lookupText', value: '<>west' },
      { kind: 'number', value: 1 }, { kind: 'number', value: 2 },
      { kind: 'number', value: 3 }, { kind: 'number', value: 4 },
      { kind: 'range', first: addr('E1'), last: addr('F2') },
      { kind: 'number', value: 1 }, { kind: 'number', value: 2 },
      { kind: 'number', value: 3 }, { kind: 'number', value: 4 },
      { kind: 'range', first: addr('E1'), last: addr('F2') },
      { kind: 'lookupText', value: '>1' },
      { kind: 'aggregate', fn: 'countif', argc: 2 },
      { kind: 'aggregate', fn: 'countifs', argc: 4 },
      { kind: '+' },
      { kind: 'call', name: 'Fee', module: 2, argc: 1 },
    ])

    // Exact 8-pair maximum passes for both SUMIFS (17 args) and COUNTIFS (16 args).
    const pairs = Array.from({ length: 8 }, () => 'A1:A1, ">0"').join(', ')
    const max8 = makeWorkbook({
      0: {
        A1: { value: 5 },
        B1: { formula: `=Fee(SUMIFS(A1:A1, ${pairs}) + COUNTIFS(${pairs}))`, value: 0 },
      },
    })
    const ops8 = planChain(addr('B1'), max8, udfs({ Fee: 0 })).cells[0]!.ops
    expect(ops8).toContainEqual({ kind: 'aggregate', fn: 'sumifs', argc: 17 })
    expect(ops8).toContainEqual({ kind: 'aggregate', fn: 'countifs', argc: 16 })
  })

  it('preserves named range, cross-sheet, remote-formula, and E7 table column disclosures', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 'SKU-1' },
        D1: {
          formula: "=Fee(SUMIFS(Orders[Amount], Orders[Sku], KeyName, 'Rates'!$A$2:$A$3, 'Keys'!$A$1) + Remote!C1)",
          value: 0,
        },
      },
      1: { A1: { value: '>=10' } },
      2: { A2: { value: 10 }, A3: { value: 20 } },
      3: {
        A2: { value: 'SKU-1' }, B2: { value: 100 },
        A3: { value: 'SKU-2' }, B3: { value: 200 },
      },
      4: {
        A1: { value: 'SKU-1' },
        B1: { value: 'SKU-1' }, B2: { value: 'SKU-2' },
        C1: { formula: '=COUNTIF(B1:B2, A1)', value: 0 },
      },
    })
    const chain = planChain(
      addr('D1', 0),
      read,
      udfs({ Fee: 0 }),
      names({ KeyName: rect('A1', 'A1', 0) }),
      undefined,
      sheetMap({ Keys: 1, Rates: 2, Remote: 4 }),
      tables({ Orders: { Sku: rect('A2', 'A3', 3), Amount: rect('B2', 'B3', 3) } }),
    )

    expect(chain.cells.map(c => c.cell)).toEqual([addr('C1', 4), addr('D1', 0)])
    expect(chain.cells[1]!.ops).toContainEqual({ kind: 'lookupText', value: 'SKU-1', cell: addr('A1', 0) })
    expect(chain.cells[1]!.ops).toContainEqual({ kind: 'lookupText', value: '>=10', cell: addr('A1', 1) })
    expect(chain.externalInputs).toEqual([
      addr('B2', 3), addr('B3', 3),
      addr('A2', 3), addr('A3', 3),
      addr('A2', 2), addr('A3', 2),
      addr('A1', 1),
      addr('B1', 4), addr('B2', 4), addr('A1', 4),
    ])
    expect(chain.tableInputs).toEqual([
      { name: 'Orders', column: 'Amount', first: addr('B2', 3), last: addr('B3', 3) },
      { name: 'Orders', column: 'Sku', first: addr('A2', 3), last: addr('A3', 3) },
    ])
  })

  it('rejects bad arities, >8 pairs, 2-arg text SUMIF, and unequal dimensions before reading mismatched cells', () => {
    const base = makeWorkbook({
      0: {
        A1: { value: 1 }, A2: { value: 2 }, A3: { value: 3 },
        B1: { value: 10 }, B2: { value: 20 }, C1: { value: 30 }, D1: { value: 40 },
        E1: { value: 'SKU-1' }, E2: { value: 'SKU-2' },
      },
    })
    const pairs9 = Array.from({ length: 9 }, () => 'A1:A1, 1').join(', ')
    const badFormulas = [
      // Arity & missing args
      '=Fee(SUMIF())',
      '=Fee(SUMIF(A1:A2))',
      '=Fee(SUMIF(A1:A2, 1, B1:B2, 1))',
      '=Fee(SUMIF(A1:A2, ))',
      '=Fee(COUNTIF())',
      '=Fee(COUNTIF(A1:A2))',
      '=Fee(COUNTIF(A1:A2, 1, 2))',
      '=Fee(SUMIFS())',
      '=Fee(SUMIFS(A1:A2))',
      '=Fee(SUMIFS(A1:A2, B1:B2))',
      '=Fee(SUMIFS(A1:A2, B1:B2, 1, B1:B2))',
      `=Fee(SUMIFS(A1:A1, ${pairs9}))`,
      '=Fee(COUNTIFS())',
      '=Fee(COUNTIFS(A1:A2))',
      '=Fee(COUNTIFS(A1:A2, 1, B1:B2))',
      `=Fee(COUNTIFS(${pairs9}))`,
      // 2-arg SUMIF must have numeric range
      '=Fee(SUMIF(E1:E2, "SKU-1"))',
      '=Fee(SUMIF(E1:E2, E1))',
      // Dimension mismatches (including same-area 1x4 vs 4x1 / 2x2)
      '=Fee(SUMIF(A1:A2, 1, A1:A3))',
      '=Fee(SUMIF(A1:A2, 1, A1:B2))',
      '=Fee(SUMIF(A1:D1, 1, A1:B2))',
      '=Fee(SUMIFS(A1:A2, A1:A3, 1))',
      '=Fee(COUNTIFS(A1:A2, 1, A1:B1, 1))',
      // Non-range where range is required, and aggregate where range is required
      '=Fee(SUMIF(1, 1))',
      '=Fee(COUNTIF(A1 + 1, 1))',
      '=Fee(SUMIF(A1:A2, 1, (B1:B2)))',
      '=Fee(SUMIFS(A1:A2, SUMIF(A1:A2, 1), 1))',
      '=Fee(SUM(SUMIF(A1:A2, 1)))',
      '=Score(COUNTIF(A1:A2, 1))',
    ]
    for (const formula of badFormulas) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 5 ? { formula, value: 0 } : base(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('F1'), readTarget, udfs({ Fee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] })),
        ['SKU-1'],
        formula,
      )
    }

    // Mismatched second range fails in O(1) before reading any cell in B1:B50.
    const spyDim = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2 ? { formula: '=Fee(SUMIF(A1:A2, 1, B1:B50))', value: 0 } : { value: 1 })
    expect(() => planChain(addr('C1'), spyDim, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(aggregate dimensions\)$/)
    expect(spyDim.mock.calls.some(([c]) => c.col === 1)).toBe(false)

    // 9th pair fails before reading range in column B.
    const spy9 = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2
        ? { formula: `=Fee(COUNTIFS(${Array.from({ length: 8 }, () => 'A1:A1, 1').join(', ')}, B1:B1, 1))`, value: 0 }
        : { value: 1 })
    expect(() => planChain(addr('C1'), spy9, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(aggregate arguments\)$/)
    expect(spy9.mock.calls.some(([c]) => c.col === 1)).toBe(false)
  })

  it('rejects type mismatches, invalid criteria, dates, formulas in text ranges, and invalid cells even after nonmatch', () => {
    const cases: { label: string; cells: Record<string, CellInfo>; forbidden?: string[] }[] = [
      // Range vs parsed criterion value type mismatch
      { label: 'numeric range + text criterion', cells: { A1: { value: 10 }, C1: { formula: '=Fee(COUNTIF(A1:A1, "SKU-1"))', value: 0 } }, forbidden: ['SKU-1'] },
      { label: 'text range + numeric literal', cells: { A1: { value: '10' }, C1: { formula: '=Fee(COUNTIF(A1:A1, 10))', value: 0 } } },
      { label: 'text range + numeric-looking string "10"', cells: { A1: { value: '10' }, C1: { formula: '=Fee(COUNTIF(A1:A1, "10"))', value: 0 } } },
      { label: 'text range + numeric operator ">10"', cells: { A1: { value: '10' }, C1: { formula: '=Fee(COUNTIF(A1:A1, ">10"))', value: 0 } } },
      { label: 'text sum_range in SUMIF', cells: { A1: { value: 'SKU-1' }, B1: { value: 'BAD' }, C1: { formula: '=Fee(SUMIF(A1:A1, "SKU-1", B1:B1))', value: 0 } }, forbidden: ['BAD'] },
      { label: 'text sum_range in SUMIFS', cells: { A1: { value: 'BAD' }, B1: { value: 'SKU-1' }, C1: { formula: '=Fee(SUMIFS(A1:A1, B1:B1, "SKU-1"))', value: 0 } }, forbidden: ['BAD'] },
      // Mixed / invalid data validated even after nonmatch
      { label: 'mixed number after nonmatch in text range', cells: { A1: { value: 'NOPE' }, A2: { value: 99 }, C1: { formula: '=Fee(COUNTIF(A1:A2, "SKU-1"))', value: 0 } } },
      { label: 'mixed text after nonmatch in numeric range', cells: { A1: { value: 1 }, A2: { value: 'TEXT' }, C1: { formula: '=Fee(COUNTIF(A1:A2, ">5"))', value: 0 } }, forbidden: ['TEXT'] },
      { label: 'bad cell in sum_range on nonmatching row', cells: { A1: { value: 'SKU-1' }, A2: { value: 'NOPE' }, B1: { value: 10 }, B2: { value: null }, C1: { formula: '=Fee(SUMIF(A1:A2, "SKU-1", B1:B2))', value: 0 } } },
      { label: 'boolean in criteria range', cells: { A1: { value: 1 }, A2: { value: true }, C1: { formula: '=Fee(COUNTIF(A1:A2, 1))', value: 0 } } },
      { label: 'error in text criteria range', cells: { A1: { value: 'SKU-1' }, A2: { value: '#N/A', error: true }, C1: { formula: '=Fee(COUNTIF(A1:A2, "SKU-1"))', value: 0 } } },
      { label: 'formula cell in text criteria range', cells: { A1: { value: 'SKU-1' }, A2: { formula: '=Fee(1)', value: 'SKU-2' }, C1: { formula: '=A2 + Fee(COUNTIF(A1:A2, "SKU-1"))', value: 0 } } },
      { label: 'wildcard cell in text criteria range', cells: { A1: { value: 'SKU-1' }, A2: { value: 'SKU*' }, C1: { formula: '=Fee(COUNTIF(A1:A2, "SKU-1"))', value: 0 } }, forbidden: ['SKU*'] },
      // Dates in ranges and criterion cells
      { label: 'date cell in numeric range', cells: { A1: { value: 45000, date: true }, C1: { formula: '=Fee(COUNTIF(A1:A1, ">0"))', value: 0 } } },
      { label: 'date cell in text range', cells: { A1: { value: 'SKU-1', date: true }, C1: { formula: '=Fee(COUNTIF(A1:A1, "SKU-1"))', value: 0 } } },
      { label: 'date text criterion cell', cells: { A1: { value: 'SKU-1' }, B1: { value: 'SKU-1', date: true }, C1: { formula: '=Fee(COUNTIF(A1:A1, B1))', value: 0 } } },
      { label: 'date numeric criterion cell', cells: { A1: { value: 45000 }, B1: { value: 45000, date: true }, C1: { formula: '=Fee(COUNTIF(A1:A1, B1))', value: 0 } } },
      // Malformed / forbidden criteria syntax
      { label: 'relational op on text ">abc"', cells: { A1: { value: 'abc' }, C1: { formula: '=Fee(COUNTIF(A1:A1, ">abc"))', value: 0 } }, forbidden: ['abc'] },
      { label: 'empty criterion ""', cells: { A1: { value: 'a' }, C1: { formula: '=Fee(COUNTIF(A1:A1, ""))', value: 0 } } },
      { label: 'wildcard criterion "SKU*"', cells: { A1: { value: 'SKU-1' }, C1: { formula: '=Fee(COUNTIF(A1:A1, "SKU*"))', value: 0 } }, forbidden: ['SKU*'] },
      { label: 'non-ASCII criterion', cells: { A1: { value: 'a' }, C1: { formula: '=Fee(COUNTIF(A1:A1, "café"))', value: 0 } }, forbidden: ['café'] },
      { label: 'boolean text criterion "TRUE"', cells: { A1: { value: 'a' }, C1: { formula: '=Fee(COUNTIF(A1:A1, "TRUE"))', value: 0 } } },
      { label: 'error text criterion "#N/A"', cells: { A1: { value: 'a' }, C1: { formula: '=Fee(COUNTIF(A1:A1, "#N/A"))', value: 0 } } },
      { label: 'bare operator ">"', cells: { A1: { value: 1 }, C1: { formula: '=Fee(COUNTIF(A1:A1, ">"))', value: 0 } } },
      { label: 'double operator ">>1"', cells: { A1: { value: 1 }, C1: { formula: '=Fee(COUNTIF(A1:A1, ">>1"))', value: 0 } } },
      { label: 'overflow criterion "1e400"', cells: { A1: { value: 1 }, C1: { formula: '=Fee(COUNTIF(A1:A1, "1e400"))', value: 0 } } },
      { label: 'underflow criterion "1e-400"', cells: { A1: { value: 1 }, C1: { formula: '=Fee(COUNTIF(A1:A1, "1e-400"))', value: 0 } } },
      { label: 'grouped text leaf criterion (B1)', cells: { A1: { value: 'SKU-1' }, B1: { value: 'SKU-1' }, C1: { formula: '=Fee(COUNTIF(A1:A1, (B1)))', value: 0 } } },
      { label: 'arithmetic on text leaf criterion', cells: { A1: { value: 1 }, B1: { value: '>1' }, C1: { formula: '=Fee(COUNTIF(A1:A1, B1 + 1))', value: 0 } } },
      { label: 'concat on quoted criterion', cells: { A1: { value: 1 }, C1: { formula: '=Fee(COUNTIF(A1:A1, ">" & "1"))', value: 0 } } },
      { label: 'error cell with string cache as criterion', cells: { A1: { value: 'a' }, B1: { value: 'a', error: true }, C1: { formula: '=Fee(COUNTIF(A1:A1, B1))', value: 0 } } },
    ]
    for (const tc of cases) {
      expectUnsupportedNoEcho(
        () => planChain(addr('C1'), makeWorkbook({ 0: tc.cells }), udfs({ Fee: 0 })),
        tc.forbidden ?? [],
        tc.label,
      )
    }
  })

  it('enforces >=1 VBA UDF, shared 32-call cap, cycles, depth, and O(1) rangeCells/totalOps limits', () => {
    const base = { A1: { value: 10 }, B1: { value: 'SKU-1' } }
    const hostileResolve = (name: string) => (name ? 0 : undefined)
    for (const formula of [
      '=SUMIF(A1:A1, ">0")',
      '=COUNTIF(B1:B1, "SKU-1")',
      '=SUMIFS(A1:A1, B1:B1, "SKU-1")',
      '=COUNTIFS(B1:B1, "SKU-1")',
    ]) {
      expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula, value: 0 } } }), hostileResolve))
        .toThrow(/^MacroUnsupportedError \(no UDF in chain\)$/)
    }

    // Shared 32-call cap across UDFs + lookups + aggregates.
    const ok = '=Fee(1) + MATCH(10, A1:A1, 0) + ' + Array.from({ length: chainLimits.calls - 2 }, () => 'COUNTIF(A1:A1, 10)').join(' + ')
    expect(planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: ok, value: 0 } } }), udfs({ Fee: 0 })).cells).toHaveLength(1)
    const over = '=Fee(1) + MATCH(10, A1:A1, 0) + ' + Array.from({ length: chainLimits.calls - 1 }, () => 'COUNTIF(A1:A1, 10)').join(' + ')
    expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: over, value: 0 } } }), udfs({ Fee: 0 })))
      .toThrow(/^MacroLimitError \(UDF calls\)$/)

    // Cycle through range or criterion.
    expect(() => planChain(
      addr('A1'),
      makeWorkbook({ 0: { A1: { formula: '=Fee(COUNTIF(A1:A1, 1))', value: 1 } } }),
      udfs({ Fee: 0 }),
    )).toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // Recursion depth limit.
    let deep = 'Fee(1)'
    for (let i = 0; i < 32; i++) deep = `COUNTIF(A1:A1, ${deep})`
    expect(() => planChain(
      addr('B1'),
      makeWorkbook({ 0: { A1: { value: 1 }, B1: { formula: '=' + deep, value: 0 } } }),
      udfs({ Fee: 0 }),
    )).toThrow(/^MacroLimitError \(recursion depth\)$/)

    // 1024-cell range passes; 1025-cell range fails before reading any range cell.
    const ok1024 = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 1 ? { formula: `=Fee(COUNTIF(A1:A${chainLimits.rangeCells}, ">0"))`, value: 0 } : { value: 1 })
    expect(planChain(addr('B1'), ok1024, udfs({ Fee: 0 })).cells[0]!.ops).toHaveLength(chainLimits.rangeCells + 4)

    const over1025 = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 1 ? { formula: `=Fee(COUNTIF(A1:A${chainLimits.rangeCells + 1}, ">0"))`, value: 0 } : { value: 1 })
    expect(() => planChain(addr('B1'), over1025, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(range cells\)$/)
    expect(over1025).toHaveBeenCalledTimes(1)

    // Cumulative 2048 total ops precharge before reading second 1024-cell range in SUMIFS.
    const overOps = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2 ? { formula: '=Fee(SUMIFS(A1:A1024, B1:B1024, ">0"))', value: 0 } : { value: 1 })
    expect(() => planChain(addr('C1'), overOps, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(total ops\)$/)
    expect(overOps.mock.calls.some(([c]) => c.col === 1)).toBe(false)
  })
})
