import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { addr, rect, makeWorkbook, udfs, names, sheetMap, tables, rangeArgs, expectUnsupportedNoEcho } from './helpers/vba-lookup-plan'

describe('planChain reviewed exact text MATCH and VLOOKUP (E9)', () => {
  it('plans text MATCH with quoted literals (escaped quotes, exact spaces), plain leaf refs, named keys, and all vector shapes', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 'SKU-01' }, A2: { value: 'A"B' }, A3: { value: ' SKU-03 ' },
        B1: { value: 'alpha' }, C1: { value: 'ALPHA' },
        D1: { value: 'SKU-01' },
        D2: { value: 'alpha' },
        E1: {
          formula: '=Fee(MATCH("A""B", $A$3:$A$1, 0) + MATCH(D1, A1:A3, 0) + MATCH(SkuKey, C1:B1, 0) + MATCH(" SKU-03 ", A3, 0))',
          value: 0,
        },
      },
    })
    const chain = planChain(
      addr('E1'),
      read,
      udfs({ Fee: 0 }),
      names({ SkuKey: rect('D2', 'D2', 0) }),
    )
    expect(chain).toEqual({
      cells: [{
        cell: addr('E1'),
        ops: [
          // Quoted literal key has no cell; range cells omit cell.
          { kind: 'lookupText', value: 'A"B' },
          { kind: 'lookupText', value: 'SKU-01' },
          { kind: 'lookupText', value: 'A"B' },
          { kind: 'lookupText', value: ' SKU-03 ' },
          { kind: 'range', first: addr('A1'), last: addr('A3') },
          { kind: 'match' },
          // Local plain text leaf key carries cell for consent UI.
          { kind: 'lookupText', value: 'SKU-01', cell: addr('D1') },
          { kind: 'lookupText', value: 'SKU-01' },
          { kind: 'lookupText', value: 'A"B' },
          { kind: 'lookupText', value: ' SKU-03 ' },
          { kind: 'range', first: addr('A1'), last: addr('A3') },
          { kind: 'match' },
          { kind: '+' },
          // Single-cell named text key resolves to its underlying cell.
          { kind: 'lookupText', value: 'alpha', cell: addr('D2') },
          { kind: 'lookupText', value: 'alpha' },
          { kind: 'lookupText', value: 'ALPHA' },
          { kind: 'range', first: addr('B1'), last: addr('C1') },
          { kind: 'match' },
          { kind: '+' },
          // 1x1 vector with untrimmed literal spaces.
          { kind: 'lookupText', value: ' SKU-03 ' },
          { kind: 'lookupText', value: ' SKU-03 ' },
          { kind: 'range', first: addr('A3'), last: addr('A3') },
          { kind: 'match' },
          { kind: '+' },
          { kind: 'call', name: 'Fee', module: 0, argc: 1 },
        ],
      }],
    })
  })

  it('plans text VLOOKUP with text col 1, numeric cols 2..N (including formula precedents & DAG sharing), and column >= 2', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 'SKU-A' }, B1: { value: 10 }, C1: { formula: '=B1 * 2', value: '#VALUE!', error: true },
        A2: { value: 'SKU-B' }, B2: { value: 25 }, C2: { value: 50 },
        D1: { value: 'sku-b' },
        E1: { formula: '=Fee(VLOOKUP(D1, $C$2:$A$1, 3, FALSE) + VLOOKUP("SKU-A", PriceTable, 2, 0))', value: 0 },
      },
    })
    const chain = planChain(
      addr('E1'),
      read,
      udfs({ Fee: 1 }),
      names({ PriceTable: rect('A1', 'C2', 0) }),
    )
    expect(chain).toEqual({
      cells: [
        {
          cell: addr('C1'),
          ops: [
            { kind: 'number', value: 10 },
            { kind: 'number', value: 2 },
            { kind: '*' },
          ],
        },
        {
          cell: addr('E1'),
          ops: [
            { kind: 'lookupText', value: 'sku-b', cell: addr('D1') },
            { kind: 'lookupText', value: 'SKU-A' },
            { kind: 'number', value: 10 },
            { kind: 'ref', index: 0 },
            { kind: 'lookupText', value: 'SKU-B' },
            { kind: 'number', value: 25 },
            { kind: 'number', value: 50 },
            { kind: 'range', first: addr('A1'), last: addr('C2') },
            { kind: 'vlookup', column: 3 },
            { kind: 'lookupText', value: 'SKU-A' },
            { kind: 'lookupText', value: 'SKU-A' },
            { kind: 'number', value: 10 },
            { kind: 'ref', index: 0 },
            { kind: 'lookupText', value: 'SKU-B' },
            { kind: 'number', value: 25 },
            { kind: 'number', value: 50 },
            { kind: 'range', first: addr('A1'), last: addr('C2') },
            { kind: 'vlookup', column: 2 },
            { kind: '+' },
            { kind: 'call', name: 'Fee', module: 1, argc: 1 },
          ],
        },
      ],
    })
  })

  it('supports cross-sheet text keys, cross-sheet lookup ranges, remote formulas, and E7 table columns with disclosures', () => {
    const read = makeWorkbook({
      0: {
        D1: {
          formula: "=Fee(VLOOKUP('Key ''Sheet'''!$A$1, 'Rate Table'!$A$2:$B$3, 2, FALSE) + MATCH(Keys!B1, Orders[Sku], 0) + Rates!C1)",
          value: 0,
        },
      },
      1: {
        A1: { value: 'SKU-1' },
        B1: { value: 'SKU-2' },
      },
      2: {
        A2: { value: 'SKU-1' }, B2: { value: 12.5 },
        A3: { value: 'SKU-2' }, B3: { value: 19.75 },
      },
      3: {
        A2: { value: 'SKU-1' }, A3: { value: 'SKU-2' },
      },
      4: {
        A1: { value: 'SKU-2' },
        B1: { value: 'SKU-2' }, B2: { value: 'SKU-1' },
        C1: { formula: '=MATCH(A1, B1:B2, 0)', value: 0 },
      },
    })
    const chain = planChain(
      addr('D1', 0),
      read,
      udfs({ Fee: 0 }),
      undefined,
      undefined,
      sheetMap({ "Key 'Sheet'": 1, Keys: 1, 'Rate Table': 2, Rates: 4 }),
      tables({ Orders: { Sku: rect('A2', 'A3', 3) } }),
    )

    expect(chain.cells.map(c => c.cell)).toEqual([addr('C1', 4), addr('D1', 0)])
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'lookupText', value: 'SKU-2', cell: addr('A1', 4) },
      { kind: 'lookupText', value: 'SKU-2' },
      { kind: 'lookupText', value: 'SKU-1' },
      { kind: 'range', first: addr('B1', 4), last: addr('B2', 4) },
      { kind: 'match' },
    ])
    expect(chain.cells[1]!.ops[0]).toEqual({ kind: 'lookupText', value: 'SKU-1', cell: addr('A1', 1) })
    expect(chain.externalInputs).toEqual([
      addr('A1', 1),
      addr('A2', 2), addr('B2', 2), addr('A3', 2), addr('B3', 2),
      addr('B1', 1),
      addr('A2', 3), addr('A3', 3),
      addr('A1', 4), addr('B1', 4), addr('B2', 4),
    ])
    expect(chain.tableInputs).toEqual([
      { name: 'Orders', column: 'Sku', first: addr('A2', 3), last: addr('A3', 3) },
    ])
  })

  it('supports nested numeric composition around text lookups and max 255-char / escaped-quote ASCII keys', () => {
    const max255 = 'K'.repeat(255)
    const read = makeWorkbook({
      0: {
        A1: { value: '"' }, B1: { value: 10 },
        A2: { value: max255 }, B2: { value: 20 },
        C1: { value: 1 }, D1: { value: 100 },
        C2: { value: 2 }, D2: { value: 200 },
        E1: { formula: '=VLOOKUP(MATCH("""", A1:A2, 0), C1:D2, 2, 0)', value: 0 },
        F1: { formula: `=Score(E1:E1) + Fee(VLOOKUP("${max255}", A1:B2, 2, FALSE) * 2)`, value: 0 },
      },
    })
    const chain = planChain(
      addr('F1'),
      read,
      udfs({ Fee: 0, Score: 1 }),
      undefined,
      rangeArgs({ Score: [0] }),
    )
    expect(chain.cells.map(c => c.cell)).toEqual([addr('E1'), addr('F1')])
    expect(chain.cells[0]!.ops[0]).toEqual({ kind: 'lookupText', value: '"' })
    expect(chain.cells[1]!.ops[3]).toEqual({ kind: 'lookupText', value: max255 })
  })

  it('rejects text VLOOKUP returning column 1 (including 1-column rectangles and table columns before reading cells)', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 'SKU-1' }, B1: { value: 10 },
        A2: { value: 'SKU-2' }, B2: { value: 20 },
        C1: { value: 'SKU-1' },
      },
    })
    const tbl = tables({ Orders: { Sku: rect('A1', 'A2', 0) } })

    for (const formula of [
      '=Fee(VLOOKUP("SKU-1", A1:B2, 1, FALSE))',
      '=Fee(VLOOKUP(C1, A1:B2, 1, 0))',
      '=Fee(VLOOKUP("SKU-1", A1:A2, 1, FALSE))',
      '=Fee(VLOOKUP("SKU-1", A1:A2, 2, FALSE))',
      '=Fee(VLOOKUP("SKU-1", Orders[Sku], 1, FALSE))',
    ]) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 3 ? { formula, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('D1'), readTarget, udfs({ Fee: 0 }), undefined, undefined, undefined, tbl),
        ['SKU-1', 'Orders'],
        formula,
      )
    }

    // 1-column text VLOOKUP fails before reading any range cell.
    const spy = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2 ? { formula: '=Fee(VLOOKUP("SKU-1", A1:A50, 1, FALSE))', value: 0 } : { value: 'SKU-1' })
    expect(() => planChain(addr('C1'), spy, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(VLOOKUP column\)$/)
    expect(spy).toHaveBeenCalledTimes(1)
  })

  it('rejects key/range type mismatches and mixed types anywhere in the lookup range, even after a first-row hit', () => {
    const cases: { label: string; cells: Record<string, CellInfo>; forbidden?: string[] }[] = [
      {
        label: 'text literal key against numeric MATCH vector',
        cells: {
          A1: { value: 10 }, A2: { value: 20 },
          C1: { formula: '=Fee(MATCH("10", A1:A2, 0))', value: 0 },
        },
        forbidden: ['10'],
      },
      {
        label: 'text leaf key against numeric VLOOKUP col 1',
        cells: {
          A1: { value: 10 }, B1: { value: 100 },
          K1: { value: '10' },
          C1: { formula: '=Fee(VLOOKUP(K1, A1:B1, 2, FALSE))', value: 0 },
        },
      },
      {
        label: 'numeric literal key against text MATCH vector',
        cells: {
          A1: { value: '10' }, A2: { value: '20' },
          C1: { formula: '=Fee(MATCH(10, A1:A2, 0))', value: 0 },
        },
      },
      {
        label: 'numeric cell key against text VLOOKUP col 1',
        cells: {
          A1: { value: '10' }, B1: { value: 100 },
          K1: { value: 10 },
          C1: { formula: '=Fee(VLOOKUP(K1, A1:B1, 2, 0))', value: 0 },
        },
      },
      {
        label: 'mixed number after first hit in text MATCH vector',
        cells: {
          A1: { value: 'SKU-1' }, A2: { value: 'SKU-2' }, A3: { value: 99 },
          C1: { formula: '=Fee(MATCH("SKU-1", A1:A3, 0))', value: 0 },
        },
        forbidden: ['SKU-1'],
      },
      {
        label: 'blank cell after first hit in text MATCH vector',
        cells: {
          A1: { value: 'SKU-1' }, A2: { value: null },
          C1: { formula: '=Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
        },
      },
      {
        label: 'boolean cell after first hit in text MATCH vector',
        cells: {
          A1: { value: 'SKU-1' }, A2: { value: true },
          C1: { formula: '=Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
        },
      },
      {
        label: 'missing cell after first hit in text MATCH vector',
        cells: {
          A1: { value: 'SKU-1' },
          C1: { formula: '=Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
        },
      },
      {
        label: 'error cell with string cache after first hit in text MATCH vector',
        cells: {
          A1: { value: 'SKU-1' }, A2: { value: '#N/A', error: true },
          C1: { formula: '=Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
        },
      },
      {
        label: 'mixed number in VLOOKUP col 1 after first hit',
        cells: {
          A1: { value: 'SKU-1' }, B1: { value: 10 },
          A2: { value: 2 }, B2: { value: 20 },
          C1: { formula: '=Fee(VLOOKUP("SKU-1", A1:B2, 2, FALSE))', value: 0 },
        },
      },
      {
        label: 'text in returned numeric col 2 of text VLOOKUP after first hit',
        cells: {
          A1: { value: 'SKU-1' }, B1: { value: 10 },
          A2: { value: 'SKU-2' }, B2: { value: 'BAD_TEXT' },
          C1: { formula: '=Fee(VLOOKUP("SKU-1", A1:B2, 2, FALSE))', value: 0 },
        },
        forbidden: ['BAD_TEXT'],
      },
      {
        label: 'text in NON-returned numeric col 3 of text VLOOKUP',
        cells: {
          A1: { value: 'SKU-1' }, B1: { value: 10 }, D1: { value: 100 },
          A2: { value: 'SKU-2' }, B2: { value: 20 }, D2: { value: 'NON_RETURNED' },
          E1: { formula: '=Fee(VLOOKUP("SKU-1", A1:D2, 2, FALSE))', value: 0 },
          C1: { value: 5 }, C2: { value: 6 },
        },
        forbidden: ['NON_RETURNED'],
      },
    ]

    for (const tc of cases) {
      const targetRef = tc.cells.E1 ? 'E1' : 'C1'
      expectUnsupportedNoEcho(
        () => planChain(addr(targetRef), makeWorkbook({ 0: tc.cells }), udfs({ Fee: 0 })),
        tc.forbidden ?? [],
        tc.label,
      )
    }
  })

  it('rejects formula cells as text keys or text lookup cells, and rejects error cells with string values', () => {
    // Error cell with string value '#N/A' as key must fail with error input (not text lookup).
    expect(() => planChain(
      addr('C1'),
      makeWorkbook({
        0: {
          A1: { value: '#N/A' },
          B1: { value: '#N/A', error: true },
          C1: { formula: '=Fee(MATCH(B1, A1:A1, 0))', value: 0 },
        },
      }),
      udfs({ Fee: 0 }),
    )).toThrow(/^MacroUnsupportedError \(error input\)$/)

    // Formula cell with stale string cache as key is recomputed as numeric, so rejected against text vector.
    expectUnsupportedNoEcho(() => planChain(
      addr('C1'),
      makeWorkbook({
        0: {
          A1: { value: 'SKU-1' },
          B1: { formula: '=Fee(1)', value: 'SKU-1' },
          C1: { formula: '=Fee(MATCH(B1, A1:A1, 0))', value: 0 },
        },
      }),
      udfs({ Fee: 0 }),
    ))

    // Formula cell returning quoted string as key is rejected.
    expectUnsupportedNoEcho(() => planChain(
      addr('C1'),
      makeWorkbook({
        0: {
          A1: { value: 'SKU-1' },
          B1: { formula: '="SKU-1"', value: 'SKU-1' },
          C1: { formula: '=Fee(MATCH(B1, A1:A1, 0))', value: 0 },
        },
      }),
      udfs({ Fee: 0 }),
    ), ['SKU-1'])

    // Formula cell inside text MATCH vector (unvisited and already-planned) is rejected.
    expectUnsupportedNoEcho(() => planChain(
      addr('C1'),
      makeWorkbook({
        0: {
          A1: { value: 'SKU-1' },
          A2: { formula: '=Fee(1)', value: 'SKU-2' },
          C1: { formula: '=A2 + Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
        },
      }),
      udfs({ Fee: 0 }),
    ))

    // Formula cell inside text VLOOKUP col 1 is rejected.
    expectUnsupportedNoEcho(() => planChain(
      addr('C1'),
      makeWorkbook({
        0: {
          A1: { formula: '=Fee(1)', value: 'SKU-1' }, B1: { value: 10 },
          C1: { formula: '=Fee(VLOOKUP("SKU-1", A1:B1, 2, FALSE))', value: 0 },
        },
      }),
      udfs({ Fee: 0 }),
    ))
  })

  it('rejects invalid lookup text (empty, wildcards, non-ASCII, control chars, >255, unclosed quotes) without echoing untrusted text', () => {
    const over256 = 'Z'.repeat(256)
    const badStrings = ['', 'SKU*', 'SKU?', 'SKU~1', 'café', 'A\tB', 'A\nB', 'A\rB', 'A\x7fB', over256]

    for (const bad of badStrings) {
      // As quoted literal key
      expectUnsupportedNoEcho(
        () => planChain(
          addr('C1'),
          makeWorkbook({
            0: {
              A1: { value: 'SKU-1' },
              C1: { formula: `=Fee(MATCH("${bad}", A1:A1, 0))`, value: 0 },
            },
          }),
          udfs({ Fee: 0 }),
        ),
        bad ? [bad] : [],
        `literal key ${JSON.stringify(bad)}`,
      )

      // As cell-backed key
      expectUnsupportedNoEcho(
        () => planChain(
          addr('C1'),
          makeWorkbook({
            0: {
              A1: { value: 'SKU-1' },
              B1: { value: bad },
              C1: { formula: '=Fee(MATCH(B1, A1:A1, 0))', value: 0 },
            },
          }),
          udfs({ Fee: 0 }),
        ),
        bad ? [bad] : [],
        `cell key ${JSON.stringify(bad)}`,
      )

      // Inside text MATCH vector (after first hit)
      expectUnsupportedNoEcho(
        () => planChain(
          addr('C1'),
          makeWorkbook({
            0: {
              A1: { value: 'SKU-1' }, A2: { value: bad },
              C1: { formula: '=Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
            },
          }),
          udfs({ Fee: 0 }),
        ),
        bad ? [bad] : [],
        `vector cell ${JSON.stringify(bad)}`,
      )

      // Inside text VLOOKUP col 1 (after first hit)
      expectUnsupportedNoEcho(
        () => planChain(
          addr('C1'),
          makeWorkbook({
            0: {
              A1: { value: 'SKU-1' }, B1: { value: 10 },
              A2: { value: bad }, B2: { value: 20 },
              C1: { formula: '=Fee(VLOOKUP("SKU-1", A1:B2, 2, FALSE))', value: 0 },
            },
          }),
          udfs({ Fee: 0 }),
        ),
        bad ? [bad] : [],
        `vlookup col 1 cell ${JSON.stringify(bad)}`,
      )
    }

    // Malformed / unclosed quoted literals
    for (const formula of [
      '=Fee(MATCH("UNCLOSED, A1:A1, 0))',
      '=Fee(MATCH(""", A1:A1, 0))',
      '=Fee(MATCH("A""B, A1:A1, 0))',
    ]) {
      expectUnsupportedNoEcho(
        () => planChain(
          addr('C1'),
          makeWorkbook({ 0: { A1: { value: 'SKU-1' }, C1: { formula, value: 0 } } }),
          udfs({ Fee: 0 }),
        ),
        ['UNCLOSED'],
        formula,
      )
    }
  })

  it('rejects date-styled cells in text keys and text/numeric lookup rectangles', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 'SKU-1' }, A2: { value: 'SKU-2', date: true },
        B1: { value: 10 }, B2: { value: 45000, date: true },
        D1: { value: 'SKU-1', date: true },
        D2: { formula: '=Fee(B1)', value: 45000, date: true },
        E1: { formula: '=Fee(MATCH(D1, A1:A1, 0))', value: 0 },
        E2: { formula: '=Fee(MATCH("SKU-1", A1:A2, 0))', value: 0 },
        E3: { formula: '=Fee(VLOOKUP("SKU-1", A1:B2, 2, FALSE))', value: 0 },
        E4: { formula: '=D2 + Fee(VLOOKUP("SKU-1", A1:D2, 4, 0))', value: 0 },
      },
    })
    for (const target of ['E1', 'E2', 'E3']) {
      expect(() => planChain(addr(target), read, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(date cell\)$/)
    }
    // Already-planned formula date cell in numeric col 2 of text VLOOKUP.
    const readFormulaDate = makeWorkbook({
      0: {
        A1: { value: 'SKU-1' }, B1: { formula: '=Fee(1)', value: 45000, date: true },
        C1: { formula: '=B1 + Fee(VLOOKUP("SKU-1", A1:B1, 2, FALSE))', value: 0 },
      },
    })
    expect(() => planChain(addr('C1'), readFormulaDate, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(date cell\)$/)
  })

  it('forbids text outside lookup keys and lookup ranges (formula output, operators, UDF args, SUM, ByVal Range, grouped/compound keys)', () => {
    const base = makeWorkbook({
      0: {
        A1: { value: 'SKU-1' }, A2: { value: 'SKU-2' },
        B1: { value: 10 }, B2: { value: 20 },
      },
    })
    const rng = names({ TextVec: rect('A1', 'A2', 0) })
    const tbl = tables({ Orders: { Sku: rect('A1', 'A2', 0) } })

    const forbiddenFormulas = [
      '="SKU-1"',
      '=A1',
      '=Fee("SKU-1")',
      '=Fee(A1)',
      '=Fee("SKU-1" + 1)',
      '=Fee(A1 + 1)',
      '=Fee(-"SKU-1")',
      '=Fee(-A1)',
      '=Fee(SUM(A1:A2))',
      '=Score(A1:A2)',
      '=Score(A1:B2)',
      '=Fee(MATCH(("SKU-1"), A1:A2, 0))',
      '=Fee(MATCH((A1), A1:A2, 0))',
      '=Fee(MATCH("SKU" & "-1", A1:A2, 0))',
      '=Fee(MATCH("SKU" + "-1", A1:A2, 0))',
      '=Fee(MATCH("SKU" "1", A1:A2, 0))',
      '=Fee(MATCH(A1 + 1, A1:A2, 0))',
      '=Fee(MATCH(TextVec, A1:A2, 0))',
      '=Fee(MATCH(Orders[Sku], A1:A2, 0))',
      '=Fee(MATCH("SKU-1", "SKU-1", 0))',
      '=Fee(MATCH("SKU-1"))',
      '=Fee(MATCH("SKU-1", A1:A2, 1))',
      '=Fee(MATCH("SKU-1", A1:A2, -1))',
      '=Fee(VLOOKUP("SKU-1", A1:B2, 2, TRUE))',
      '=Fee(VLOOKUP("SKU-1", A1:B2, 2))',
      '=Fee(VLOOKUP(("SKU-1"), A1:B2, 2, FALSE))',
      '=Fee(VLOOKUP((A1), A1:B2, 2, FALSE))',
    ]

    for (const formula of forbiddenFormulas) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 3 ? { formula, value: 0 } : base(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('D1'), readTarget, udfs({ Fee: 0, Score: 1 }), rng, rangeArgs({ Score: [0] }), undefined, tbl),
        ['SKU-1', 'TextVec', 'Orders'],
        formula,
      )
    }
  })

  it('enforces >=1 VBA UDF, shared 32-call cap, cycles, 2D MATCH pre-read refusal, and O(1) rangeCells/totalOps limits', () => {
    const base = {
      A1: { value: 'SKU-1' }, B1: { value: 10 },
      A2: { value: 'SKU-2' }, B2: { value: 20 },
    }
    const hostileResolve = (name: string) => (name ? 0 : undefined)
    for (const formula of [
      '=MATCH("SKU-1", A1:A2, 0)',
      '=VLOOKUP("SKU-1", A1:B2, 2, FALSE)',
    ]) {
      expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula, value: 0 } } }), hostileResolve))
        .toThrow(/^MacroUnsupportedError \(no UDF in chain\)$/)
    }

    // Shared 32-call cap: 1 UDF + 31 text lookups passes; +32 fails.
    const term = 'MATCH("SKU-1", A1:A1, 0)'
    const okFormula = '=Fee(1) + ' + Array.from({ length: chainLimits.calls - 1 }, () => term).join(' + ')
    expect(planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: okFormula, value: 0 } } }), udfs({ Fee: 0 })).cells)
      .toHaveLength(1)
    const overFormula = '=Fee(1) + ' + Array.from({ length: chainLimits.calls }, () => term).join(' + ')
    expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: overFormula, value: 0 } } }), udfs({ Fee: 0 })))
      .toThrow(/^MacroLimitError \(UDF calls\)$/)

    // Cycles through text range or key.
    expect(() => planChain(
      addr('A1'),
      makeWorkbook({ 0: { A1: { formula: '=Fee(MATCH("SKU-1", A1:A1, 0))', value: 'SKU-1' } } }),
      udfs({ Fee: 0 }),
    )).toThrow(/^MacroUnsupportedError \(formula cycle\)$/)
    expect(() => planChain(
      addr('A1'),
      makeWorkbook({ 0: { A1: { formula: '=Fee(MATCH(A1, B1:B1, 0))', value: 'SKU-1' }, B1: { value: 'SKU-1' } } }),
      udfs({ Fee: 0 }),
    )).toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // 2D text MATCH fails BEFORE reading any cell inside A1:B2.
    const spy2d = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 3 ? { formula: '=Fee(MATCH("SKU-1", A1:B2, 0))', value: 0 } : { value: 'SKU-1' })
    expect(() => planChain(addr('D1'), spy2d, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(MATCH vector\)$/)
    expect(spy2d).toHaveBeenCalledTimes(1)

    // 1024 text MATCH cells and 512x2 text VLOOKUP pass.
    const okMatch = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 1
        ? { formula: `=Fee(MATCH("SKU-1", A1:A${chainLimits.rangeCells}, 0))`, value: 0 }
        : { value: 'SKU-1' })
    expect(planChain(addr('B1'), okMatch, udfs({ Fee: 0 })).cells[0]!.ops).toHaveLength(chainLimits.rangeCells + 4)

    const okVlookup = vi.fn((cell: Address): CellInfo => {
      if (cell.row === 0 && cell.col === 2) return { formula: '=Fee(VLOOKUP("SKU-1", A1:B512, 2, FALSE))', value: 0 }
      return cell.col === 0 ? { value: 'SKU-1' } : { value: 42 }
    })
    expect(planChain(addr('C1'), okVlookup, udfs({ Fee: 0 })).cells[0]!.ops).toHaveLength(chainLimits.rangeCells + 4)

    // 1025 text MATCH cells and 513x2 text VLOOKUP fail BEFORE reading any range cell.
    const overMatch = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 1
        ? { formula: `=Fee(MATCH("SKU-1", A1:A${chainLimits.rangeCells + 1}, 0))`, value: 0 }
        : { value: 'SKU-1' })
    expect(() => planChain(addr('B1'), overMatch, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(range cells\)$/)
    expect(overMatch).toHaveBeenCalledTimes(1)

    const overVlookup = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2
        ? { formula: '=Fee(VLOOKUP("SKU-1", A1:B513, 2, 0))', value: 0 }
        : { value: 'SKU-1' })
    expect(() => planChain(addr('C1'), overVlookup, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(range cells\)$/)
    expect(overVlookup).toHaveBeenCalledTimes(1)

    // Cumulative 2048 total ops precharge before reading second text lookup.
    const overOps = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2
        ? { formula: '=Fee(MATCH("SKU-1", A1:A1024, 0) + MATCH("SKU-1", B1:B1024, 0))', value: 0 }
        : { value: 'SKU-1' })
    expect(() => planChain(addr('C1'), overOps, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(total ops\)$/)
    expect(overOps.mock.calls.some(([c]) => c.col === 1)).toBe(false)
  })
})
