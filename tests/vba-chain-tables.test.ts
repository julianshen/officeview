import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo, type NamedRange } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { MAX_COLS, MAX_ROWS, parseA1 } from '../src/xlsx/view/coordinates'

function addr(ref: string, sheet = 0): Address {
  const { row, col } = parseA1(ref)
  return { sheet, row, col }
}

function rect(firstRef: string, lastRef: string = firstRef, sheet = 0): NamedRange {
  return { first: addr(firstRef, sheet), last: addr(lastRef, sheet) }
}

function makeWorkbook(sheets: Record<number, Record<string, CellInfo>>) {
  const map = new Map<string, CellInfo>()
  for (const [sheetId, entries] of Object.entries(sheets)) {
    const s = Number(sheetId)
    for (const [ref, info] of Object.entries(entries)) {
      const { row, col } = parseA1(ref)
      map.set(`${s}/${row}/${col}`, info)
    }
  }
  return (cell: Address) => map.get(`${cell.sheet}/${cell.row}/${cell.col}`)
}

const udfs = (table: Record<string, number>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

const tables = (spec: Record<string, Record<string, NamedRange>>) => {
  const map = new Map<string, Map<string, NamedRange>>()
  for (const [tName, cols] of Object.entries(spec)) {
    map.set(
      tName.toLowerCase(),
      new Map(Object.entries(cols).map(([cName, r]) => [cName.toLowerCase(), r])),
    )
  }
  return (name: string, column: string) => map.get(name.toLowerCase())?.get(column.toLowerCase())
}

function rangeArgs(spec: Record<string, readonly number[]>) {
  const lower = new Map(Object.entries(spec).map(([k, v]) => [k.toLowerCase(), new Set(v)]))
  return (_mod: number, name: string, index: number) => lower.get(name.toLowerCase())?.has(index) ?? false
}

function expectUnsupportedNoEcho(fn: () => unknown, forbiddenTokens: readonly string[] = [], label?: string) {
  let caught: unknown
  try {
    fn()
  } catch (err) {
    caught = err
  }
  expect(caught, label).toBeInstanceOf(Error)
  const msg = (caught as Error).message
  expect(msg, label).toMatch(/^MacroUnsupportedError \(/)
  for (const token of forbiddenTokens) {
    expect(msg, label).not.toContain(token)
  }
}

describe('planChain structured table references', () => {
  it('plans same-sheet table column references in SUM and ByVal Range UDF, discloses tableInputs even on same sheet, and deduplicates repeats', () => {
    const read = makeWorkbook({
      0: {
        A2: { value: 10 },
        A3: { value: 20 },
        B2: { value: 1.5 },
        B3: { value: 2.5 },
        C2: { value: 5 },
        D1: { formula: '=Score(Orders[Amount], Orders[Unit Price]) + SUM(orders[amount], C2)', value: 0 },
      },
    })
    const table = tables({
      Orders: {
        Amount: rect('A2', 'A3', 0),
        'Unit Price': rect('B2', 'B3', 0),
      },
    })

    const chain = planChain(addr('D1', 0), read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0, 1] }), undefined, table)

    expect(chain).toEqual({
      cells: [{
        cell: addr('D1', 0),
        ops: [
          { kind: 'number', value: 10 },
          { kind: 'number', value: 20 },
          { kind: 'range', first: addr('A2', 0), last: addr('A3', 0) },
          { kind: 'number', value: 1.5 },
          { kind: 'number', value: 2.5 },
          { kind: 'range', first: addr('B2', 0), last: addr('B3', 0) },
          { kind: 'call', name: 'Score', module: 0, argc: 2 },
          { kind: 'number', value: 10 },
          { kind: 'number', value: 20 },
          { kind: '+' },
          { kind: 'number', value: 5 },
          { kind: '+' },
          { kind: '+', final: true },
        ],
      }],
      tableInputs: [
        { name: 'Orders', column: 'Amount', first: addr('A2', 0), last: addr('A3', 0) },
        { name: 'Orders', column: 'Unit Price', first: addr('B2', 0), last: addr('B3', 0) },
      ],
    })
    expect(Object.prototype.hasOwnProperty.call(chain, 'externalInputs')).toBe(false)
  })

  it('plans cross-sheet table columns and discloses both tableInputs and E6 externalInputs even without resolveSheet', () => {
    const read = makeWorkbook({
      0: {
        C1: { formula: '=Score(Orders[Amount]) + SUM(Orders[Tax])', value: 0 },
      },
      1: {
        A2: { value: 100 },
        A3: { value: 250 },
        B2: { value: 8 },
        B3: { value: 20 },
      },
    })
    const table = tables({
      Orders: {
        Amount: rect('A2', 'A3', 1),
        Tax: rect('B2', 'B3', 1),
      },
    })

    const chain = planChain(addr('C1', 0), read, udfs({ Score: 1 }), undefined, rangeArgs({ Score: [0] }), undefined, table)

    expect(chain).toEqual({
      cells: [{
        cell: addr('C1', 0),
        ops: [
          { kind: 'number', value: 100 },
          { kind: 'number', value: 250 },
          { kind: 'range', first: addr('A2', 1), last: addr('A3', 1) },
          { kind: 'call', name: 'Score', module: 1, argc: 1 },
          { kind: 'number', value: 8 },
          { kind: 'number', value: 20 },
          { kind: '+' },
          { kind: '+', final: true },
        ],
      }],
      externalInputs: [addr('A2', 1), addr('A3', 1), addr('B2', 1), addr('B3', 1)],
      tableInputs: [
        { name: 'Orders', column: 'Amount', first: addr('A2', 1), last: addr('A3', 1) },
        { name: 'Orders', column: 'Tax', first: addr('B2', 1), last: addr('B3', 1) },
      ],
    })
  })

  it('recomputes formula precedents inside table columns, ignores stale errors, shares DAG refs, and supports 64-char ASCII names/headers', () => {
    const longTable = 'T'.repeat(64)
    const longCol = 'Net % (USD) ' + 'x'.repeat(52)
    expect(longCol).toHaveLength(64)

    const read = makeWorkbook({
      0: {
        D1: { formula: `=Score(${longTable}[${longCol}]) + C1`, value: 0 },
        C1: { formula: '=SUM(Orders[Total])', value: '#VALUE!', error: true },
      },
      1: {
        A2: { value: 10 },
        B2: { formula: '=A2 * 2', value: '#NAME?', error: true },
        B3: { value: 30 },
      },
    })
    const table = tables({
      [longTable]: { [longCol]: rect('B2', 'B3', 1) },
      Orders: { Total: rect('B2', 'B3', 1) },
    })

    const chain = planChain(addr('D1', 0), read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), undefined, table)

    expect(chain.cells.map(c => c.cell)).toEqual([addr('B2', 1), addr('C1', 0), addr('D1', 0)])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 30 },
      { kind: '+' },
    ])
    expect(chain.externalInputs).toEqual([addr('A2', 1), addr('B3', 1)])
    expect(chain.tableInputs).toEqual([
      { name: longTable, column: longCol, first: addr('B2', 1), last: addr('B3', 1) },
      { name: 'Orders', column: 'Total', first: addr('B2', 1), last: addr('B3', 1) },
    ])
  })

  it('accepts printable ASCII punctuation and internal spaces in column headers while rejecting space before [', () => {
    const read = makeWorkbook({
      0: {
        A2: { value: 10 },
        B2: { value: 20 },
        C2: { value: 30 },
        D2: { value: 40 },
        E1: { formula: '=Score(Orders[Net-Amount (USD)]) + SUM(Orders[Tax %], Orders[Rate 1/2], Orders[Q1+Q2: $])', value: 0 },
      },
    })
    const table = tables({
      Orders: {
        'Net-Amount (USD)': rect('A2', 'A2', 0),
        'Tax %': rect('B2', 'B2', 0),
        'Rate 1/2': rect('C2', 'C2', 0),
        'Q1+Q2: $': rect('D2', 'D2', 0),
      },
    })

    const chain = planChain(addr('E1', 0), read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), undefined, table)
    expect(chain.tableInputs).toEqual([
      { name: 'Orders', column: 'Net-Amount (USD)', first: addr('A2', 0), last: addr('A2', 0) },
      { name: 'Orders', column: 'Tax %', first: addr('B2', 0), last: addr('B2', 0) },
      { name: 'Orders', column: 'Rate 1/2', first: addr('C2', 0), last: addr('C2', 0) },
      { name: 'Orders', column: 'Q1+Q2: $', first: addr('D2', 0), last: addr('D2', 0) },
    ])

    // Space before '[' is rejected without calling table
    const spy = vi.fn(table)
    for (const bad of ['=Score(Orders [Net-Amount (USD)])', '=Score(Orders\t[Tax %])', '=Fee(SUM(Orders [Tax %]))']) {
      const readBad = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 4 ? { formula: bad, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('E1', 0), readBad, udfs({ Fee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] }), undefined, spy),
        ['Orders'],
        bad,
      )
    }
    expect(spy).not.toHaveBeenCalled()
  })

  it('rejects table references outside SUM and ByVal Range UDF even for a 1-cell column', () => {
    const read = makeWorkbook({
      0: { A2: { value: 42 } },
    })
    const table = tables({ Orders: { Amount: rect('A2', 'A2', 0) } })

    for (const formula of [
      '=Fee(Orders[Amount])',
      '=Orders[Amount] + Fee(1)',
      '=-Orders[Amount] + Fee(1)',
      '=(Orders[Amount]) + Fee(1)',
    ]) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 1 ? { formula, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('B1', 0), readTarget, udfs({ Fee: 0 }), undefined, undefined, undefined, table),
        ['Orders', 'Amount'],
      )
    }
  })

  it('rejects missing table callback and unverified undefined table resolutions without echoing tokens', () => {
    const read = makeWorkbook({
      0: {
        A2: { value: 1 },
        B1: { formula: '=Fee(SUM(SecretOrders[SecretCol]))', value: 0 },
        C1: { formula: '=Score(SecretOrders[SecretCol])', value: 0 },
      },
    })
    // Omitted 7th callback
    expectUnsupportedNoEcho(() => planChain(addr('B1'), read, udfs({ Fee: 0 })), ['SecretOrders', 'SecretCol'])
    expectUnsupportedNoEcho(() => planChain(addr('C1'), read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] })), ['SecretOrders', 'SecretCol'])

    // Callback returns undefined (unverified evidence)
    const unverified = () => undefined
    expectUnsupportedNoEcho(() => planChain(addr('B1'), read, udfs({ Fee: 0 }), undefined, undefined, undefined, unverified), ['SecretOrders', 'SecretCol'])
    expectUnsupportedNoEcho(() => planChain(addr('C1'), read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), undefined, unverified), ['SecretOrders', 'SecretCol'])
  })

  it('enforces strict structured-reference syntax and rejects qualifiers, implicit intersections, escaping, bad headers, and mixtures without invoking table', () => {
    const read = makeWorkbook({
      0: { A1: { value: 1 }, A2: { value: 2 } },
      1: { A1: { value: 3 } },
    })
    const tableSpy = vi.fn(() => rect('A1', 'A2', 0))
    const resolveSheet = (name: string) => (name === 'Data' || name === 'Rate Table' ? 1 : undefined)

    const badFormulas = [
      // Space before '['
      '=Fee(SUM(Orders [Amount]))',
      '=Score(Orders [Amount])',
      // Unqualified / implicit intersection
      '=Fee(SUM([Amount]))',
      '=Fee(SUM([@Amount]))',
      '=Fee(SUM([@[Amount]]))',
      '=Fee(SUM(Orders[@Amount]))',
      '=Fee(SUM(Orders[@[Amount]]))',
      '=Score(Orders[@Amount])',
      // Special items, nested brackets, multi-column
      '=Fee(SUM(Orders[#All]))',
      '=Fee(SUM(Orders[#Data]))',
      '=Fee(SUM(Orders[#Headers]))',
      '=Fee(SUM(Orders[#Totals]))',
      '=Fee(SUM(Orders[#This Row]))',
      '=Fee(SUM(Orders[[#All],[Amount]]))',
      '=Fee(SUM(Orders[[Amount]]))',
      '=Fee(SUM(Orders[[Amount]:[Tax]]))',
      '=Score(Orders[[#Data],[Amount]])',
      // Apostrophes / Excel escaping
      "=Fee(SUM(Orders[Bob's]))",
      "=Fee(SUM(Orders[A'#B]))",
      "=Fee(SUM(Orders[A'[B]))",
      "=Fee(SUM(Orders[A']B]))",
      "=Fee(SUM(Orders[A'@B]))",
      // Empty, leading/trailing spaces, control chars, non-ASCII, >64 chars
      '=Fee(SUM(Orders[]))',
      '=Fee(SUM(Orders[   ]))',
      '=Fee(SUM(Orders[ Amount]))',
      '=Fee(SUM(Orders[Amount ]))',
      '=Fee(SUM(Orders[A\tB]))',
      '=Fee(SUM(Orders[A\nB]))',
      '=Fee(SUM(Orders[Café]))',
      `=Fee(SUM(Orders[${'a'.repeat(65)}]))`,
      `=Fee(SUM(${'T'.repeat(65)}[Amount]))`,
      // Unclosed / chained / arithmetic / colon mixtures
      '=Fee(SUM(Orders[Amount))',
      '=Fee(SUM(Orders[Amount][Tax]))',
      '=Fee(SUM(Orders[Amount] + 1))',
      '=Fee(SUM(Orders[Amount]:A2))',
      '=Fee(SUM(A1:Orders[Amount]))',
      '=Fee(SUM(Orders[Amount]:Orders[Tax]))',
      '=Score(Orders[Amount]:Orders[Tax])',
      '=Score((Orders[Amount]))',
      // Sheet-qualified table refs
      '=Fee(SUM(Data!Orders[Amount]))',
      "=Fee(SUM('Rate Table'!Orders[Amount]))",
      '=Score(Data!Orders[Amount])',
      // Invalid table names (isTableName)
      '=Fee(SUM(A1[Amount]))',
      '=Fee(SUM(TRUE[Amount]))',
      '=Fee(SUM(R1C1[Amount]))',
      '=Fee(SUM($Orders[Amount]))',
      '=Fee(SUM(Orders.1[Amount]))',
      '=Fee(SUM(123[Amount]))',
    ]

    for (const formula of badFormulas) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 2 ? { formula, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('C1', 0), readTarget, udfs({ Fee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] }), resolveSheet, tableSpy),
        ['Orders', 'Amount'],
        formula,
      )
    }
    expect(tableSpy).not.toHaveBeenCalled()
  })

  it('rejects bad coordinates, inverted corners, cross-sheet or invalid sheets returned by table callback', () => {
    const badRanges: NamedRange[] = [
      null as unknown as NamedRange,
      { first: undefined as unknown as Address, last: addr('A1') },
      { first: { sheet: -1, row: 0, col: 0 }, last: { sheet: -1, row: 0, col: 0 } },
      { first: { sheet: -0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 1.5, row: 0, col: 0 }, last: { sheet: 1.5, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 1, row: 1, col: 0 } },
      { first: { sheet: 0, row: 3, col: 0 }, last: { sheet: 0, row: 1, col: 0 } },
      { first: { sheet: 0, row: 0, col: 2 }, last: { sheet: 0, row: 0, col: 1 } },
      // Multi-column rectangle rejected (table column must satisfy c0 === c1)
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 2, col: 1 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: 1 } },
      { first: { sheet: 0, row: -1, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: MAX_ROWS, col: 0 } },
      { first: { sheet: 0, row: 0, col: 0 }, last: { sheet: 0, row: 0, col: MAX_COLS } },
      { first: { sheet: 0, row: -0, col: 0 }, last: { sheet: 0, row: 0, col: 0 } },
    ]
    const read = makeWorkbook({
      0: {
        A1: { value: 1 },
        B1: { formula: '=Fee(SUM(Orders[Amount]))', value: 0 },
        C1: { formula: '=Score(Orders[Amount])', value: 0 },
      },
    })
    for (const bad of badRanges) {
      expectUnsupportedNoEcho(
        () => planChain(addr('B1'), read, udfs({ Fee: 0 }), undefined, undefined, undefined, () => bad),
        ['Orders', 'Amount'],
      )
      expectUnsupportedNoEcho(
        () => planChain(addr('C1'), read, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), undefined, () => bad),
        ['Orders', 'Amount'],
      )
    }
  })

  it('enforces leaf validation, date refusal in Range UDF, cycle detection, and O(1) limits before reading table cells', () => {
    const table = tables({ Orders: { Amount: rect('A2', 'A3', 0) } })

    // Date-styled cell rejected in Range UDF (non-formula and formula), unchanged in SUM
    const readDate = makeWorkbook({
      0: {
        A2: { value: 10 },
        A3: { value: 45000, date: true },
        B1: { formula: '=Score(Orders[Amount])', value: 0 },
        C1: { formula: '=Fee(SUM(Orders[Amount]))', value: 0 },
      },
    })
    expect(() => planChain(addr('B1'), readDate, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), undefined, table))
      .toThrow(/^MacroUnsupportedError \(date cell\)$/)
    expect(planChain(addr('C1'), readDate, udfs({ Fee: 0 }), undefined, undefined, undefined, table).tableInputs)
      .toEqual([{ name: 'Orders', column: 'Amount', first: addr('A2'), last: addr('A3') }])

    // Invalid non-formula leaf inside table column
    for (const leaf of [undefined, { value: null }, { value: '#REF!', error: true }, { value: 'txt' }, { value: true }]) {
      const cells: Record<string, CellInfo> = {
        A2: { value: 1 },
        B1: { formula: '=Fee(SUM(Orders[Amount]))', value: 0 },
      }
      if (leaf) cells.A3 = leaf
      expectUnsupportedNoEcho(() => planChain(addr('B1'), makeWorkbook({ 0: cells }), udfs({ Fee: 0 }), undefined, undefined, undefined, table))
    }

    // Cycle through table column
    const readCycle = makeWorkbook({
      0: {
        A2: { value: 1 },
        A3: { formula: '=Fee(SUM(Orders[Amount]))', value: 0 },
      },
    })
    expect(() => planChain(addr('A3'), readCycle, udfs({ Fee: 0 }), undefined, undefined, undefined, table))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // O(1) precharge on huge table columns BEFORE reading any cell in the table
    const hugeRange: NamedRange = {
      first: { sheet: 1, row: 0, col: 0 },
      last: { sheet: 1, row: MAX_ROWS - 1, col: 0 },
    }
    const readHugeSum = vi.fn((cell: Address): CellInfo =>
      cell.sheet === 0 && cell.row === 0 && cell.col === 1
        ? { formula: '=Fee(SUM(Huge[Amount]))', value: 0 }
        : { value: 1 })
    expect(() => planChain(addr('B1'), readHugeSum, udfs({ Fee: 0 }), undefined, undefined, undefined, () => hugeRange))
      .toThrow(/^MacroLimitError \(total ops\)$/)
    expect(readHugeSum).toHaveBeenCalledTimes(1)

    const readHugeArg = vi.fn((cell: Address): CellInfo =>
      cell.sheet === 0 && cell.row === 0 && cell.col === 1
        ? { formula: '=Score(Huge[Amount])', value: 0 }
        : { value: 1 })
    const justOverRange: NamedRange = {
      first: { sheet: 1, row: 0, col: 0 },
      last: { sheet: 1, row: chainLimits.rangeCells, col: 0 },
    }
    expect(() => planChain(addr('B1'), readHugeArg, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), undefined, () => justOverRange))
      .toThrow(/^MacroLimitError \(range cells\)$/)
    expect(readHugeArg).toHaveBeenCalledTimes(1)

    // Formula cells limit (128) enforced through table column
    const many: Record<string, CellInfo> = {
      B1: { value: 1 },
      C1: { formula: '=Fee(SUM(Formulas[Val]))', value: 0 },
    }
    for (let r = 1; r <= chainLimits.cells; r++) {
      many[`A${r}`] = { formula: '=B1 + 1', value: 0 }
    }
    expect(() => planChain(
      addr('C1'),
      makeWorkbook({ 0: many }),
      udfs({ Fee: 0 }),
      undefined,
      undefined,
      undefined,
      tables({ Formulas: { Val: rect('A1', `A${chainLimits.cells}`, 0) } }),
    )).toThrow(/^MacroLimitError \(formula cells\)$/)
  })
})
