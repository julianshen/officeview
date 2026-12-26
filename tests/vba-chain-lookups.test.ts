import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo, type NamedRange } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { parseA1 } from '../src/xlsx/view/coordinates'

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

const names = (table: Record<string, NamedRange>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

const sheetMap = (table: Record<string, number>) => {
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

describe('planChain reviewed MATCH and VLOOKUP', () => {
  it('plans MATCH with column, row, single-cell, and reversed-corner vectors and scalar expression keys', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 10 }, A2: { value: 20 }, A3: { value: 30 },
        B1: { value: 100 }, C1: { value: 200 },
        D1: { value: 5 },
        E1: { formula: '=Fee(MATCH(D1 * 2, $A$3:$A$1, 0) + match(100, C1:B1,  0 ) + Match(10, A1, 0))', value: 0 },
      },
    })
    const chain = planChain(addr('E1'), read, udfs({ Fee: 0 }))
    expect(chain).toEqual({
      cells: [{
        cell: addr('E1'),
        ops: [
          // MATCH(D1 * 2, $A$3:$A$1, 0) -> normalized A1:A3
          { kind: 'number', value: 5 },
          { kind: 'number', value: 2 },
          { kind: '*' },
          { kind: 'number', value: 10 },
          { kind: 'number', value: 20 },
          { kind: 'number', value: 30 },
          { kind: 'range', first: addr('A1'), last: addr('A3') },
          { kind: 'match' },
          // match(100, C1:B1, 0) -> normalized B1:C1
          { kind: 'number', value: 100 },
          { kind: 'number', value: 100 },
          { kind: 'number', value: 200 },
          { kind: 'range', first: addr('B1'), last: addr('C1') },
          { kind: 'match' },
          { kind: '+' },
          // Match(10, A1, 0) -> 1x1 vector
          { kind: 'number', value: 10 },
          { kind: 'number', value: 10 },
          { kind: 'range', first: addr('A1'), last: addr('A1') },
          { kind: 'match' },
          { kind: '+' },
          { kind: 'call', name: 'Fee', module: 0, argc: 1 },
        ],
      }],
    })
  })

  it('plans VLOOKUP with FALSE (any case) and literal 0, reversed corners, and one-based column indices', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 1 }, B1: { value: 10 }, C1: { value: 100 },
        A2: { value: 2 }, B2: { value: 20 }, C2: { value: 200 },
        D1: { value: 2 },
        E1: { formula: '=Fee(VLOOKUP(D1, $C$2:$A$1, 3, FALSE) + vlookup(-D1, A1:B2, 1, 0) + VLookup(1, A1:A2, 1, False))', value: 0 },
      },
    })
    const chain = planChain(addr('E1'), read, udfs({ Fee: 2 }))
    expect(chain).toEqual({
      cells: [{
        cell: addr('E1'),
        ops: [
          { kind: 'number', value: 2 },
          { kind: 'number', value: 1 },
          { kind: 'number', value: 10 },
          { kind: 'number', value: 100 },
          { kind: 'number', value: 2 },
          { kind: 'number', value: 20 },
          { kind: 'number', value: 200 },
          { kind: 'range', first: addr('A1'), last: addr('C2') },
          { kind: 'vlookup', column: 3 },
          { kind: 'number', value: 2 },
          { kind: 'neg' },
          { kind: 'number', value: 1 },
          { kind: 'number', value: 10 },
          { kind: 'number', value: 2 },
          { kind: 'number', value: 20 },
          { kind: 'range', first: addr('A1'), last: addr('B2') },
          { kind: 'vlookup', column: 1 },
          { kind: '+' },
          { kind: 'number', value: 1 },
          { kind: 'number', value: 1 },
          { kind: 'number', value: 2 },
          { kind: 'range', first: addr('A1'), last: addr('A2') },
          { kind: 'vlookup', column: 1 },
          { kind: '+' },
          { kind: 'call', name: 'Fee', module: 2, argc: 1 },
        ],
      }],
    })
  })

  it('supports named ranges, cross-sheet rectangles, and table columns in MATCH/VLOOKUP with E6/E7 disclosures', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 10 },
        B1: { value: 10 }, B2: { value: 20 },
        C1: { value: 100 }, C2: { value: 200 },
        D1: { formula: "=Fee(VLOOKUP(A1, 'Rate Table'!$A$2:$B$3, 2, FALSE) + MATCH(A1, Orders[Code], 0) + VLOOKUP(A1, LocalBand, 2, 0))", value: 0 },
      },
      1: {
        A2: { value: 10 }, B2: { value: 0.05 },
        A3: { value: 20 }, B3: { value: 0.1 },
      },
      2: {
        A2: { value: 10 }, A3: { value: 30 },
      },
    })
    const chain = planChain(
      addr('D1', 0),
      read,
      udfs({ Fee: 0 }),
      names({ LocalBand: rect('B1', 'C2', 0) }),
      undefined,
      sheetMap({ 'Rate Table': 1 }),
      tables({ Orders: { Code: rect('A2', 'A3', 2) } }),
    )
    expect(chain.externalInputs).toEqual([
      addr('A2', 1), addr('B2', 1), addr('A3', 1), addr('B3', 1),
      addr('A2', 2), addr('A3', 2),
    ])
    expect(chain.tableInputs).toEqual([
      { name: 'Orders', column: 'Code', first: addr('A2', 2), last: addr('A3', 2) },
    ])
  })

  it('supports nested lookups in keys, UDF keys, arithmetic, and formula precedents inside ranges with DAG sharing', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 20 },
        B1: { value: 10 }, B2: { value: 20 },
        C1: { value: 1 }, D1: { formula: '=B1 * 10', value: '#NAME?', error: true },
        C2: { value: 2 }, D2: { value: 200 },
        E1: { formula: '=VLOOKUP(MATCH(A1, B1:B2, 0), C1:D2, 2, FALSE)', value: '#VALUE!', error: true },
        F1: { formula: '=Score(E1:E1) + MATCH(Fee(E1), B1:B2, 0) + VLOOKUP(VLOOKUP(1, C1:D2, 2, 0) / 50, C1:D2, 2, 0)', value: 0 },
      },
    })
    const chain = planChain(
      addr('F1'),
      read,
      udfs({ Fee: 0, Score: 1 }),
      undefined,
      rangeArgs({ Score: [0] }),
    )
    expect(chain.cells.map(c => c.cell)).toEqual([addr('D1'), addr('E1'), addr('F1')])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'number', value: 20 },
      { kind: 'number', value: 10 },
      { kind: 'number', value: 20 },
      { kind: 'range', first: addr('B1'), last: addr('B2') },
      { kind: 'match' },
      { kind: 'number', value: 1 },
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 2 },
      { kind: 'number', value: 200 },
      { kind: 'range', first: addr('C1'), last: addr('D2') },
      { kind: 'vlookup', column: 2 },
    ])
    expect(chain.cells[2]!.ops).toEqual([
      { kind: 'ref', index: 1 },
      { kind: 'range', first: addr('E1'), last: addr('E1') },
      { kind: 'call', name: 'Score', module: 1, argc: 1 },
      { kind: 'ref', index: 1 },
      { kind: 'call', name: 'Fee', module: 0, argc: 1 },
      { kind: 'number', value: 10 },
      { kind: 'number', value: 20 },
      { kind: 'range', first: addr('B1'), last: addr('B2') },
      { kind: 'match' },
      { kind: '+' },
      { kind: 'number', value: 1 },
      { kind: 'number', value: 1 },
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 2 },
      { kind: 'number', value: 200 },
      { kind: 'range', first: addr('C1'), last: addr('D2') },
      { kind: 'vlookup', column: 2 },
      { kind: 'number', value: 50 },
      { kind: '/' },
      { kind: 'number', value: 1 },
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 2 },
      { kind: 'number', value: 200 },
      { kind: 'range', first: addr('C1'), last: addr('D2') },
      { kind: 'vlookup', column: 2 },
      { kind: '+' },
    ])
  })

  it('requires at least one actual VBA UDF and shares the 32-call limit between lookups and UDFs', () => {
    const base = {
      A1: { value: 1 }, B1: { value: 10 },
      A2: { value: 2 }, B2: { value: 20 },
    }
    // Lookups alone without any VBA UDF are rejected even if resolve would return a module for MATCH/VLOOKUP.
    const hostileResolve = (name: string) => (name ? 0 : undefined)
    for (const formula of [
      '=MATCH(1, A1:A2, 0)',
      '=VLOOKUP(1, A1:B2, 2, FALSE)',
      '=MATCH(1, A1:A2, 0) + VLOOKUP(1, A1:B2, 2, 0)',
    ]) {
      const read = makeWorkbook({ 0: { ...base, C1: { formula, value: 0 } } })
      expect(() => planChain(addr('C1'), read, hostileResolve))
        .toThrow(/^MacroUnsupportedError \(no UDF in chain\)$/)
    }

    // 1 VBA UDF + 31 lookups = 32 calls -> passes.
    const lookupTerm = 'MATCH(1, A1:A1, 0)'
    const okFormula = '=Fee(1) + ' + Array.from({ length: chainLimits.calls - 1 }, () => lookupTerm).join(' + ')
    expect(planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: okFormula, value: 0 } } }), udfs({ Fee: 0 })).cells)
      .toHaveLength(1)

    // 1 VBA UDF + 32 lookups = 33 calls -> MacroLimitError (UDF calls).
    const overFormula = '=Fee(1) + ' + Array.from({ length: chainLimits.calls }, () => lookupTerm).join(' + ')
    expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: overFormula, value: 0 } } }), udfs({ Fee: 0 })))
      .toThrow(/^MacroLimitError \(UDF calls\)$/)

    // 16 UDFs + 17 VLOOKUPs = 33 calls -> MacroLimitError (UDF calls).
    const mixedOver = '=' + [
      ...Array.from({ length: 16 }, () => 'Fee(1)'),
      ...Array.from({ length: 17 }, () => 'VLOOKUP(1, A1:A1, 1, 0)'),
    ].join(' + ')
    expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: mixedOver, value: 0 } } }), udfs({ Fee: 0 })))
      .toThrow(/^MacroLimitError \(UDF calls\)$/)

    // 33 lookups alone fail call limit before no-UDF check.
    const lookupsOnlyOver = '=' + Array.from({ length: chainLimits.calls + 1 }, () => lookupTerm).join(' + ')
    expect(() => planChain(addr('C1'), makeWorkbook({ 0: { ...base, C1: { formula: lookupsOnlyOver, value: 0 } } }), udfs({ Fee: 0 })))
      .toThrow(/^MacroLimitError \(UDF calls\)$/)
  })

  it('rejects 2D MATCH vectors, invalid VLOOKUP columns, non-exact/implicit modes, omitted/extra args, and malformed syntax', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 1 }, B1: { value: 10 },
        A2: { value: 2 }, B2: { value: 20 },
        C1: { value: 0 }, C2: { value: 2 },
      },
    })
    const rng = names({ Grid: rect('A1', 'B2', 0), Col: rect('A1', 'A2', 0) })
    const tbl = tables({ Orders: { Code: rect('A1', 'A2', 0) } })

    const badFormulas = [
      // MATCH vector shape (2D)
      '=Fee(MATCH(1, A1:B2, 0))',
      '=Fee(MATCH(1, Grid, 0))',
      // MATCH bad modes & arg counts
      '=Fee(MATCH())',
      '=Fee(MATCH(1))',
      '=Fee(MATCH(1, A1:A2))',
      '=Fee(MATCH(1, A1:A2, ))',
      '=Fee(MATCH(, A1:A2, 0))',
      '=Fee(MATCH(1, , 0))',
      '=Fee(MATCH(1, A1:A2, 1))',
      '=Fee(MATCH(1, A1:A2, -1))',
      '=Fee(MATCH(1, A1:A2, -0))',
      '=Fee(MATCH(1, A1:A2, +0))',
      '=Fee(MATCH(1, A1:A2, 00))',
      '=Fee(MATCH(1, A1:A2, 0.0))',
      '=Fee(MATCH(1, A1:A2, (0)))',
      '=Fee(MATCH(1, A1:A2, 0 + 0))',
      '=Fee(MATCH(1, A1:A2, FALSE))',
      '=Fee(MATCH(1, A1:A2, TRUE))',
      '=Fee(MATCH(1, A1:A2, C1))',
      '=Fee(MATCH(1, A1:A2, Fee(0)))',
      '=Fee(MATCH(1, A1:A2, 0, 0))',
      // MATCH bad vector expressions
      '=Fee(MATCH(1, 5, 0))',
      '=Fee(MATCH(1, (A1:A2), 0))',
      '=Fee(MATCH(1, A1:A2 + 1, 0))',
      '=Fee(MATCH(1, Col:A2, 0))',
      '=Fee(MATCH(1, MATCH(1, A1:A2, 0), 0))',
      '=Fee(MATCH(1, [Book1]S!A1:A2, 0))',
      // VLOOKUP bad columns
      '=Fee(VLOOKUP(1, A1:B2, 0, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 01, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, -1, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, +1, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 1.0, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 1.5, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 1e1, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, (2), FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 1 + 1, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, C2, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 3, FALSE))',
      '=Fee(VLOOKUP(1, A1:A2, 2, FALSE))',
      '=Fee(VLOOKUP(1, Orders[Code], 2, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 99999, FALSE))',
      // VLOOKUP bad modes & arg counts
      '=Fee(VLOOKUP())',
      '=Fee(VLOOKUP(1))',
      '=Fee(VLOOKUP(1, A1:B2))',
      '=Fee(VLOOKUP(1, A1:B2, 2))',
      '=Fee(VLOOKUP(1, A1:B2, 2,))',
      '=Fee(VLOOKUP(, A1:B2, 2, FALSE))',
      '=Fee(VLOOKUP(1, , 2, FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, , FALSE))',
      '=Fee(VLOOKUP(1, A1:B2, 2, TRUE))',
      '=Fee(VLOOKUP(1, A1:B2, 2, true))',
      '=Fee(VLOOKUP(1, A1:B2, 2, 1))',
      '=Fee(VLOOKUP(1, A1:B2, 2, -1))',
      '=Fee(VLOOKUP(1, A1:B2, 2, -0))',
      '=Fee(VLOOKUP(1, A1:B2, 2, +0))',
      '=Fee(VLOOKUP(1, A1:B2, 2, 00))',
      '=Fee(VLOOKUP(1, A1:B2, 2, 0.0))',
      '=Fee(VLOOKUP(1, A1:B2, 2, (FALSE)))',
      '=Fee(VLOOKUP(1, A1:B2, 2, (0)))',
      '=Fee(VLOOKUP(1, A1:B2, 2, 0 + 0))',
      '=Fee(VLOOKUP(1, A1:B2, 2, FALSE()))',
      '=Fee(VLOOKUP(1, A1:B2, 2, FALSEHOOD))',
      '=Fee(VLOOKUP(1, A1:B2, 2, C1))',
      '=Fee(VLOOKUP(1, A1:B2, 2, FALSE, 1))',
      '=Fee(VLOOKUP(1, A1:B2, 2, 0, 0))',
      // VLOOKUP bad rect expressions & lookup used where a range ref is required
      '=Fee(VLOOKUP(1, 5, 1, FALSE))',
      '=Fee(VLOOKUP(1, (A1:B2), 2, FALSE))',
      '=Fee(VLOOKUP(1, VLOOKUP(1, A1:B2, 2, FALSE), 1, FALSE))',
      '=Score(VLOOKUP(1, A1:B2, 2, FALSE))',
      '=Score(MATCH(1, A1:A2, 0))',
      '=Fee(SUM(MATCH(1, A1:A2, 0)))',
      '=Fee(SUM(VLOOKUP(1, A1:B2, 2, FALSE)))',
    ]

    for (const formula of badFormulas) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 3 ? { formula, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('D1'), readTarget, udfs({ Fee: 0, Score: 1 }), rng, rangeArgs({ Score: [0] }), undefined, tbl),
        ['Grid', 'Orders'],
        formula,
      )
    }

    // 2D MATCH vector fails BEFORE reading any cell inside A1:B2.
    const spy2d = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 3 ? { formula: '=Fee(MATCH(1, A1:B2, 0))', value: 0 } : { value: 1 })
    expect(() => planChain(addr('D1'), spy2d, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(MATCH vector\)$/)
    expect(spy2d).toHaveBeenCalledTimes(1)
  })

  it('rejects date cells, invalid leaves, and cycles inside MATCH/VLOOKUP ranges', () => {
    // Non-formula date cell and formula date cell (including already-planned formula) rejected
    const readDate = makeWorkbook({
      0: {
        A1: { value: 1 }, A2: { value: 45000, date: true },
        B1: { value: 10 }, B2: { formula: '=Fee(A1)', value: 45000, date: true },
        C1: { formula: '=Fee(MATCH(1, A1:A2, 0))', value: 0 },
        C2: { formula: '=Fee(VLOOKUP(1, A1:B2, 2, FALSE))', value: 0 },
        C3: { formula: '=B2 + Fee(VLOOKUP(1, B1:B2, 1, 0))', value: 0 },
      },
    })
    for (const target of ['C1', 'C2', 'C3']) {
      expect(() => planChain(addr(target), readDate, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(date cell\)$/)
    }

    // Invalid non-formula leaves inside lookup range
    for (const leaf of [undefined, { value: null }, { value: '#N/A', error: true }, { value: 'abc' }, { value: false }]) {
      const cells: Record<string, CellInfo> = {
        A1: { value: 1 },
        C1: { formula: '=Fee(MATCH(1, A1:A2, 0))', value: 0 },
        C2: { formula: '=Fee(VLOOKUP(1, A1:A2, 1, FALSE))', value: 0 },
      }
      if (leaf) cells.A2 = leaf
      expectUnsupportedNoEcho(() => planChain(addr('C1'), makeWorkbook({ 0: cells }), udfs({ Fee: 0 })))
      expectUnsupportedNoEcho(() => planChain(addr('C2'), makeWorkbook({ 0: cells }), udfs({ Fee: 0 })))
    }

    // Cycles through lookup key or lookup range
    const readSelfKey = makeWorkbook({ 0: { A1: { value: 1 }, B1: { formula: '=Fee(MATCH(B1, A1:A1, 0))', value: 0 } } })
    expect(() => planChain(addr('B1'), readSelfKey, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    const readSelfRange = makeWorkbook({
      0: {
        A1: { value: 1 }, B1: { value: 10 },
        A2: { value: 2 }, B2: { formula: '=Fee(VLOOKUP(2, A1:B2, 2, FALSE))', value: 0 },
      },
    })
    expect(() => planChain(addr('B2'), readSelfRange, udfs({ Fee: 0 }))).toThrow(/^MacroUnsupportedError \(formula cycle\)$/)
  })

  it('enforces O(1) rangeCells (1024), total ops (2048), and recursion depth (32) limits on lookups', () => {
    // Exact 1024-cell MATCH vector and 512x2 VLOOKUP rect pass.
    const okMatch = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 1 ? { formula: `=Fee(MATCH(1, A1:A${chainLimits.rangeCells}, 0))`, value: 0 } : { value: 1 })
    expect(planChain(addr('B1'), okMatch, udfs({ Fee: 0 })).cells[0]!.ops).toHaveLength(chainLimits.rangeCells + 4) // key + 1024 + range + match + call

    const okVlookup = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2 ? { formula: '=Fee(VLOOKUP(1, A1:B512, 2, FALSE))', value: 0 } : { value: 1 })
    expect(planChain(addr('C1'), okVlookup, udfs({ Fee: 0 })).cells[0]!.ops).toHaveLength(chainLimits.rangeCells + 4)

    // 1025-cell MATCH vector and 513x2 VLOOKUP rect fail BEFORE reading any range cell.
    const overMatch = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 1 ? { formula: `=Fee(MATCH(1, A1:A${chainLimits.rangeCells + 1}, 0))`, value: 0 } : { value: 1 })
    expect(() => planChain(addr('B1'), overMatch, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(range cells\)$/)
    expect(overMatch).toHaveBeenCalledTimes(1)

    const overVlookup = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2 ? { formula: '=Fee(VLOOKUP(1, A1:B513, 2, 0))', value: 0 } : { value: 1 })
    expect(() => planChain(addr('C1'), overVlookup, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(range cells\)$/)
    expect(overVlookup).toHaveBeenCalledTimes(1)

    // Full-sheet VLOOKUP fails in O(1) without reading any range cell.
    const hugeVlookup = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2 ? { formula: '=Fee(VLOOKUP(1, A1:XFD1048576, 1, FALSE))', value: 0 } : { value: 1 })
    expect(() => planChain(addr('C1'), hugeVlookup, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(range cells\)$/)
    expect(hugeVlookup).toHaveBeenCalledTimes(1)

    // Cumulative 2048 total ops precharge before reading an overflowing second lookup.
    const overOps = vi.fn((cell: Address): CellInfo =>
      cell.row === 0 && cell.col === 2
        ? { formula: '=Fee(MATCH(1, A1:A1024, 0) + MATCH(1, B1:B1024, 0))', value: 0 }
        : { value: 1 })
    expect(() => planChain(addr('C1'), overOps, udfs({ Fee: 0 }))).toThrow(/^MacroLimitError \(total ops\)$/)
    expect(overOps.mock.calls.some(([c]) => c.col === 1)).toBe(false)

    // Deeply nested MATCH keys exceed MAX_DEPTH (32).
    let deep = 'Fee(1)'
    for (let i = 0; i < 32; i++) deep = `MATCH(${deep}, A1:A1, 0)`
    expect(() => planChain(
      addr('B1'),
      makeWorkbook({ 0: { A1: { value: 1 }, B1: { formula: '=' + deep, value: 0 } } }),
      udfs({ Fee: 0 }),
    )).toThrow(/^MacroLimitError \(recursion depth\)$/)
  })
})
