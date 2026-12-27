import { describe, expect, it, vi } from 'vitest'
import { planChain, type CellInfo, type NamedRange } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { parseA1 } from '../src/xlsx/view/coordinates'
import { addr, expectUnsupportedNoEcho, udfs } from './helpers/vba-chain'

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

const sheetMap = udfs

function rangeArgs(spec: Record<string, readonly number[]>) {
  const lower = new Map(Object.entries(spec).map(([k, v]) => [k.toLowerCase(), new Set(v)]))
  return (_mod: number, name: string, index: number) => lower.get(name.toLowerCase())?.has(index) ?? false
}

describe('planChain cross-sheet references', () => {
  it('plans cross-sheet scalar A1 inputs including absolute refs and quoted names with escaped apostrophes', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 100 },
        B1: { formula: "=Fee(Rates!A1, 'Rate Table'!$B$2, 'Bob''s Sales'!$C3) + Summary!$A$1 + Rates!A1", value: 0 },
      },
      1: { A1: { value: 0.05 } },
      2: { B2: { value: 12.5 } },
      3: { C3: { value: 7 } },
    })
    const resolveSheet = sheetMap({
      Summary: 0,
      Rates: 1,
      'Rate Table': 2,
      "Bob's Sales": 3,
    })

    const chain = planChain(addr('B1', 0), read, udfs({ Fee: 0 }), undefined, undefined, resolveSheet)

    expect(chain).toEqual({
      cells: [{
        cell: addr('B1', 0),
        ops: [
          { kind: 'number', value: 0.05 },
          { kind: 'number', value: 12.5 },
          { kind: 'number', value: 7 },
          { kind: 'call', name: 'Fee', module: 0, argc: 3 },
          { kind: 'number', value: 100 },
          { kind: '+' },
          { kind: 'number', value: 0.05 },
          { kind: '+', final: true },
        ],
      }],
      // Unique cross-sheet scalar reads only (Summary!$A$1 is same-sheet, Rates!A1 deduplicated).
      externalInputs: [addr('A1', 1), addr('B2', 2), addr('C3', 3)],
    })
  })

  it('omits externalInputs when explicit sheet qualification targets the containing sheet only', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 42 },
        B1: { formula: "=Fee(Summary!$A$1) + SUM('Summary'!A1:A1)", value: 0 },
      },
    })
    const resolveSheet = sheetMap({ Summary: 0 })
    const chain = planChain(addr('B1', 0), read, udfs({ Fee: 0 }), undefined, undefined, resolveSheet)
    expect(chain.externalInputs).toBeUndefined()
    expect(Object.prototype.hasOwnProperty.call(chain, 'externalInputs')).toBe(false)
  })

  it('plans cross-sheet SUM and Range parameter rectangles with reversed-corner normalization and tracks rectangular externalInputs', () => {
    const read = makeWorkbook({
      0: {
        C1: { formula: "=Score('Rate Table'!$B$2:$A$1) + SUM('Rate Table'!A1:B2, Rates!$A$1)", value: 0 },
      },
      1: {
        A1: { value: 10 },
      },
      2: {
        A1: { value: 1 },
        B1: { value: 2 },
        A2: { value: 3 },
        B2: { value: 4 },
      },
    })
    const resolveSheet = sheetMap({ Summary: 0, Rates: 1, 'Rate Table': 2 })

    const chain = planChain(
      addr('C1', 0),
      read,
      udfs({ Score: 1 }),
      undefined,
      rangeArgs({ Score: [0] }),
      resolveSheet,
    )

    expect(chain).toEqual({
      cells: [{
        cell: addr('C1', 0),
        ops: [
          { kind: 'number', value: 1 },
          { kind: 'number', value: 2 },
          { kind: 'number', value: 3 },
          { kind: 'number', value: 4 },
          { kind: 'range', first: addr('A1', 2), last: addr('B2', 2) },
          { kind: 'call', name: 'Score', module: 1, argc: 1 },
          { kind: 'number', value: 1 },
          { kind: 'number', value: 2 },
          { kind: '+' },
          { kind: 'number', value: 3 },
          { kind: '+' },
          { kind: 'number', value: 4 },
          { kind: '+' },
          { kind: 'number', value: 10 },
          { kind: '+' },
          { kind: '+', final: true },
        ],
      }],
      externalInputs: [
        addr('A1', 2),
        addr('B1', 2),
        addr('A2', 2),
        addr('B2', 2),
        addr('A1', 1),
      ],
    })
  })

  it('resolves nested cross-sheet formula precedents on their containing sheet, passes sheet to range(name, sheet), shares DAG nodes, and ignores stale errors', () => {
    const read = makeWorkbook({
      0: {
        A1: { value: 50 }, // LocalFactor on Sheet 0
        B1: { formula: '=Fee(Rates!B1) + LocalFactor + Rates!B1', value: '#VALUE!', error: true },
      },
      1: {
        A1: { value: 2 }, // Unqualified A1 on Sheet 1
        A2: { value: 3 }, // LocalFactor on Sheet 1
        B1: { formula: '=A1 * LocalFactor + SUM(LocalBand) + Taxes!$A$1', value: '#NAME?', error: true },
        C1: { value: 4 },
        C2: { value: 6 },
      },
      2: {
        A1: { value: 10 },
      },
    })
    const resolveSheet = sheetMap({ Summary: 0, Rates: 1, Taxes: 2 })
    const rangeSpy = vi.fn((name: string, sheet: number): NamedRange | undefined => {
      if (name === 'LocalFactor' && sheet === 0) return { first: addr('A1', 0), last: addr('A1', 0) }
      if (name === 'LocalFactor' && sheet === 1) return { first: addr('A2', 1), last: addr('A2', 1) }
      if (name === 'LocalBand' && sheet === 1) return { first: addr('C1', 1), last: addr('C2', 1) }
      return undefined
    })

    const chain = planChain(addr('B1', 0), read, udfs({ Fee: 0 }), rangeSpy, undefined, resolveSheet)

    expect(rangeSpy.mock.calls).toEqual([
      ['LocalFactor', 1],
      ['LocalBand', 1],
      ['LocalFactor', 0],
    ])
    expect(chain.cells.map(c => c.cell)).toEqual([addr('B1', 1), addr('B1', 0)])
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 2 },
      { kind: 'number', value: 3 },
      { kind: '*' },
      { kind: 'number', value: 4 },
      { kind: 'number', value: 6 },
      { kind: '+' },
      { kind: '+' },
      { kind: 'number', value: 10 },
      { kind: '+', final: true },
    ])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'ref', index: 0 },
      { kind: 'call', name: 'Fee', module: 0, argc: 1 },
      { kind: 'number', value: 50 },
      { kind: '+' },
      { kind: 'ref', index: 0 },
      { kind: '+', final: true },
    ])
    expect(chain.externalInputs).toEqual([addr('A1', 1), addr('A2', 1), addr('C1', 1), addr('C2', 1), addr('A1', 2)])
  })

  it('tracks scalar cells inside mixed cross-sheet rectangles separately from formula cells in chain.cells', () => {
    const read = makeWorkbook({
      0: {
        B1: { formula: "=Score('Rate Table'!A1:B1)", value: 0 },
      },
      1: {
        A1: { value: 7 },
        B1: { formula: '=A1 + 3', value: '#N/A', error: true },
      },
    })
    const chain = planChain(
      addr('B1', 0),
      read,
      udfs({ Score: 0 }),
      undefined,
      rangeArgs({ Score: [0] }),
      sheetMap({ 'Rate Table': 1 }),
    )
    expect(chain.cells.map(c => c.cell)).toEqual([addr('B1', 1), addr('B1', 0)])
    expect(chain.externalInputs).toEqual([addr('A1', 1)])
  })

  it('discloses local inputs of remote formulas in scalar and rectangular dependencies', () => {
    // Scalar cross-sheet formula precedent only: Summary!B1 -> Rates!A1 (=B1 * 2)
    const readScalar = makeWorkbook({
      0: { B1: { formula: '=Fee(Rates!A1)', value: 0 } },
      1: {
        A1: { formula: '=B1 * 2', value: '#NAME?', error: true },
        B1: { value: 15 },
      },
    })
    const scalarChain = planChain(addr('B1', 0), readScalar, udfs({ Fee: 0 }), undefined, undefined, sheetMap({ Summary: 0, Rates: 1 }))
    expect(scalarChain.cells.map(c => c.cell)).toEqual([addr('A1', 1), addr('B1', 0)])
    expect(scalarChain.cells.some(c => c.cell.sheet !== 0)).toBe(true)
    expect(scalarChain.externalInputs).toEqual([addr('B1', 1)])

    // Rectangular cross-sheet Range argument of formula cells only: Summary!C2 -> 'Order Lines'!A2:A3
    const readRect = makeWorkbook({
      0: { C2: { formula: "=LineTotal('Order Lines'!A2:A3)", value: 0 } },
      1: {
        A2: { formula: '=B2 * C2', value: 0 },
        A3: { formula: '=B3 * C3', value: 0 },
        B2: { value: 2 }, C2: { value: 10 },
        B3: { value: 3 }, C3: { value: 20 },
      },
    })
    const rectChain = planChain(
      addr('C2', 0),
      readRect,
      udfs({ LineTotal: 0 }),
      undefined,
      rangeArgs({ LineTotal: [0] }),
      sheetMap({ Summary: 0, 'Order Lines': 1 }),
    )
    expect(rectChain.cells.map(c => c.cell)).toEqual([addr('A2', 1), addr('A3', 1), addr('C2', 0)])
    expect(rectChain.cells.some(c => c.cell.sheet !== 0)).toBe(true)
    expect(rectChain.externalInputs).toEqual([addr('B2', 1), addr('C2', 1), addr('B3', 1), addr('C3', 1)])
  })

  it('requires quoting for numeric, exponent-like, A1-like, R1C1-like, and boolean sheet names in both scalar and rectangle refs', () => {
    const read = makeWorkbook({
      0: { A1: { value: 1 } },
      1: { A1: { value: 10 }, B1: { value: 20 } },
      2: { A1: { value: 30 }, B1: { value: 40 } },
      3: { A1: { value: 50 }, B1: { value: 60 } },
      4: { A1: { value: 70 }, B1: { value: 80 } },
    })
    const resolveSheet = vi.fn(sheetMap({ '2026': 1, '1e5': 2, E5: 3, R1C1: 4, TRUE: 1, '1.5': 2 }))

    // Unquoted ambiguous / numeric / exponent-like sheet prefixes must be rejected without calling resolveSheet
    const unquotedBad = [
      '=Fee(2026!A1)',
      '=2026!A1 + Fee(1)',
      '=Fee(1e5!A1)',
      '=Fee(1E5!A1)',
      '=Fee(1e+5!A1)',
      '=Fee(1e-5!A1)',
      '=Fee(1.5!A1)',
      '=Fee(.5!A1)',
      '=Fee(E5!A1)',
      '=Fee(A1!B1)',
      '=Fee(R1C1!A1)',
      '=Fee(RC!A1)',
      '=Fee(TRUE!A1)',
      '=Fee(FALSE!A1)',
      '=Fee(SUM(2026!A1:B1))',
      '=Fee(SUM(1e5!A1:B1))',
      '=Fee(SUM(1E5!A1:B1))',
      '=Fee(SUM(1e+5!A1:B1))',
      '=Fee(SUM(1e-5!A1:B1))',
      '=Fee(SUM(1.5!A1:B1))',
      '=Fee(SUM(.5!A1:B1))',
      '=Fee(SUM(E5!A1:B1))',
      '=Fee(SUM(A1!B1:B1))',
      '=Fee(SUM(R1C1!A1:B1))',
      '=Fee(SUM(TRUE!A1:B1))',
      '=Score(2026!A1:B1)',
      '=Score(1e5!A1:B1)',
      '=Score(1e-5!A1:B1)',
      '=Score(E5!A1:B1)',
      '=Score(R1C1!A1:B1)',
      '=Score(TRUE!A1:B1)',
    ]
    for (const formula of unquotedBad) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 1 ? { formula, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('B1', 0), readTarget, udfs({ Fee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] }), resolveSheet),
      )
    }
    expect(resolveSheet).not.toHaveBeenCalled()

    // Properly quoted forms succeed in scalar, SUM, and Range positions
    const readQuoted = (cell: Address) =>
      cell.sheet === 0 && cell.row === 0 && cell.col === 1
        ? { formula: "=Fee('2026'!A1, '1e5'!A1) + SUM('E5'!A1:B1, '1.5'!A1:B1) + Score('R1C1'!A1:B1)", value: 0 }
        : read(cell)
    const chain = planChain(addr('B1', 0), readQuoted, udfs({ Fee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] }), resolveSheet)
    expect(chain.externalInputs).toEqual([
      addr('A1', 1),
      addr('A1', 2),
      addr('A1', 3),
      addr('B1', 3),
      addr('B1', 2),
      addr('A1', 4),
      addr('B1', 4),
    ])
  })

  it('preserves default refusal of all sheet-qualified refs when resolveSheet is omitted', () => {
    const read = makeWorkbook({
      0: { A1: { value: 1 } },
      1: { A1: { value: 2 }, B2: { value: 3 } },
    })
    for (const formula of [
      '=Fee(Rates!A1)',
      "=Fee('Rate Table'!A1)",
      '=Fee(Summary!A1)',
      '=Fee(SUM(Rates!A1:B2))',
      "=Fee(SUM('Rate Table'!A1:B2))",
      '=Score(Rates!A1:B2)',
      "=Score('Rate Table'!A1:B2)",
    ]) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 1 ? { formula, value: 0 } : read(cell)
      expect(() => planChain(addr('B1', 0), readTarget, udfs({ Fee: 0, Score: 1 }), undefined, rangeArgs({ Score: [0] })))
        .toThrow(/^MacroUnsupportedError \(external reference\)$/)
    }
  })

  it('rejects 3D, external workbook, sheet-qualified names, repeated sheet prefixes, bad syntax, and invalid sheet resolutions without echoing names', () => {
    const read = makeWorkbook({
      0: { A1: { value: 1 }, A2: { value: 2 } },
      1: { A1: { value: 3 }, B2: { value: 4 } },
      2: { A1: { value: 5 }, B2: { value: 6 } },
    })
    const resolveSheet = sheetMap({ Summary: 0, Rates: 1, 'Rate Table': 1, Taxes: 2, A1: 1, B1: 2 })
    const range = (name: string, sheet: number): NamedRange | undefined => {
      if (name === 'Principal' || name === 'Deposits') return { first: addr('A1', sheet), last: addr('A1', sheet) }
      return undefined
    }

    const badFormulas = [
      // 3D sheet ranges
      '=Fee(Rates:Taxes!A1)',
      "=Fee('Rates:Taxes'!A1)",
      "=Fee('Rates':'Taxes'!A1)",
      '=Fee(SUM(Rates:Taxes!A1:B2))',
      "=Fee(SUM('Rates:Taxes'!A1:B2))",
      '=Fee(SUM(A1:B1!A1))',
      "=Score('Rates:Taxes'!A1:B2)",
      // External workbook references
      '=Fee([Book1.xlsx]Rates!A1)',
      "=Fee('[Book1.xlsx]Rates'!A1)",
      "=Fee('C:\\dir\\[Book1]Rates'!A1)",
      '=Fee(SUM([Book1]Rates!A1:B2))',
      "=Score('[Book1]Rates'!A1:B2)",
      // Sheet-qualified defined names (even on same sheet)
      '=Fee(Rates!Principal)',
      "=Fee('Rate Table'!Deposits)",
      '=Fee(Summary!Principal)',
      '=Fee(SUM(Rates!Deposits))',
      "=Score('Rate Table'!Deposits)",
      // Sheet-qualified calls
      '=Rates!Fee(1)',
      "=Fee('Rate Table'!SUM(A1:A2))",
      '=Fee(Rates!A1(1))',
      // Repeated sheet prefixes and mixed colon refs
      '=Fee(SUM(Rates!A1:Rates!B2))',
      '=Fee(SUM(Rates!A1:Taxes!B2))',
      "=Fee(SUM('Rate Table'!A1:'Rate Table'!B2))",
      '=Fee(SUM(A1:Rates!B2))',
      "=Fee(SUM(A1:'Rate Table'!B2))",
      '=Score(Rates!A1:Rates!B2)',
      "=Score('Rate Table'!A1:'Rate Table'!B2)",
      '=Fee(SUM(Rates!A1:Deposits))',
      '=Fee(Rates!A1!B2)',
      '=Fee(Rates!A1:B2)',
      "=Fee('Rate Table'!A1:B2)",
      // Invalid / forbidden / malformed sheet names and whitespace around '!'
      "=Fee(''!A1)",
      "=Fee('Unclosed!A1)",
      "=Fee('Bad*Name'!A1)",
      "=Fee('Bad?Name'!A1)",
      "=Fee('Bad/Name'!A1)",
      "=Fee('Bad\\Name'!A1)",
      `=Fee('${'S'.repeat(32)}'!A1)`,
      '=Fee(Rates !A1)',
      '=Fee(Rates! A1)',
      "=Fee('Rate Table' !A1)",
      "=Fee('Rate Table'! A1)",
      '=Fee($Rates!A1)',
      '=Fee(SUM($Rates!A1:B2))',
      '=Fee(SUM(123!A1))',
      '=Fee(SUM(.Rates!A1))',
      '=Fee(2026!A1)',
      // Unknown / ambiguous sheet
      '=Fee(SecretUnknownSheet!A1)',
      "=Fee('Secret Unknown Sheet'!A1)",
      '=Fee(SUM(SecretUnknownSheet!A1:B2))',
      '=Score(SecretUnknownSheet!A1:B2)',
    ]

    for (const formula of badFormulas) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 1 ? { formula, value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('B1', 0), readTarget, udfs({ Fee: 0, Score: 1 }), range, rangeArgs({ Score: [0] }), resolveSheet),
        'SecretUnknownSheet',
      )
    }

    // Invalid sheet indices returned by resolveSheet callback
    for (const badSheet of [undefined, -1, -0, 1.5, Number.NaN, Number.POSITIVE_INFINITY]) {
      const readTarget = (cell: Address) =>
        cell.sheet === 0 && cell.row === 0 && cell.col === 1 ? { formula: '=Fee(BadSheet!A1)', value: 0 } : read(cell)
      expectUnsupportedNoEcho(
        () => planChain(addr('B1', 0), readTarget, udfs({ Fee: 0 }), undefined, undefined, () => badSheet),
        'BadSheet',
      )
    }
  })

  it('rejects cross-sheet cycles, cross-sheet date cells in Range args, and enforces O(1) limits across sheets', () => {
    const resolveSheet = sheetMap({ Summary: 0, Rates: 1 })

    // Direct cross-sheet cycle: Summary!A1 -> Rates!A1 -> Summary!A1
    const readCycle = makeWorkbook({
      0: { A1: { formula: '=Fee(Rates!A1)', value: 0 } },
      1: { A1: { formula: '=Summary!A1 + 1', value: 0 } },
    })
    expect(() => planChain(addr('A1', 0), readCycle, udfs({ Fee: 0 }), undefined, undefined, resolveSheet))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // Cross-sheet cycle via Range arg
    const readRangeCycle = makeWorkbook({
      0: { A1: { formula: '=Score(Rates!A1:A2)', value: 0 } },
      1: {
        A1: { value: 1 },
        A2: { formula: '=Summary!A1 + 1', value: 0 },
      },
    })
    expect(() => planChain(addr('A1', 0), readRangeCycle, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), resolveSheet))
      .toThrow(/^MacroUnsupportedError \(formula cycle\)$/)

    // Date-styled cell on another sheet rejected in Range arg (non-formula and formula), allowed in scalar call
    const readDate = makeWorkbook({
      0: {
        B1: { formula: '=Score(Rates!A1:A2)', value: 0 },
        C1: { formula: '=Fee(Rates!A2)', value: 0 },
      },
      1: {
        A1: { value: 1 },
        A2: { value: 45000, date: true },
      },
    })
    expect(() => planChain(addr('B1', 0), readDate, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), resolveSheet))
      .toThrow(/^MacroUnsupportedError \(date cell\)$/)
    expect(planChain(addr('C1', 0), readDate, udfs({ Fee: 0 }), undefined, undefined, resolveSheet).externalInputs)
      .toEqual([addr('A2', 1)])

    // O(1) precharge on huge cross-sheet SUM and Range args before reading any cell on Rates
    const readHugeSum = vi.fn((cell: Address): CellInfo => {
      if (cell.sheet === 0 && cell.row === 0 && cell.col === 1) return { formula: '=Fee(SUM(Rates!A1:XFD1048576))', value: 0 }
      return { value: 1 }
    })
    expect(() => planChain(addr('B1', 0), readHugeSum, udfs({ Fee: 0 }), undefined, undefined, resolveSheet))
      .toThrow(/^MacroLimitError \(total ops\)$/)
    expect(readHugeSum).toHaveBeenCalledTimes(1)

    const readHugeRange = vi.fn((cell: Address): CellInfo => {
      if (cell.sheet === 0 && cell.row === 0 && cell.col === 1) return { formula: `=Score(Rates!A1:A${chainLimits.rangeCells + 1})`, value: 0 }
      return { value: 1 }
    })
    expect(() => planChain(addr('B1', 0), readHugeRange, udfs({ Score: 0 }), undefined, rangeArgs({ Score: [0] }), resolveSheet))
      .toThrow(/^MacroLimitError \(range cells\)$/)
    expect(readHugeRange).toHaveBeenCalledTimes(1)

    // Formula cell limit (128) enforced across sheets
    const manySheets: Record<number, Record<string, CellInfo>> = {
      0: { C1: { formula: '=Fee(SUM(Rates!A1:A128))', value: 0 } },
      1: { B1: { value: 1 } },
    }
    for (let r = 1; r <= chainLimits.cells; r++) {
      manySheets[1]![`A${r}`] = { formula: '=B1 + 1', value: 0 }
    }
    expect(() => planChain(addr('C1', 0), makeWorkbook(manySheets), udfs({ Fee: 0 }), undefined, undefined, resolveSheet))
      .toThrow(/^MacroLimitError \(formula cells\)$/)
  })
})
