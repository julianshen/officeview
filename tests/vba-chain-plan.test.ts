import { describe, expect, it } from 'vitest'
import { planChain, type CellInfo, type Op } from '../src/xlsx/vba/chain'
import type { Address } from '../src/xlsx/vba/overlay'
import { chainLimits } from '../src/worker/vba/wire'
import { parseA1 } from '../src/xlsx/view/coordinates'

function makeSheet(entries: Record<string, CellInfo>, sheet = 0) {
  const map = new Map<string, CellInfo>()
  for (const [ref, info] of Object.entries(entries)) {
    const { row, col } = parseA1(ref)
    map.set(`${sheet}/${row}/${col}`, info)
  }
  return (cell: Address) => map.get(`${cell.sheet}/${cell.row}/${cell.col}`)
}

function addr(ref: string, sheet = 0): Address {
  const { row, col } = parseA1(ref)
  return { sheet, row, col }
}

const udfs = (table: Record<string, number>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

// Local helper solely to verify postfix op equivalence (never evaluates VBA).
function evalOps(ops: readonly Op[], refs: readonly number[], callFn: (name: string, mod: number, args: number[]) => number): number {
  const stack: number[] = []
  for (const op of ops) {
    if (op.kind === 'number') stack.push(op.value)
    else if (op.kind === 'ref') stack.push(refs[op.index]!)
    else if (op.kind === 'neg') stack.push(-stack.pop()!)
    else if (op.kind === 'call') {
      const args = stack.splice(stack.length - op.argc, op.argc)
      stack.push(callFn(op.name, op.module, args))
    } else {
      const b = stack.pop()!, a = stack.pop()!
      stack.push(op.kind === '+' ? a + b : op.kind === '-' ? a - b : op.kind === '*' ? a * b : a / b)
    }
  }
  expect(stack).toHaveLength(1)
  return stack[0]!
}

describe('planChain', () => {
  it('plans a single UDF cell including module index 0, zero-arg calls, and decimal literals', () => {
    const read = makeSheet({
      A1: { value: 10 },
      B1: { value: 0 },
      C1: { formula: '=Tax(A1, B1, 0.08, .5) + BaseRate()', value: -99 },
    })
    const chain = planChain(addr('C1'), read, udfs({ Tax: 0, BaseRate: 2 }))
    expect(chain).toEqual({
      cells: [{
        cell: addr('C1'),
        ops: [
          { kind: 'number', value: 10 },
          { kind: 'number', value: 0 },
          { kind: 'number', value: 0.08 },
          { kind: 'number', value: 0.5 },
          { kind: 'call', name: 'Tax', module: 0, argc: 4 },
          { kind: 'call', name: 'BaseRate', module: 2, argc: 0 },
          { kind: '+' },
        ],
      }],
    })
  })

  it('plans transitive same-sheet precedents in topological order and ignores stale errors on formula cells', () => {
    const read = makeSheet({
      A2: { value: 5 },
      B2: { formula: 'UnitTax(A2)', value: '#NAME?', error: true },
      C2: { formula: '=B2 * $A$2', value: -1 },
      D2: { formula: 'C2 + 12.5', value: '#VALUE!', error: true },
    }, 2)
    const chain = planChain(addr('D2', 2), read, udfs({ UnitTax: 0 }))
    expect(chain.cells.map(c => c.cell)).toEqual([addr('B2', 2), addr('C2', 2), addr('D2', 2)])
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 5 },
      { kind: 'call', name: 'UnitTax', module: 0, argc: 1 },
    ])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'ref', index: 0 },
      { kind: 'number', value: 5 },
      { kind: '*' },
    ])
    expect(chain.cells[2]!.ops).toEqual([
      { kind: 'ref', index: 1 },
      { kind: 'number', value: 12.5 },
      { kind: '+' },
    ])
  })

  it('shares diamond DAG precedents once without duplicating cells or UDF counts', () => {
    const read = makeSheet({
      A1: { value: 4 },
      B1: { formula: 'Fee(A1)', value: 0 },
      C1: { formula: 'B1 + 1', value: 0 },
      D1: { formula: 'B1 * 2', value: 0 },
      E1: { formula: 'C1 + D1 + B1', value: 0 },
    })
    const chain = planChain(addr('E1'), read, udfs({ Fee: 1 }))
    expect(chain.cells.map(c => c.cell)).toEqual([addr('B1'), addr('C1'), addr('D1'), addr('E1')])
    expect(chain.cells[1]!.ops).toEqual([{ kind: 'ref', index: 0 }, { kind: 'number', value: 1 }, { kind: '+' }])
    expect(chain.cells[2]!.ops).toEqual([{ kind: 'ref', index: 0 }, { kind: 'number', value: 2 }, { kind: '*' }])
    expect(chain.cells[3]!.ops).toEqual([
      { kind: 'ref', index: 1 },
      { kind: 'ref', index: 2 },
      { kind: '+' },
      { kind: 'ref', index: 0 },
      { kind: '+' },
    ])
  })

  it('emits exact postfix precedence, associativity, parentheses, unary minus, and nested UDF calls', () => {
    const read = makeSheet({
      A1: { value: 10 },
      B1: { value: 3 },
      C1: { value: 2 },
      D1: { formula: '=Outer(Inner(-A1 * C1 + B1), (A1 - B1 - C1) / (8 / 4 / 2) - -(B1 + --C1))', value: 0 },
    })
    const chain = planChain(addr('D1'), read, udfs({ Outer: 0, Inner: 1 }))
    const ops = chain.cells[0]!.ops
    const out = evalOps(ops, [], (name, mod, args) => {
      if (name === 'Inner') { expect(mod).toBe(1); return args[0]! + 100 }
      expect([name, mod]).toEqual(['Outer', 0])
      return args[0]! * 10 + args[1]!
    })
    // Inner(-10*2 + 3) = 83; (10-3-2)/(8/4/2) - -(3 + 2) = 5/1 + 5 = 10; Outer(83, 10) = 840
    expect(out).toBe(840)
  })

  it('desugars SUM over single, rectangular, reversed, multi-arg, and formula-containing ranges', () => {
    const read = makeSheet({
      A1: { value: 1 },
      B1: { value: 2 },
      A2: { formula: 'Tax(A1)', value: 0 },
      B2: { value: 4 },
      C1: { value: 5 },
      D1: { formula: '=sum($B$2:$A$1, C1, A1:A1)', value: 0 },
    })
    const chain = planChain(addr('D1'), read, udfs({ Tax: 0 }))
    expect(chain.cells.map(c => c.cell)).toEqual([addr('A2'), addr('D1')])
    expect(chain.cells[1]!.ops).toEqual([
      { kind: 'number', value: 1 },
      { kind: 'number', value: 2 },
      { kind: '+' },
      { kind: 'ref', index: 0 },
      { kind: '+' },
      { kind: 'number', value: 4 },
      { kind: '+' },
      { kind: 'number', value: 5 },
      { kind: '+' },
      { kind: 'number', value: 1 },
      { kind: '+' },
    ])
  })

  it('accepts extreme valid A1 coordinates and relative/absolute forms', () => {
    const read = makeSheet({
      XFD1048576: { value: 7 },
      A1: { formula: '=F($XFD$1048576) + F(xfd1048576)', value: 0 },
    })
    const chain = planChain(addr('A1'), read, udfs({ F: 0 }))
    expect(chain.cells).toHaveLength(1)
    expect(chain.cells[0]!.ops).toEqual([
      { kind: 'number', value: 7 },
      { kind: 'call', name: 'F', module: 0, argc: 1 },
      { kind: 'number', value: 7 },
      { kind: 'call', name: 'F', module: 0, argc: 1 },
      { kind: '+' },
    ])
  })

  it('does not invoke resolve for SUM or plain cell references', () => {
    const seen: string[] = []
    const read = makeSheet({
      A1: { value: 2 },
      A2: { value: 3 },
      B1: { formula: '=SUM(A1:A2) + Bonus(A1)', value: 0 },
    })
    planChain(addr('B1'), read, name => {
      seen.push(name)
      return name === 'Bonus' ? 0 : undefined
    })
    expect(seen).toEqual(['Bonus'])
  })

  describe('unsupported refusals', () => {
    it('rejects missing or non-formula target and invalid target coordinates', () => {
      const read = makeSheet({ A1: { value: 5 } })
      expect(() => planChain(addr('A1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
      expect(() => planChain(addr('B1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
      expect(() => planChain({ sheet: -1, row: 0, col: 0 }, read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
      expect(() => planChain({ sheet: 0, row: 1_048_576, col: 0 }, read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
    })

    it('requires at least one UDF call in the chain', () => {
      const read = makeSheet({
        A1: { value: 2 },
        A2: { value: 3 },
        B1: { formula: '=SUM(A1:A2) * 2', value: 10 },
      })
      expect(() => planChain(addr('B1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(no UDF/)
    })

    it('rejects direct, indirect, and SUM cycles', () => {
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: '=F(A1)', value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroUnsupportedError \(formula cycle/)
      expect(() => planChain(addr('A1'), makeSheet({
        A1: { formula: '=B1 + F(1)', value: 0 },
        B1: { formula: '=A1', value: 0 },
      }), udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(formula cycle/)
      expect(() => planChain(addr('A1'), makeSheet({
        A1: { formula: '=SUM(A1:A2) + F(1)', value: 0 },
        A2: { value: 1 },
      }), udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(formula cycle/)
    })

    it.each<[string, CellInfo | undefined]>([
      ['missing', undefined],
      ['blank', { value: null }],
      ['error', { value: '#DIV/0!', error: true }],
      ['string', { value: '10' }],
      ['boolean', { value: true }],
      ['NaN', { value: Number.NaN }],
      ['Infinity', { value: Number.POSITIVE_INFINITY }],
    ])('rejects %s non-formula leaf input', (_label, leaf) => {
      const cells: Record<string, CellInfo> = { B1: { formula: '=F(A1)', value: 0 } }
      if (leaf) cells.A1 = leaf
      expect(() => planChain(addr('B1'), makeSheet(cells), udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
    })

    it('rejects missing/blank/error cells inside a SUM range', () => {
      const read = makeSheet({
        A1: { value: 1 },
        A2: { value: null },
        B1: { formula: '=SUM(A1:A2) + F(A1)', value: 0 },
      })
      expect(() => planChain(addr('B1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(blank/)
    })

    it.each([
      '=F(Sheet2!A1)',
      "=F('Sheet 2'!A1)",
      '=F([Book2.xlsx]Sheet1!A1)',
      '=SUM(Sheet2!A1:A2) + F(1)',
      '=SUM(A1:Sheet2!A2) + F(1)',
      '=F(Table1[Amount])',
    ])('rejects external or structured reference: %s', formula => {
      const read = makeSheet({ A1: { value: 1 }, B1: { formula, value: 0 } })
      expect(() => planChain(addr('B1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
    })

    it.each([
      '=NOW() + F(1)',
      '=TODAY() + F(1)',
      '=RAND() + F(1)',
      '=INDIRECT("A1") + F(1)',
      '=OFFSET(A1, 1, 0) + F(1)',
      '=AVERAGE(A1:A2) + F(1)',
      '=IF(A1, 1, 2) + F(1)',
      '=UnknownFn(A1)',
    ])('rejects built-ins, volatiles, and unresolved functions: %s', formula => {
      const read = makeSheet({ A1: { value: 1 }, A2: { value: 2 }, B1: { formula, value: 0 } })
      expect(() => planChain(addr('B1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
    })

    it.each([
      '',
      '=',
      '   ',
      '=F(+A1)',
      '=F(1e5)',
      '=F(1.)',
      '=F(1.2.3)',
      '=F(A1) 2',
      '=F(A1',
      '=()',
      '=F(A1,)',
      '=F(A1,,A2)',
      '=F(A1:A2)',
      '=A1:A2 + F(1)',
      '=SUM() + F(1)',
      '=SUM(1, 2) + F(1)',
      '=SUM(A1 + A2) + F(1)',
      '=SUM(A:A) + F(1)',
      '=SUM(1:1) + F(1)',
      '=SUM(A1:A2:A3) + F(1)',
      '=SUM(A1,) + F(1)',
      '=F("text")',
      '=F(TRUE)',
      '=F(A1) > 0',
      '=F(A1) ^ 2',
      '=F(A1) & 1',
      '=F(A1)%',
      '=F(XFE1)',
      '=F(A1048577)',
      '=F(A0)',
      '=F(TaxRate)',
      '=F (A1)',
      '=$F(A1)',
    ])('rejects unsupported syntax: %s', formula => {
      const read = makeSheet({ A1: { value: 1 }, A2: { value: 2 }, B1: { formula, value: 0 } })
      expect(() => planChain(addr('B1'), read, udfs({ F: 0 }))).toThrow(/^MacroUnsupportedError \(/)
    })

    it('does not echo untrusted function or identifier names in error text', () => {
      const badFn = makeSheet({ A1: { formula: '=SecretFunctionName(1)', value: 0 } })
      let err: unknown
      try { planChain(addr('A1'), badFn, udfs({ F: 0 })) } catch (e) { err = e }
      expect(err).toBeInstanceOf(Error)
      expect((err as Error).message).toBe('MacroUnsupportedError (function)')
      expect((err as Error).message).not.toContain('SecretFunctionName')

      const badIdent = makeSheet({ A1: { formula: '=F(SecretIdentifierToken)', value: 0 } })
      err = undefined
      try { planChain(addr('A1'), badIdent, udfs({ F: 0 })) } catch (e) { err = e }
      expect(err).toBeInstanceOf(Error)
      expect((err as Error).message).toBe('MacroUnsupportedError (identifier)')
      expect((err as Error).message).not.toContain('SecretIdentifierToken')
    })

    it('rejects non-safe large numeric literals and underflow to zero while accepting exact safe numbers and zero', () => {
      const ok = makeSheet({ A1: { formula: '=F(9007199254740991, 0, 0.000)', value: 0 } })
      expect(planChain(addr('A1'), ok, udfs({ F: 0 })).cells[0]!.ops).toEqual([
        { kind: 'number', value: 9007199254740991 },
        { kind: 'number', value: 0 },
        { kind: 'number', value: 0 },
        { kind: 'call', name: 'F', module: 0, argc: 3 },
      ])

      for (const bad of [
        '=F(9007199254740992)',
        '=F(99999999999999999999)',
        `=F(0.${'0'.repeat(325)}1)`,
      ]) {
        expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: bad, value: 0 } }), udfs({ F: 0 })))
          .toThrow(/^MacroUnsupportedError \(numeric precision/)
      }
    })

    it('ignores stale cached errors on formula precedents including inside SUM while rejecting error leaves', () => {
      const read = makeSheet({
        A1: { value: 4 },
        B1: { formula: '=F(A1)', value: '#NAME?', error: true },
        B2: { formula: '=B1 * 2', value: '#VALUE!', error: true },
        C1: { formula: '=SUM(B1:B2)', value: '#REF!', error: true },
      })
      const chain = planChain(addr('C1'), read, udfs({ F: 0 }))
      expect(chain.cells.map(c => c.cell)).toEqual([addr('B1'), addr('B2'), addr('C1')])
    })

    it('rejects negative or non-integer module index from resolve', () => {
      const read = makeSheet({ A1: { formula: '=F(1)', value: 0 } })
      expect(() => planChain(addr('A1'), read, () => -1)).toThrow(/^MacroUnsupportedError \(/)
      expect(() => planChain(addr('A1'), read, () => 1.5)).toThrow(/^MacroUnsupportedError \(/)
    })
  })

  describe('resource limits', () => {
    it('enforces combined cell and expression recursion depth bound of 32', () => {
      // 32 flat formula cells with the UDF at the top (depth 1..32) passes; 33 fails.
      const makeFlat = (depth: number) => {
        const entries: Record<string, CellInfo> = {
          A1: { value: 1 },
          B1: { formula: '=A1 + 1', value: 0 },
        }
        for (let i = 2; i < depth; i++) {
          entries[`B${i}`] = { formula: `=B${i - 1} + 1`, value: 0 }
        }
        entries[`B${depth}`] = { formula: `=B${depth - 1} + F(1)`, value: 0 }
        return makeSheet(entries)
      }
      expect(planChain(addr('B32'), makeFlat(32), udfs({ F: 0 })).cells).toHaveLength(32)
      expect(() => planChain(addr('B33'), makeFlat(33), udfs({ F: 0 }))).toThrow(/^MacroLimitError \(recursion depth/)

      // 32 consecutive cells each wrapping the precedent reference in 30 parentheses
      // must trip the combined depth cap rather than multiplying exprDepth * cellDepth.
      const nestedEntries: Record<string, CellInfo> = { A1: { value: 1 }, B1: { formula: '=F(A1)', value: 0 } }
      for (let i = 2; i <= 32; i++) {
        nestedEntries[`B${i}`] = { formula: '=' + '('.repeat(30) + `B${i - 1}` + ')'.repeat(30), value: 0 }
      }
      expect(() => planChain(addr('B32'), makeSheet(nestedEntries), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(recursion depth/)

      // Even 2 cells whose parens add up past 32 fail combined recursion depth.
      const twoCells = makeSheet({
        A1: { value: 1 },
        B1: { formula: '=' + '('.repeat(16) + 'F(A1)' + ')'.repeat(16), value: 0 },
        B2: { formula: '=' + '('.repeat(16) + 'B1' + ')'.repeat(16), value: 0 },
      })
      expect(() => planChain(addr('B2'), twoCells, udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(recursion depth/)
    })

    it('enforces expression depth bound of 32 for parentheses and unary negation', () => {
      const okParens = '('.repeat(30) + 'F(1)' + ')'.repeat(30)
      const tooDeepParens = '('.repeat(31) + 'F(1)' + ')'.repeat(31)
      expect(planChain(addr('A1'), makeSheet({ A1: { formula: okParens, value: 0 } }), udfs({ F: 0 })).cells).toHaveLength(1)
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: tooDeepParens, value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(recursion depth/)

      const okNeg = '-'.repeat(30) + 'F(1)'
      const tooDeepNeg = '-'.repeat(31) + 'F(1)'
      expect(planChain(addr('A1'), makeSheet({ A1: { formula: okNeg, value: 0 } }), udfs({ F: 0 })).cells).toHaveLength(1)
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: tooDeepNeg, value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(recursion depth/)
    })

    it('enforces distinct formula cell cap from chainLimits.cells', () => {
      const buildWide = (leafFormulas: number) => {
        const entries: Record<string, CellInfo> = { A1: { value: 1 } }
        entries.B1 = { formula: '=F(A1)', value: 0 }
        for (let i = 2; i <= leafFormulas; i++) {
          entries[`B${i}`] = { formula: '=A1 + 1', value: 0 }
        }
        entries.C1 = { formula: `=SUM(B1:B${leafFormulas})`, value: 0 }
        return makeSheet(entries)
      }
      expect(planChain(addr('C1'), buildWide(chainLimits.cells - 1), udfs({ F: 0 })).cells).toHaveLength(chainLimits.cells)
      expect(() => planChain(addr('C1'), buildWide(chainLimits.cells), udfs({ F: 0 }))).toThrow(/^MacroLimitError \(formula cells/)
    })

    it('enforces UDF calls cap from chainLimits.calls', () => {
      const sumCalls = (n: number) => Array.from({ length: n }, () => 'F(1)').join(' + ')
      expect(planChain(addr('A1'), makeSheet({ A1: { formula: sumCalls(chainLimits.calls), value: 0 } }), udfs({ F: 0 })).cells).toHaveLength(1)
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: sumCalls(chainLimits.calls + 1), value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(UDF calls/)
    })

    it('enforces args per call cap from chainLimits.args for UDF and SUM', () => {
      const udfArgs = (n: number) => `=F(${Array.from({ length: n }, () => '1').join(',')})`
      expect(planChain(addr('A1'), makeSheet({ A1: { formula: udfArgs(chainLimits.args), value: 0 } }), udfs({ F: 0 })).cells).toHaveLength(1)
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: udfArgs(chainLimits.args + 1), value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(call arguments/)

      const sumArgs = (n: number) => `=SUM(${Array.from({ length: n }, () => 'A1').join(',')}) + F(1)`
      expect(planChain(addr('B1'), makeSheet({ A1: { value: 1 }, B1: { formula: sumArgs(chainLimits.args), value: 0 } }), udfs({ F: 0 })).cells).toHaveLength(1)
      expect(() => planChain(addr('B1'), makeSheet({ A1: { value: 1 }, B1: { formula: sumArgs(chainLimits.args + 1), value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(call arguments/)
    })

    it('enforces total ops cap from chainLimits.ops and rejects huge SUM rectangles immediately without scanning', () => {
      const extra = (chainLimits.ops - 2) / 2
      const exact = 'F(1)' + ' + 1'.repeat(extra)
      const over = 'F(1)' + ' + 1'.repeat(extra + 1)
      expect(planChain(addr('A1'), makeSheet({ A1: { formula: exact, value: 0 } }), udfs({ F: 0 })).cells[0]!.ops).toHaveLength(chainLimits.ops)
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: over, value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(total ops/)

      // Hostile full-sheet SUM rectangle must fail in O(1) before reading cells.
      let reads = 0
      const read = (cell: Address): CellInfo | undefined => {
        reads++
        if (cell.row === 0 && cell.col === 0) return { formula: '=SUM(A1:XFD1048576) + F(1)', value: 0 }
        return { value: 1 }
      }
      expect(() => planChain(addr('A1'), read, udfs({ F: 0 }))).toThrow(/^MacroLimitError \(total ops/)
      expect(reads).toBe(1)
    })

    it('enforces 8192 chars per formula and bounded total scanning across formulas', () => {
      const pad = (len: number) => '=F(1)' + ' '.repeat(len - 5)
      expect(planChain(addr('A1'), makeSheet({ A1: { formula: pad(8192), value: 0 } }), udfs({ F: 0 })).cells).toHaveLength(1)
      expect(() => planChain(addr('A1'), makeSheet({ A1: { formula: pad(8193), value: 0 } }), udfs({ F: 0 })))
        .toThrow(/^MacroLimitError \(formula length/)

      // 9 formulas of 8000 chars each = 72000 > 65536 scan budget.
      const entries: Record<string, CellInfo> = { A1: { value: 1 }, B1: { formula: '=F(A1)' + ' '.repeat(7994), value: 0 } }
      for (let i = 2; i <= 9; i++) {
        entries[`B${i}`] = { formula: `=B${i - 1}` + ' '.repeat(7996 - String(i - 1).length), value: 0 }
      }
      expect(() => planChain(addr('B9'), makeSheet(entries), udfs({ F: 0 }))).toThrow(/^MacroLimitError \(scan budget/)
    })
  })
})
