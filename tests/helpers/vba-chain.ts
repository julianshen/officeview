import { expect } from 'vitest'
import type { CellInfo, NamedRange, Op } from '../../src/xlsx/vba/chain'
import type { Address } from '../../src/xlsx/vba/overlay'
import { parseA1 } from '../../src/xlsx/view/coordinates'

export function makeSheet(entries: Record<string, CellInfo>, sheet = 0) {
  const map = new Map<string, CellInfo>()
  for (const [ref, info] of Object.entries(entries)) {
    const { row, col } = parseA1(ref)
    map.set(`${sheet}/${row}/${col}`, info)
  }
  return (cell: Address) => map.get(`${cell.sheet}/${cell.row}/${cell.col}`)
}

export function addr(ref: string, sheet = 0): Address {
  const { row, col } = parseA1(ref)
  return { sheet, row, col }
}

export const udfs = (table: Record<string, number>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

// Local helper solely to verify postfix op equivalence (never evaluates VBA).
export function evalOps(ops: readonly Op[], refs: readonly number[], callFn: (name: string, mod: number, args: number[]) => number): number {
  const stack: number[] = []
  for (const op of ops) {
    if (op.kind === 'number') stack.push(op.value)
    else if (op.kind === 'ref') stack.push(refs[op.index]!)
    else if (op.kind === 'range') throw new Error('scalar fixture expected')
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

export function rect(firstRef: string, lastRef: string = firstRef, sheet = 0): NamedRange {
  return { first: addr(firstRef, sheet), last: addr(lastRef, sheet) }
}

export const names = (table: Record<string, NamedRange>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

export function expectUnsupportedNoEcho(fn: () => unknown, forbiddenToken?: string) {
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
