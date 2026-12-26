import { expect } from 'vitest'
import type { CellInfo, NamedRange } from '../../src/xlsx/vba/chain'
import type { Address } from '../../src/xlsx/vba/overlay'
import { parseA1 } from '../../src/xlsx/view/coordinates'

export function addr(ref: string, sheet = 0): Address {
  const { row, col } = parseA1(ref)
  return { sheet, row, col }
}

export function rect(firstRef: string, lastRef: string = firstRef, sheet = 0): NamedRange {
  return { first: addr(firstRef, sheet), last: addr(lastRef, sheet) }
}

export function makeWorkbook(sheets: Record<number, Record<string, CellInfo>>) {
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

export const udfs = (table: Record<string, number>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

export const names = (table: Record<string, NamedRange>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

export const sheetMap = (table: Record<string, number>) => {
  const lower = new Map(Object.entries(table).map(([k, v]) => [k.toLowerCase(), v]))
  return (name: string) => lower.get(name.toLowerCase())
}

export const tables = (spec: Record<string, Record<string, NamedRange>>) => {
  const map = new Map<string, Map<string, NamedRange>>()
  for (const [tName, cols] of Object.entries(spec)) {
    map.set(
      tName.toLowerCase(),
      new Map(Object.entries(cols).map(([cName, r]) => [cName.toLowerCase(), r])),
    )
  }
  return (name: string, column: string) => map.get(name.toLowerCase())?.get(column.toLowerCase())
}

export function rangeArgs(spec: Record<string, readonly number[]>) {
  const lower = new Map(Object.entries(spec).map(([k, v]) => [k.toLowerCase(), new Set(v)]))
  return (_mod: number, name: string, index: number) => lower.get(name.toLowerCase())?.has(index) ?? false
}

export function expectUnsupportedNoEcho(fn: () => unknown, forbiddenTokens: readonly string[] = [], label?: string) {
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
