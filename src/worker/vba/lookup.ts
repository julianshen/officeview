import type { Syntax } from './syntax'
import { chainLimits, isLookupText } from './wire'

// Zero selects MATCH on a vector. VLOOKUP selects a one-based output
// column. A text key searches text and returns only numeric columns. Validate
// every input, even those after a duplicate. read is told which type is due.
export function exactLookup(s: Syntax, t: number, key: number | string, area: number, width: number, column: number,
  read: (index: number, text: boolean) => number | string, miss?: number): number {
  const lookupText = (value: number | string) => {
    if (typeof value !== 'string') return s.fail('Unsupported', 'lookup text', t)
    s.spend(t, Math.ceil(value.length / 16))
    if (!isLookupText(value)) s.fail('Unsupported', 'lookup text', t)
    return value.toLowerCase()
  }
  const textual = typeof key === 'string'
  if (textual && column === 1) s.fail('Unsupported', 'lookup column', t)
  const wanted = textual ? lookupText(key) : key
  let selected = -1, result = 0
  for (let i = 0; i < area; i++) {
    s.spend(t)
    const searched = !column || i % width === 0, text = textual && searched
    const cell = read(i, text), value = text ? lookupText(cell) : cell
    if (!text && typeof value !== 'number') return s.fail('Unsupported', 'expected number', t)
    if (selected < 0 && searched && wanted === value) selected = column ? i + column - 1 : i
    if (i === selected) result = column ? Number(value) : i + 1
  }
  if (selected < 0) return miss ?? s.fail('Runtime', 'lookup not found', t)
  return result
}

type CellReader = (index: number) => number | string

// Coordinates and dimensions stay ordinary numbers until the bounds check.
// Validate the whole rectangle, even a return vector on a fallback path.
function selectedNumber(s: Syntax, t: number, size: number, selected: number, read: CellReader) {
  let result = 0
  for (let i = 0; i < size; i++) {
    s.spend(t)
    const value = read(i)
    if (typeof value !== 'number' || !Number.isFinite(value)) return s.fail('Unsupported', 'expected number', t)
    if (i === selected) result = value
  }
  return result
}

export function indexValue(s: Syntax, t: number, height: number, width: number, row: number,
  column: number | undefined, read: CellReader) {
  if (height * width > chainLimits.rangeCells) s.fail('Limit', 'range elements', t)
  if (column === undefined && width !== 1) s.fail('Unsupported', 'index column', t)
  const col = column ?? 1
  if (!Number.isInteger(row) || !Number.isInteger(col) || row < 1 || col < 1 || row > height || col > width)
    s.fail('Runtime', 'index bounds', t)
  return selectedNumber(s, t, height * width, (row - 1) * width + col - 1, read)
}

export function checkVectors(s: Syntax, t: number, height: number, width: number, outRows: number, outCols: number) {
  if (height * width > chainLimits.rangeCells || outRows * outCols > chainLimits.rangeCells)
    s.fail('Limit', 'range elements', t)
  if ((height !== 1 && width !== 1) || height !== outRows || width !== outCols)
    s.fail('Unsupported', 'lookup vector', t)
}

export function xlookup(s: Syntax, t: number, key: number | string, size: number, keys: CellReader,
  returns: CellReader, fallback: number | undefined) {
  // MATCH positions start at one. Zero means absent, never a selected value.
  const position = exactLookup(s, t, key, size, 1, 0, keys, 0)
  const result = selectedNumber(s, t, size, position - 1, returns)
  if (!position) return fallback ?? s.fail('Runtime', 'lookup not found', t)
  return result
}
