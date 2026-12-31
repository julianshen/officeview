import { comparisonNumber } from '../../core/worksheetMath'
import type { Syntax } from './syntax'
import { aggregateFirstCriterion, aggregateRange, aggregateValueRange, chainLimits, fitsSummaryRange, isLookupText, MAX_PRODUCT_RANGES, MAX_SUMMARY_RANGES, type SummaryKind, parseCriterion, validAggregateArity, type AggregateKind } from './wire'

type Scalar = number | string
type Criterion = NonNullable<ReturnType<typeof parseCriterion>>

// Conditions compare 15 significant digits of the input and the criterion, as
// Excel does. The caller normalizes a numeric criterion once. Results stay raw.
function matches(s: Syntax, t: number, input: Scalar, { op, value }: Criterion) {
  if (typeof input === 'string') {
    s.spend(t, Math.ceil(input.length / 16))
    if (typeof value !== 'string' || !isLookupText(input)) s.fail('Unsupported', 'aggregate type', t)
    return (input.toLowerCase() === value) === (op === '=')
  }
  if (typeof value !== 'number' || !Number.isFinite(input)) return s.fail('Unsupported', 'aggregate type', t)
  input = comparisonNumber(input)
  switch (op) {
    case '=': return input === value
    case '<>': return input !== value
    case '<': return input < value
    case '>': return input > value
    case '<=': return input <= value
    case '>=': return input >= value
    default: return s.fail('Unsupported', 'aggregate criterion', t)
  }
}

// Argument positions are in Excel source order. Only the two internal
// adapters supply these readers. No workbook objects enter a formula chain.
export function aggregate(s: Syntax, t: number, kind: AggregateKind, argc: number,
  rows: (arg: number) => number, cols: (arg: number) => number,
  criterion: (arg: number) => Scalar, read: (arg: number, index: number) => Scalar): number {
  if (!validAggregateArity(kind, argc)) s.fail('Unsupported', 'aggregate arguments', t)
  const height = rows(0), width = cols(0)
  if (!Number.isInteger(height) || !Number.isInteger(width) || height < 1 || width < 1)
    s.fail('Unsupported', 'aggregate shape', t)
  if (height > chainLimits.rangeCells || width > Math.floor(chainLimits.rangeCells / height))
    s.fail('Limit', 'range elements', t)
  for (let i = 1; i < argc; i++) {
    if (aggregateRange(kind, i) && (rows(i) !== height || cols(i) !== width))
      s.fail('Unsupported', 'aggregate shape', t)
  }
  const size = height * width
  const values = aggregateValueRange(kind, argc)
  let result = 0, matchesFound = 0
  // Scratch is released on each call, including inside loops. Inspect every
  // element even if an earlier condition has already excluded that position.
  s.withFrames(() => {
    const excluded = s.words(size)
    for (let i = aggregateFirstCriterion(kind); i < argc; i += 2) {
      const raw = criterion(i)
      s.spend(t, typeof raw === 'string' ? 1 + Math.ceil(raw.length / 16) : 1)
      const test = parseCriterion(raw) ?? s.fail('Unsupported', 'aggregate criterion', t)
      if (typeof test.value === 'number') test.value = comparisonNumber(test.value)
      for (let j = 0; j < size; j++) {
        s.spend(t)
        if (!matches(s, t, read(i - 1, j), test)) excluded[j] = 1
      }
    }
    for (let j = 0; j < size; j++) {
      s.spend(t)
      const value = values < 0 ? 1 : read(values, j)
      if (typeof value !== 'number' || !Number.isFinite(value)) return s.fail('Unsupported', 'aggregate type', t)
      if (excluded[j]) continue
      // Seed extrema with the first match. Zero is only the empty result.
      if (kind === 'minifs') result = matchesFound ? Math.min(result, value) : value
      else if (kind === 'maxifs') result = matchesFound ? Math.max(result, value) : value
      else result += value
      if (!Number.isFinite(result)) s.fail('Runtime', 'overflow', t)
      matchesFound++
    }
  })
  if (kind === 'averageif' || kind === 'averageifs') {
    if (!matchesFound) s.fail('Runtime', 'division by zero', t)
    return result / matchesFound
  }
  return result
}

// SUM over one rectangle is the one-factor case. Read in row-major order,
// including factors after zero. Never materialize an intermediate array.
export function sumProduct(s: Syntax, t: number, argc: number,
  rows: (arg: number) => number, cols: (arg: number) => number,
  read: (arg: number, index: number) => Scalar) {
  if (!Number.isInteger(argc) || argc < 1 || argc > MAX_PRODUCT_RANGES)
    s.fail('Unsupported', 'product arguments', t)
  const height = rows(0), width = cols(0)
  for (let i = 0; i < argc; i++) {
    s.spend(t)
    const h = rows(i), w = cols(i)
    if (!Number.isInteger(h) || !Number.isInteger(w) || h < 1 || w < 1)
      s.fail('Unsupported', 'product shape', t)
    if (h > chainLimits.rangeCells || w > Math.floor(chainLimits.rangeCells / h))
      s.fail('Limit', 'range elements', t)
    if (h !== height || w !== width) s.fail('Unsupported', 'product shape', t)
  }
  let total = 0
  for (let j = 0; j < height * width; j++) {
    let product = 1
    for (let i = 0; i < argc; i++) {
      s.spend(t)
      const value = read(i, j)
      if (typeof value !== 'number' || !Number.isFinite(value)) return s.fail('Unsupported', 'expected number', t)
      product *= value
      if (!Number.isFinite(product)) s.fail('Runtime', 'overflow', t)
    }
    s.spend(t)
    total += product
    if (!Number.isFinite(total)) s.fail('Runtime', 'overflow', t)
  }
  return total
}

// Range-only statistics. A skipped cell contributes neither a value nor a
// divisor. Even COUNT visits the full input so a late error aborts the run.
export function summarize(s: Syntax, t: number, kind: SummaryKind | 'sum' | 'counta', argc: number,
  rows: (arg: number) => number, cols: (arg: number) => number,
  read: (arg: number, index: number) => number | undefined, tableSubtotal = false) {
  if (!Number.isInteger(argc) || argc < 1 || argc > MAX_SUMMARY_RANGES)
    s.fail('Unsupported', 'summary arguments', t)
  let count = 0, result = 0
  for (let i = 0; i < argc; i++) {
    s.spend(t)
    const h = rows(i), w = cols(i)
    if (!Number.isInteger(h) || !Number.isInteger(w) || h < 1 || w < 1)
      s.fail('Unsupported', 'range dimensions', t)
    if (!fitsSummaryRange(h, w, tableSubtotal))
      s.fail('Limit', 'range elements', t)
    for (let j = 0; j < h * w; j++) {
      s.spend(t)
      const value = read(i, j)
      if (value === undefined) continue
      if (!Number.isFinite(value)) s.fail('Unsupported', 'expected number', t)
      if (kind === 'average' || kind === 'sum') {
        result += value
        if (!Number.isFinite(result)) s.fail('Runtime', 'overflow', t)
      } else if (kind === 'min' && (!count || value < result)) result = value
      else if (kind === 'max' && (!count || value > result)) result = value
      count++
    }
  }
  if (kind === 'count' || kind === 'counta') return count
  if (kind !== 'average') return result
  if (!count) s.fail('Runtime', 'division by zero', t)
  return result / count
}
