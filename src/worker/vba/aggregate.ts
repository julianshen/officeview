import type { Syntax } from './syntax'
import { aggregateRange, chainLimits, isLookupText, parseCriterion, validAggregateArity, type AggregateKind } from './wire'

type Scalar = number | string
type Criterion = NonNullable<ReturnType<typeof parseCriterion>>

function matches(s: Syntax, t: number, input: Scalar, { op, value }: Criterion) {
  if (typeof input === 'string') {
    s.spend(t, Math.ceil(input.length / 16))
    if (typeof value !== 'string' || !isLookupText(input)) s.fail('Unsupported', 'aggregate type', t)
    return (input.toLowerCase() === value) === (op === '=')
  }
  if (typeof value !== 'number' || !Number.isFinite(input)) return s.fail('Unsupported', 'aggregate type', t)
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
  const sum = kind === 'sumifs' ? 0 : kind === 'sumif' ? argc === 3 ? 2 : 0 : -1
  let total = 0
  // Scratch is released on each call, including inside loops. Inspect every
  // element even if an earlier condition has already excluded that position.
  s.withFrames(() => {
    const excluded = s.words(size)
    for (let i = kind === 'sumifs' ? 2 : 1; i < argc; i += 2) {
      const raw = criterion(i)
      s.spend(t, typeof raw === 'string' ? 1 + Math.ceil(raw.length / 16) : 1)
      const test = parseCriterion(raw) ?? s.fail('Unsupported', 'aggregate criterion', t)
      for (let j = 0; j < size; j++) {
        s.spend(t)
        if (!matches(s, t, read(i - 1, j), test)) excluded[j] = 1
      }
    }
    for (let j = 0; j < size; j++) {
      s.spend(t)
      const add = sum < 0 ? 1 : read(sum, j)
      if (typeof add !== 'number' || !Number.isFinite(add)) return s.fail('Unsupported', 'aggregate type', t)
      if (!excluded[j]) total += add
      if (!Number.isFinite(total)) s.fail('Runtime', 'overflow', t)
    }
  })
  return total
}
