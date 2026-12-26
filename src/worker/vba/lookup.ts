import type { Syntax } from './syntax'

// Zero selects MATCH on a vector. VLOOKUP selects a one-based output
// column. Validate every numeric input, even those after a duplicate.
export function exactLookup(s: Syntax, t: number, key: number, area: number, width: number, column: number,
  read: (index: number) => number) {
  let selected = -1, result = 0
  for (let i = 0; i < area; i++) {
    s.spend(t)
    const value = read(i)
    if (selected < 0 && (!column || i % width === 0) && key === value)
      selected = column ? i + column - 1 : i
    if (i === selected) result = column ? value : i + 1
  }
  if (selected < 0) s.fail('Runtime', 'lookup not found', t)
  return result
}
