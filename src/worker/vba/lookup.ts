import type { Syntax } from './syntax'
import { isLookupText } from './wire'

// Zero selects MATCH on a vector. VLOOKUP selects a one-based output
// column. A text key searches text and returns only numeric columns. Validate
// every input, even those after a duplicate. read is told which type is due.
export function exactLookup(s: Syntax, t: number, key: number | string, area: number, width: number, column: number,
  read: (index: number, text: boolean) => number | string): number {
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
  if (selected < 0) s.fail('Runtime', 'lookup not found', t)
  return result
}
