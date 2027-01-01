import { comparisonNumber } from '../../core/worksheetMath'
import { parseCriterion } from './wire'

// Ordering rules for Range.Sort and matching rules for Range.AutoFilter,
// without any cell storage. The order of key classes is a convention that
// has not been measured against Excel.
export const SORT_MAX_CELLS = 4096
export const NUMBER_KEY = 0, TEXT_KEY = 1, BLANK_KEY = 2

// Excel collates punctuation by its own rules, a hyphen and an apostrophe
// among them. Letters, digits and spaces compare the same way in both.
export const sortText = (text: string) => /^[A-Za-z0-9 ]{1,255}$/.test(text)

function foldedOrder(a: string, b: string) {
  const x = a.toLowerCase(), y = b.toLowerCase()
  return x < y ? -1 : x > y ? 1 : 0
}

// A negative result puts b before a. Blanks stay last in either direction.
// Zero lets the caller continue to the next key, including for two blanks.
export function compareKey(descending: boolean,
  bClass: number, bNumber: number, bText: string,
  aClass: number, aNumber: number, aText: string) {
  if (bClass !== aClass) {
    if (bClass === BLANK_KEY || aClass === BLANK_KEY) return bClass - aClass
    return descending ? aClass - bClass : bClass - aClass
  }
  if (bClass === BLANK_KEY) return 0
  const order = bClass === NUMBER_KEY ? bNumber - aNumber : foldedOrder(bText, aText)
  return descending ? -order : order
}

// Sort the first count entries of order. Merging takes from the right run
// only when its entry is strictly before, so the sort is stable. scratch has
// room for count entries.
export function stableSort(order: Int32Array, scratch: Int32Array, count: number, before: (b: number, a: number) => boolean) {
  let from = order, to = scratch
  for (let width = 1; width < count; width *= 2) {
    for (let low = 0; low < count; low += 2 * width) {
      const middle = Math.min(low + width, count), high = Math.min(low + 2 * width, count)
      let i = low, j = middle
      for (let k = low; k < high; k++)
        to[k] = j < high && (i >= middle || before(from[j], from[i])) ? from[j++] : from[i++]
    }
    const swap = from
    from = to
    to = swap
  }
  if (from !== order) order.set(from.subarray(0, count))
}

// Move rows so that position i receives the row that order[i] names. Each
// cycle saves its first row and then pulls every other row into place, so no
// row is overwritten before it is read. order is left as the identity.
export function applyOrder(order: Int32Array, count: number,
  save: (row: number) => void, move: (to: number, from: number) => void, restore: (to: number) => void) {
  for (let start = 0; start < count; start++) {
    if (order[start] === start) continue
    save(start)
    let at = start
    for (let from = order[at]; from !== start; from = order[at]) {
      move(at, from)
      order[at] = at
      at = from
    }
    restore(at)
    order[at] = at
  }
}

// A bare string is an exact label. Require a comparison operator for
// numeric strings, so identifiers such as "007" cannot silently become 7.
type FilterCriterion = { op: string; value: number | string | null }

export function filterCriterion(input: number | string): FilterCriterion | undefined {
  if (input === '=' || input === '<>') return { op: input, value: null }
  const parsed = parseCriterion(input)
  if (!parsed || typeof input === 'number') return parsed
  if (typeof parsed.value === 'number')
    return /^(?:<=|>=|<>|=|<|>)[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(input) ? parsed : undefined
  if (input !== input.trim() || /^[<>=]/.test(input)) return
  return parsed
}

// The caller supplies folded ASCII labels and uses null for a blank. Numbers
// compare at 15 significant digits, as measured in Excel: "=0.3" keeps
// 0.1 + 0.2 and ">0.3" hides it. The caller admits only cells that show their
// stored number, so a displayed value never differs further than that.
export function filterMatches({ op, value }: FilterCriterion, cell: string | number | boolean | null) {
  if (value === null) return (cell === null) === (op === '=')
  if (typeof value === 'string') return cell === value
  if (typeof cell !== 'number') return false
  cell = comparisonNumber(cell)
  value = comparisonNumber(value)
  switch (op) {
    case '=': return cell === value
    case '<>': return cell !== value
    case '>': return cell > value
    case '>=': return cell >= value
    case '<': return cell < value
    case '<=': return cell <= value
    default: return false
  }
}
