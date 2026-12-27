import { parseCriterion } from './wire'

// Ordering rules for Range.Sort and matching rules for Range.AutoFilter,
// without any cell storage. The order of key classes is a convention that
// has not been measured against Excel.
export const SORT_MAX_CELLS = 4096, FILTER_MAX_CELLS = 4096
export const NUMBER_KEY = 0, TEXT_KEY = 1, BLANK_KEY = 2

// Excel collates punctuation by its own rules, a hyphen and an apostrophe
// among them. Letters, digits and spaces compare the same way in both.
export const sortText = (text: string) => /^[A-Za-z0-9 ]{1,255}$/.test(text)

function foldedOrder(a: string, b: string) {
  const x = a.toLowerCase(), y = b.toLowerCase()
  return x < y ? -1 : x > y ? 1 : 0
}

// Whether key b belongs strictly before key a. Ascending puts numbers before
// text. Descending reverses both, and a blank is last either way. Equal keys
// are never before each other, which keeps their rows in their first order.
export function keyBefore(descending: boolean,
  bClass: number, bNumber: number, bText: string,
  aClass: number, aNumber: number, aText: string) {
  if (bClass !== aClass) {
    if (bClass === BLANK_KEY || aClass === BLANK_KEY) return aClass === BLANK_KEY
    return descending ? bClass === TEXT_KEY : bClass === NUMBER_KEY
  }
  if (bClass === BLANK_KEY) return false
  const order = bClass === NUMBER_KEY ? bNumber - aNumber : foldedOrder(bText, aText)
  return descending ? order > 0 : order < 0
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

// A criterion that can only mean one exact text. A leading comparison
// operator or a wildcard has another meaning, and text that reads as a
// number or a Boolean could equal what such a cell displays.
export function filterText(text: string) {
  if (text !== text.trim() || /^[<>=]/.test(text)) return false
  return typeof parseCriterion(text)?.value === 'string'
}
