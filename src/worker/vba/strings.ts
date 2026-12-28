import type { Scalars } from './scalars'
import { LIMIT, type Syntax } from './syntax'

// Nonempty literal patterns only. Bound the work even for repeated long
// prefixes. Every offset and result position counts UTF-16 code units.
function find(s: Syntax, t: number, text: string, pattern: string, from: number) {
  const last = text.length - pattern.length
  for (let i = from; i <= last; i++) {
    s.spend(t)
    if (text.charCodeAt(i) !== pattern.charCodeAt(0)) continue
    if (pattern.length === 1) return i
    s.spend(t, Math.ceil(pattern.length / 16))
    if (text.startsWith(pattern, i)) return i
  }
  return -1
}

export function instr(v: Scalars, slot: number, t: number, count: number) {
  const start = count === 3 ? v.stringIndex(slot, t, 1) : 1
  const text = v.text(slot + count - 2, t), pattern = v.text(slot + count - 1, t)
  if (start > text.length) return 0
  return pattern.length ? find(v.s, t, text, pattern, start - 1) + 1 : start
}

export function replace(v: Scalars, slot: number, t: number, count: number) {
  const text = v.text(slot, t), pattern = v.text(slot + 1, t), replacement = v.text(slot + 2, t)
  const start = count >= 4 ? v.stringIndex(slot + 3, t, 1) : 1
  const limit = count === 5 ? v.stringIndex(slot + 4, t, -1) : -1
  // VBA returns just the suffix starting at start. Matches do not overlap,
  // and the replacement is literal, including dollar signs.
  v.buildString(slot, t, append => {
    let from = Math.min(start - 1, text.length)
    for (let n = 0; pattern.length && n !== limit; n++) {
      const at = find(v.s, t, text, pattern, from)
      if (at < 0) break
      append(text, from, at)
      append(replacement)
      from = at + pattern.length
    }
    append(text, from)
  })
}

export function split(v: Scalars, slot: number, t: number, count: number, allocate: (size: number) => number) {
  const text = v.text(slot, t), delimiter = count >= 2 ? v.text(slot + 1, t) : ' '
  const limit = count === 3 ? v.stringIndex(slot + 2, t, -1) : -1
  // Empty arrays are distinct from erased arrays and have no representation.
  if (!text.length || !limit) v.s.fail('Unsupported', 'empty Split', t)
  // Size first, then fill the exact allocation. No temporary list of fields.
  function fields(dest?: number) {
    let from = 0
    for (let size = 1; ; size++) {
      v.s.spend(t)
      if (size > LIMIT.arrayElements) v.s.fail('Limit', 'array elements', t)
      const at = delimiter.length && size !== limit ? find(v.s, t, text, delimiter, from) : -1
      if (dest !== undefined) {
        const end = at < 0 ? text.length : at
        v.s.spend(t, Math.ceil((end - from) / 16))
        v.string(dest + size - 1, text.slice(from, end), t)
      }
      if (at < 0) return size
      from = at + delimiter.length
    }
  }
  const size = fields()
  fields(allocate(size))
}

export function join(v: Scalars, slot: number, t: number, count: number, start: number, size: number) {
  const delimiter = count ? v.text(slot, t) : ' '
  v.s.spend(t, size)
  v.buildString(slot, t, append => {
    for (let i = 0; i < size; i++) {
      if (i) append(delimiter)
      append(v.text(start + i, t))
    }
  })
}
