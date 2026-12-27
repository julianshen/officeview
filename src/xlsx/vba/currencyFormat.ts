// Conservative recognition of saved XLSX currency formats. This is a
// heuristic recognizer only — it makes no claim of native Excel parity for
// exotic or locale-dependent formats. When a format code is present it
// decides alone (mirroring isDateNumberStyle); the built-in id is used only
// for formats saved without a code. The scan is a single linear pass with
// no regular expressions.

// Built-in accounting ids: 5-8 ($ accounting) and 42/44 ($ accounting with
// padding). 41/43 are the symbol-less accounting forms and do not count.
const BUILT_IN = new Set([5, 6, 7, 8, 42, 44])
// $ dollar, € euro, £ pound, ¥ and ￥ yen (all single UTF-16 code units).
const SYMBOLS = new Set(['$', '€', '£', '¥', '￥'])

export function recognizesCurrency(id: number, code?: string): boolean {
  if (code !== undefined) return hasCurrencySymbol(code)
  return BUILT_IN.has(id)
}

// [$$-409] and [$€-407] carry the currency literal; [$-409] is a locale
// tag only and is not evidence (same reading as cellFormat's sections()).
function bracketIsCurrency(tag: string): boolean {
  if (!tag.startsWith('$')) return false
  const dash = tag.indexOf('-', 1)
  const symbol = dash < 0 ? tag.slice(1) : tag.slice(1, dash)
  for (const ch of symbol) if (SYMBOLS.has(ch)) return true
  return false
}

// Only the positive/negative/zero sections count; a symbol appearing only
// in a fourth (text) section is not a currency format. Symbols inside
// quoted literals or after a backslash escape are literal text, not
// currency tokens, and `_`/`*` padding consumes the following character.
function hasCurrencySymbol(code: string): boolean {
  let section = 0
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]
    if (ch === '"') {
      i++
      while (i < code.length) {
        if (code[i] === '"') {
          if (code[i + 1] === '"') { i += 2; continue }
          break
        }
        i++
      }
    } else if (ch === '\\') {
      i++
    } else if (ch === '[') {
      const end = code.indexOf(']', i + 1)
      if (end < 0) return false
      if (bracketIsCurrency(code.slice(i + 1, end))) return true
      i = end
    } else if (ch === ';') {
      if (++section >= 3) return false
    } else if (ch === '_' || ch === '*') {
      i++
    } else if (SYMBOLS.has(ch)) {
      return true
    }
  }
  return false
}
