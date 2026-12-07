/**
 * Math alphanumeric styles: a letter, digit or Greek character with an OMML script (`m:scr`) and style (`m:sty`) →
 * its Mathematical Alphanumeric Symbols code point (Unicode U+1D400–U+1D7FF), including the letters that live in
 * Letterlike Symbols instead. A pair the block lacks (script Greek, italic digits…) keeps the plain code point.
 */
import type { RunStyle } from '../tree.js'

type Sty = 'p' | 'b' | 'i' | 'bi'
type Scr = RunStyle['scr']

/** Latin capital A starts; lowercase a is 26 after it in every alphabet. */
const LATIN: Partial<Record<string, number>> = {
  'roman-b': 0x1d400, 'roman-i': 0x1d434, 'roman-bi': 0x1d468,
  'script-p': 0x1d49c, 'script-b': 0x1d4d0,
  'fraktur-p': 0x1d504, 'fraktur-b': 0x1d56c,
  'double-struck-p': 0x1d538,
  'sans-serif-p': 0x1d5a0, 'sans-serif-b': 0x1d5d4, 'sans-serif-i': 0x1d608, 'sans-serif-bi': 0x1d63c,
  'monospace-p': 0x1d670,
}
const DIGITS: Partial<Record<string, number>> = {
  'roman-b': 0x1d7ce, 'double-struck-p': 0x1d7d8, 'sans-serif-p': 0x1d7e2, 'sans-serif-b': 0x1d7ec, 'monospace-p': 0x1d7f6,
}
/** Greek capital Alpha starts; the 58-entry order is Α–Ρ, ϴ, Σ–Ω, ∇, α–ω, ∂, ϵ, ϑ, ϰ, ϕ, ϱ, ϖ. */
const GREEK: Partial<Record<string, number>> = {
  'roman-b': 0x1d6a8, 'roman-i': 0x1d6e2, 'roman-bi': 0x1d71c, 'sans-serif-b': 0x1d756, 'sans-serif-bi': 0x1d790,
}
const GREEK_EXTRA: Record<number, number> = { 0x3f4: 17, 0x2207: 25, 0x2202: 51, 0x3f5: 52, 0x3d1: 53, 0x3f0: 54, 0x3d5: 55, 0x3f1: 56, 0x3d6: 57 }

/** Letters whose styled form is in Letterlike Symbols, keyed by alphabet start + offset. */
const HOLES: Record<number, number> = {
  [0x1d434 + 33]: 0x210e,
  [0x1d49c + 1]: 0x212c, [0x1d49c + 4]: 0x2130, [0x1d49c + 5]: 0x2131, [0x1d49c + 7]: 0x210b, [0x1d49c + 8]: 0x2110,
  [0x1d49c + 11]: 0x2112, [0x1d49c + 12]: 0x2133, [0x1d49c + 17]: 0x211b, [0x1d49c + 30]: 0x212f, [0x1d49c + 32]: 0x210a,
  [0x1d49c + 40]: 0x2134,
  [0x1d504 + 2]: 0x212d, [0x1d504 + 7]: 0x210c, [0x1d504 + 8]: 0x2111, [0x1d504 + 17]: 0x211c, [0x1d504 + 25]: 0x2128,
  [0x1d538 + 2]: 0x2102, [0x1d538 + 7]: 0x210d, [0x1d538 + 13]: 0x2115, [0x1d538 + 15]: 0x2119, [0x1d538 + 16]: 0x211a,
  [0x1d538 + 17]: 0x211d, [0x1d538 + 25]: 0x2124,
}

/** The alphabet key a (script, style) pair selects: script and fraktur ignore italic, double-struck and monospace ignore both. */
function key(scr: Scr, sty: Sty): string {
  switch (scr) {
    case 'roman': return `roman-${sty}`
    case 'script': case 'fraktur': return `${scr}-${sty === 'b' || sty === 'bi' ? 'b' : 'p'}`
    case 'double-struck': case 'monospace': return `${scr}-p`
    case 'sans-serif': return `sans-serif-${sty}`
  }
}

function greekOffset(cp: number): number | undefined {
  if (cp >= 0x391 && cp <= 0x3a9 && cp !== 0x3a2) return cp - 0x391
  if (cp >= 0x3b1 && cp <= 0x3c9) return 26 + cp - 0x3b1
  return GREEK_EXTRA[cp]
}

export function styledCodePoint(cp: number, scr: Scr, sty: Sty): number {
  const k = key(scr, sty)
  let offset: number | undefined
  let start: number | undefined
  if (cp >= 0x41 && cp <= 0x5a) [start, offset] = [LATIN[k], cp - 0x41]
  else if (cp >= 0x61 && cp <= 0x7a) [start, offset] = [LATIN[k], 26 + cp - 0x61]
  else if (cp >= 0x30 && cp <= 0x39) [start, offset] = [DIGITS[k], cp - 0x30]
  else if ((offset = greekOffset(cp)) !== undefined) start = GREEK[k]
  if (start === undefined || offset === undefined) return cp
  return HOLES[start + offset] ?? start + offset
}

/** Letters a run with no `m:sty` sets in italic: Latin letters and lowercase Greek. */
export function defaultItalic(cp: number): boolean {
  return (cp >= 0x41 && cp <= 0x5a) || (cp >= 0x61 && cp <= 0x7a) || (cp >= 0x3b1 && cp <= 0x3c9)
}
