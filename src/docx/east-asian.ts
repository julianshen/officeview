/**
 * Word's East Asian line rules (issue #259): where a line of Chinese or Japanese text may end (`w:kinsoku`), which
 * closing mark may stand past the right margin (`w:overflowPunct`), and where a gap goes between East Asian text and
 * Latin letters or digits (`w:autoSpaceDE`, `w:autoSpaceDN`).
 *
 * The lists are Word's defaults for Traditional Chinese, Simplified Chinese and Japanese taken together, since the
 * layout does not know a paragraph's language. They are not checked against [MS-OI29500]; a document's own lists
 * (`w:noLineBreaksBefore`, `w:noLineBreaksAfter`) are not read. Korean keeps breaking at spaces.
 */

/** Marks a line may not start with. */
const NO_BREAK_BEFORE = new Set([...
  '!%),.:;>?]}¢¨°·ˇˉ–—―‖’”•‥…‧‰′″›℃∶╴' +
  '、。〃々〉》」』】〕〗〞゛゜ゝゞ・ヽヾ' +
  '︰︱︳︴︶︸︺︼︾﹀﹂﹄﹏﹐﹑﹒﹔﹕﹖﹗﹚﹜﹞' +
  '！＂％＇），．：；？］｀｜｝～｡｣､･ﾞﾟ￠',
])

/** Marks a line may not end with. */
const NO_BREAK_AFTER = new Set([...'$([\\{£¥‘“‵〈《「『【〔〖〝︵︷︹︻︽︿﹁﹃﹙﹛﹝＄（［｛｢￡￥'])

/** Closing marks of East Asian text that may hang past the margin. Latin marks never do. */
const HANGS = new Set([...'、。，．：；？！｡､」』）〉》】〕'])

const inRanges = (cp: number, ranges: readonly (readonly [number, number])[]): boolean => ranges.some(([from, to]) => cp >= from && cp <= to)

/** Text a line may end after any character of: ideographs, kana, bopomofo, and East Asian marks and full-width forms. */
const BREAKABLE: readonly (readonly [number, number])[] = [
  [0x2e80, 0x2fdf], [0x3000, 0x312f], [0x3190, 0x33ff], [0x3400, 0x4dbf], [0x4e00, 0x9fff], [0xf900, 0xfaff],
  [0xfe30, 0xfe6f], [0xff00, 0xffef], [0x20000, 0x3134f],
]

/** Letters of East Asian text, which a gap separates from Latin letters and digits: no marks, no full-width forms. */
const LETTERS: readonly (readonly [number, number])[] = [
  [0x3005, 0x3007], [0x3041, 0x3096], [0x30a1, 0x30fa], [0x3105, 0x312f], [0x31a0, 0x31bf], [0x31f0, 0x31ff],
  [0x3400, 0x4dbf], [0x4e00, 0x9fff], [0xf900, 0xfaff], [0x20000, 0x3134f],
]

const LATIN_LETTERS: readonly (readonly [number, number])[] = [
  [0x41, 0x5a], [0x61, 0x7a], [0xc0, 0xd6], [0xd8, 0xf6], [0xf8, 0x24f], [0x370, 0x3ff], [0x400, 0x4ff],
]

export const isEastAsianBreakable = (cp: number): boolean => cp >= 0x2e80 && inRanges(cp, BREAKABLE)
export const isEastAsianLetter = (cp: number): boolean => cp >= 0x3005 && inRanges(cp, LETTERS)
const isLatinLetter = (cp: number): boolean => inRanges(cp, LATIN_LETTERS)
const isDigit = (cp: number): boolean => cp >= 0x30 && cp <= 0x39

/**
 * Whether a line may end between two characters of one word (no space between them): on either side of East Asian
 * text, and with `kinsoku` not before a mark that may not start a line nor after one that may not end it.
 */
export function breaksBetween(before: number, after: number, kinsoku: boolean): boolean {
  if (!isEastAsianBreakable(before) && !isEastAsianBreakable(after)) return false
  if (!kinsoku) return true
  return !NO_BREAK_BEFORE.has(String.fromCodePoint(after)) && !NO_BREAK_AFTER.has(String.fromCodePoint(before))
}

/** Whether `text` ends with a mark that may stand past the right margin. */
export function endsWithHangingMark(text: string): boolean {
  return text.length > 0 && HANGS.has(text[text.length - 1])
}

/** Whether Word sets a gap between these two neighbours: East Asian text beside a Latin letter (`de`) or a digit (`dn`). */
export function autoSpaceBetween(before: number, after: number, de: boolean, dn: boolean): boolean {
  const other = isEastAsianLetter(before) ? after : isEastAsianLetter(after) ? before : undefined
  if (other === undefined) return false
  return (de && isLatinLetter(other)) || (dn && isDigit(other))
}

/** The gap of `autoSpaceBetween`, as a share of the font size: a quarter of an em (measured at 12 pt only). */
export const AUTO_SPACE_EM = 0.25

/** Whether every character of `text` is East Asian breakable text: such neighbours join into one painted piece. */
export function isEastAsianText(text: string): boolean {
  for (const ch of text) if (!isEastAsianBreakable(ch.codePointAt(0)!)) return false
  return text.length > 0
}
