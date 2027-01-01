/**
 * Word's East Asian line rules (issue #259): where a line of Chinese or Japanese text may end (`w:kinsoku`), which
 * closing mark may stand past the right margin (`w:overflowPunct`), and where a gap goes between East Asian text and
 * Latin letters or digits (`w:autoSpaceDE`, `w:autoSpaceDN`).
 *
 * The layout does not know a paragraph's language, so the lists are those of Traditional Chinese, Simplified Chinese
 * and Japanese taken together:
 * - the marks that may not start or end a line are the defaults the standard gives for `w:kinsoku` (ECMA-376 Part 1
 *   §17.3.1.16); `·` and `．`, which only Simplified Chinese keeps from ending a line, may end one;
 * - the marks that may hang are the ones [MS-OI29500] lists for `w:overflowPunct` (Part 1 §17.3.1.21).
 * A document's own lists (`w:noLineBreaksBefore`, `w:noLineBreaksAfter`) are not read. Korean keeps breaking at spaces.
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

/** East Asian marks that may hang past the right margin. */
const HANGS = new Set([...'、。〃〉》」』】〕〗〞﹚﹜﹞！＂％＇），．：；？］｝｡､￠'])
/** Marks the lists share with Latin text: they hang only after an East Asian character, so Latin lines are unchanged. */
const HANGS_AFTER_EAST_ASIAN = new Set([...'!%),.:;>?]}¢°·ˇ’”‰′″℃∶'])

const inRanges = (cp: number, ranges: readonly (readonly [number, number])[]): boolean => {
  for (const range of ranges) if (cp <= range[1]) return cp >= range[0]
  return false
}
/** The unified ideographs: most of a Chinese text, answered without a search. */
const isCommonIdeograph = (cp: number): boolean => cp >= 0x4e00 && cp <= 0x9fff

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

export const isEastAsianBreakable = (cp: number): boolean => cp >= 0x2e80 && (isCommonIdeograph(cp) || inRanges(cp, BREAKABLE))
/** Text set in a run's East Asian font: the same with Korean, which breaks at its spaces instead. */
export const isEastAsianScript = (cp: number): boolean =>
  isEastAsianBreakable(cp) || (cp >= 0x1100 && cp <= 0x11ff) || (cp >= 0x3130 && cp <= 0x318f) || (cp >= 0xa960 && cp <= 0xa97f) || (cp >= 0xac00 && cp <= 0xd7ff)
export const isEastAsianLetter = (cp: number): boolean => cp >= 0x3005 && (isCommonIdeograph(cp) || inRanges(cp, LETTERS))
/** Combining marks (kana voicing marks included), variation selectors and the zero-width joiner: never apart from the character before. */
export const isAttachedMark = (cp: number): boolean =>
  (cp >= 0x300 && cp <= 0x36f) || (cp >= 0x20d0 && cp <= 0x20ff) || cp === 0x3099 || cp === 0x309a || cp === 0x200d || (cp >= 0xfe00 && cp <= 0xfe0f) || (cp >= 0xe0100 && cp <= 0xe01ef)
const isGlue = (cp: number): boolean => cp === 0xa0 || cp === 0x202f || cp === 0x2060 || cp === 0xfeff
const isLatinLetter = (cp: number): boolean => inRanges(cp, LATIN_LETTERS)
const isDigit = (cp: number): boolean => cp >= 0x30 && cp <= 0x39

/**
 * Whether a line may end between two characters of one word (no space between them): on either side of East Asian
 * text, and with `kinsoku` not before a mark that may not start a line nor after one that may not end it.
 */
export function breaksBetween(before: number, after: number, kinsoku: boolean): boolean {
  // Word breaks between the two halves of a double dash, though a dash may not otherwise start a line
  if (before < 0x2014 && after < 0x2014) return false
  if (before === 0x2014 && after === 0x2014) return true
  if (!isEastAsianBreakable(before) && !isEastAsianBreakable(after)) return false
  // a combining mark or a variation selector belongs to the character before it; a no-break space, a narrow one, a
  // word joiner or a zero-width no-break space keeps its neighbours together
  if (isAttachedMark(after) || isGlue(before) || isGlue(after)) return false
  if (!kinsoku || (isCommonIdeograph(before) && isCommonIdeograph(after))) return true
  return !NO_BREAK_BEFORE.has(String.fromCodePoint(after)) && !NO_BREAK_AFTER.has(String.fromCodePoint(before))
}

/** Whether `text` ends with a mark that may stand past the right margin. */
export function endsWithHangingMark(text: string): boolean {
  const mark = text[text.length - 1]
  if (!mark) return false
  const code = mark.charCodeAt(0)
  // the common cases first: an ideograph never hangs, and a Latin mark only after an East Asian character
  if (isCommonIdeograph(code) || (code < 0x2e80 && (text.length < 2 || text.charCodeAt(text.length - 2) < 0x2e80))) return false
  if (HANGS.has(mark)) return true
  if (!HANGS_AFTER_EAST_ASIAN.has(mark) || text.length < 2) return false
  const low = text.charCodeAt(text.length - 2)
  return isEastAsianBreakable(text.codePointAt(text.length - (low >= 0xdc00 && low <= 0xdfff && text.length > 2 ? 3 : 2))!)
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
  for (let i = 0; i < text.length; i++) {
    const cp = text.codePointAt(i)!
    if (cp > 0xffff) i++
    if (!isEastAsianBreakable(cp) && !isAttachedMark(cp)) return false
  }
  return text.length > 0
}

/** `text` as the units a line may be cut between when nothing else fits: a character with the marks attached to it. */
export function eastAsianUnits(text: string): string[] {
  const units: string[] = []
  for (const ch of text) {
    if (units.length && isAttachedMark(ch.codePointAt(0)!)) units[units.length - 1] += ch
    else units.push(ch)
  }
  return units
}

/** Marks with no script of their own (quotes, dash, ellipsis, middle dot): East Asian when they stand in such text. */
const NEUTRAL = new Set([...'‘’“”—…‥·–'])

/**
 * `text` in stretches of one script, for a run that names a Latin font beside its East Asian one. A mark without a
 * script goes with the text before it, else with the text after it; an attached mark stays with its character.
 */
export function scriptStretches(text: string): { text: string; eastAsian: boolean }[] {
  const out: { text: string; eastAsian: boolean }[] = []
  const units = eastAsianUnits(text), of = (unit: string) => isEastAsianScript(unit.codePointAt(0)!)
  for (let i = 0; i < units.length; i++) {
    const last = out[out.length - 1]
    let eastAsian = of(units[i])
    if (!eastAsian && NEUTRAL.has(units[i])) {
      let next = i + 1
      while (next < units.length && NEUTRAL.has(units[next])) next++
      eastAsian = !!last?.eastAsian || (next < units.length && of(units[next]))
    }
    if (last && last.eastAsian === eastAsian) last.text += units[i]
    else out.push({ text: units[i], eastAsian })
  }
  return out
}

/** Full-width marks a canvas may set closer together when two of them stand side by side. */
const SQUEEZED = '[\\u3000-\\u303f\\u30fb\\uff01-\\uff0f\\uff1a-\\uff1f\\uff3b-\\uff3d\\uff5b-\\uff65\\u2018\\u2019\\u201c\\u201d]'
const SQUEEZED_PAIR = new RegExp(`(${SQUEEZED})(?=${SQUEEZED})`, 'g')

/**
 * `text` as a canvas is given it, to measure and to draw: with a zero-width space between two full-width marks that
 * stand side by side. A canvas whose font can do so (Noto CJK, in Chromium and in Skia) sets such a pair half an em
 * closer than the two marks apart, so a line measured as a whole and then drawn a character at a time, as a justified
 * line is, ran past its margin by half an em a pair. Word sets each mark at its full width.
 */
export function unsqueezed(text: string): string {
  return text.length > 1 ? text.replace(SQUEEZED_PAIR, '$1\u200b') : text
}
