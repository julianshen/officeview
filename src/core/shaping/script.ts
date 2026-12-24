/**
 * Script itemisation for shaping: where a run of text changes script, and whether it holds right-to-left text.
 * HarfBuzz shapes one script at a time; the script itself is left for it to read from the run.
 */

/** Scripts tested in order; the common ones first. Anything unlisted is `Zyyy` and joins its neighbours. */
const SCRIPTS: Array<[string, RegExp]> = ([
  'Latin', 'Cyrillic', 'Greek', 'Arabic', 'Hebrew', 'Han', 'Hiragana', 'Katakana', 'Hangul', 'Thai', 'Devanagari',
  'Bengali', 'Gurmukhi', 'Gujarati', 'Oriya', 'Tamil', 'Telugu', 'Kannada', 'Malayalam', 'Sinhala', 'Lao', 'Tibetan',
  'Myanmar', 'Khmer', 'Georgian', 'Armenian', 'Ethiopic', 'Syriac', 'Thaana', 'Mongolian', 'Bopomofo', 'Nko',
  'Cherokee', 'Canadian_Aboriginal', 'Tifinagh', 'Javanese', 'Balinese', 'Sundanese', 'Tai_Le', 'New_Tai_Lue',
  'Coptic', 'Glagolitic', 'Gothic', 'Runic', 'Ogham', 'Yi', 'Lisu', 'Vai', 'Adlam', 'Hanifi_Rohingya', 'Samaritan',
  'Mandaic', 'Phoenician', 'Braille',
] as const).map(name => [name, new RegExp(`\\p{Script=${name}}`, 'u')])

const cache = new Map<number, string>()

/** The script of a code point: a Unicode script name, or `Zyyy` for common, inherited and unlisted scripts. */
export function scriptOf(codePoint: number): string {
  // ASCII letters are Latin; the rest of ASCII is common.
  if (codePoint < 0x80) return (codePoint | 0x20) >= 0x61 && (codePoint | 0x20) <= 0x7a ? 'Latin' : 'Zyyy'
  const known = cache.get(codePoint)
  if (known) return known
  const char = String.fromCodePoint(codePoint)
  let script = 'Zyyy'
  for (const [name, test] of SCRIPTS) if (test.test(char)) { script = name; break }
  if (cache.size > 8192) cache.clear()
  cache.set(codePoint, script)
  return script
}

/** Word's kerning and ligature run properties govern these scripts; the others keep the font's own shaping. */
export const isSimpleScript = (script: string): boolean => script === 'Latin' || script === 'Greek' || script === 'Cyrillic' || script === 'Zyyy'

/** Strong right-to-left characters or explicit direction controls: text without them needs no bidi pass. */
const NEEDS_BIDI = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufeff\u200f\u202a-\u202e\u2066-\u2069\u061c]|[\ud802\ud803\ud83a\ud83b]/

export const needsBidi = (text: string): boolean => NEEDS_BIDI.test(text)

/** Characters that draw nothing and that no font needs a glyph for. */
const IGNORABLE = /[\p{Default_Ignorable_Code_Point}\p{Cc}]/u

export const isIgnorable = (char: string): boolean => IGNORABLE.test(char)
