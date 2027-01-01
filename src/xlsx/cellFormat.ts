/**
 * Cell-display number formats beyond the finite TEXT grammar (visual review #7).
 *
 * `formula/format.ts` stays the measured, finite grammar shared with TEXT and
 * diagnoses colours, scientific notation, fractions and padding tokens. Excel
 * displays those in cells, so the renderer (only) layers them here:
 *
 * - colour sections ([Red], [Blue], …, [Color n]) choose the painted text colour;
 * - `_x` reserves a space, `*x` fill is dropped, `?` pads like `#`;
 * - [$-409] locale tags drop and [$€-407] currency tags become their literal;
 * - scientific mantissa/exponent (`0.00E+00`, engineering `##0.0E+0`);
 * - fractions (`# ?/?`, `# ??/??`, fixed denominators such as `# ?/8`);
 * - a `General` section;
 * - conditional sections ([>100], [<=0], …; first unconditional section catches
 *   the rest, no admitting section fills the cell with '#');
 * - elapsed time ([h], [mm], [ss]) with second fractions.
 *
 * Unknown bracket tokens stay unsupported; the caller keeps its diagnostic and
 * fallback for anything this returns undefined for.
 * Only this lazily loaded renderer path imports the module.
 */
import { dateSection, formatCommon, taggedLocale, type FormatAllocation } from './formula/format'
import { regionOf, US_REGION, type RegionProfile, type TaggedLocale } from './region'
import type { ElementValue, ResolvedSemantics } from './formula/types'
import { LEGACY_PALETTE } from './sheetColors'

const NAMED: Record<string, string> = {
  black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#00FF00',
  magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00',
}
/** `[Color1]`..`[Color56]` are the legacy palette's indexed 8..63. */
const PALETTE = LEGACY_PALETTE

/** Built-in numFmtIds whose codes need this layer (ECMA-376 §18.8.30). */
export const BUILTIN_EXTENDED_FORMATS: Readonly<Record<number, string>> = {
  1: '0', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
  37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
  45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mm:ss.0', 48: '##0.0E+0',
}

interface Condition { op: '<' | '<=' | '>' | '>=' | '=' | '<>'; value: number }
interface Section { body: string; color?: string; condition?: Condition; unsupported: boolean; /** An explicit locale tag ([$-407]). */ names?: TaggedLocale; /** [$-F800] / [$-F400]: the system long date or time. */ system?: 'date' | 'time' }
/** Marks an elapsed-time bracket ([h], [mm], [ss]) inside a rebuilt body. */
const ELAPSED_OPEN = '\u0002', ELAPSED_CLOSE = '\u0003'
/** A value no conditional section admits: Excel fills the cell with '#'. */
export const NO_SECTION: unique symbol = Symbol('no-section')

/** Find the retained prefix without constructing section bodies or a tail list. */
function sectionUnits(code: string): number {
  let count = 0
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]
    if (ch === '"' || ch === '[') {
      const end = code.indexOf(ch === '"' ? '"' : ']', i + 1)
      if (end < 0) return code.length
      i = end
    } else if (ch === '\\' || ch === '_' || ch === '*') i++
    else if (ch === ';' && ++count === 4) return i + 1
  }
  return code.length
}

/** Split on unquoted, unescaped ';' and strip each section's bracket tokens. */
function sections(code: string): Section[] {
  const out: Section[] = []
  let body = '', color: string | undefined, condition: Condition | undefined, unsupported = false, names: TaggedLocale | undefined, system: Section['system']
  for (let i = 0; i < code.length; i++) {
    const ch = code[i]
    if (ch === '"') {
      const end = code.indexOf('"', i + 1)
      if (end < 0) { unsupported = true; break }
      body += code.slice(i, end + 1); i = end
    } else if (ch === '\\') {
      body += code.slice(i, i + 2); i++
    } else if (ch === '[') {
      const end = code.indexOf(']', i + 1)
      if (end < 0) { unsupported = true; break }
      const tag = code.slice(i + 1, end), lower = tag.toLowerCase()
      const indexed = /^color\s?(\d+)$/.exec(lower)
      if (NAMED[lower]) color = NAMED[lower]
      else if (indexed) { const n = Number(indexed[1]); if (n >= 1 && n <= 56) color = `#${PALETTE[n - 1]}`; else unsupported = true }
      else if (/^[<>=]/.test(lower)) {
        const m = /^(<=|>=|<>|<|>|=)\s*(-?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)$/.exec(lower)
        if (m) condition = { op: m[1] as Condition['op'], value: Number(m[2]) }
        else unsupported = true
      } else if (/^(h+|m+|s+)$/.test(lower)) body += ELAPSED_OPEN + lower + ELAPSED_CLOSE
      else if (lower.startsWith('$')) {
        // [$€-407]: the currency literal; [$-409]: a locale tag only.
        const dash = tag.indexOf('-', 1)
        const symbol = tag.slice(1, dash < 0 ? undefined : dash)
        if (symbol) body += `"${symbol.replace(/"/g, '')}"`
        else if (dash === 1) {
          const lcid = /^[0-9a-f]{1,8}$/.test(lower.slice(2)) ? parseInt(lower.slice(2), 16) : NaN
          if (lcid === 0xf800) system = 'date'
          else if (lcid === 0xf400) system = 'time'
          else names = taggedLocale(lcid & 0xffff) ?? names
        }
      } else unsupported = true
      i = end
    } else if (ch === ';') {
      out.push({ body, color, condition, unsupported, names, system })
      // Selection uses only the first four sections; never build discarded tail.
      if (out.length === 4) return out
      body = ''; color = undefined; condition = undefined; unsupported = false; names = undefined; system = undefined
    } else if (ch === '_') {
      if (i + 1 < code.length) { body += '" "'; i++ }
    } else if (ch === '*') {
      i++ // repeat-fill to the cell width: dropped
    } else body += ch
  }
  out.push({ body, color, condition, unsupported, names, system })
  return out
}

function admits(c: Condition, v: number): boolean {
  switch (c.op) {
    case '<': return v < c.value
    case '<=': return v <= c.value
    case '>': return v > c.value
    case '>=': return v >= c.value
    case '=': return v === c.value
    default: return v !== c.value
  }
}
/** Excel section selection. Without conditions: positive;negative;zero;text.
 * With conditions, sections are tried in order and the first unconditional one
 * catches the rest; -1 means no section (text passthrough), -2 none admits the
 * number. A later section whose condition admits only negatives drops the
 * sign like a standard negative section. */
function select(value: ElementValue, list: Section[]): { index: number; signed: boolean } {
  if (typeof value !== 'number') return { index: list.length >= 4 ? 3 : -1, signed: false }
  if (list.some(s => s.condition)) {
    for (let i = 0; i < Math.min(list.length, 3); i++) {
      const c = list[i].condition
      if (c && !admits(c, value)) continue
      const negativeOnly = !!c && i >= 1 && ((c.op === '<' && c.value <= 0) || (c.op === '<=' && c.value < 0))
      return { index: i, signed: value < 0 && !negativeOnly }
    }
    return { index: -2, signed: false }
  }
  if (value < 0 && list.length >= 2) return { index: 1, signed: false }
  if (value === 0 && list.length >= 3) return { index: 2, signed: false }
  return { index: 0, signed: value < 0 }
}

/** Mask quoted/escaped literals so structural scans ignore their characters. */
function structural(body: string): string {
  return body.replace(/"[^"]*"/g, m => '\u0001'.repeat(m.length)).replace(/\\./g, '\u0001\u0001')
}

/** The painted colour a format's selected section asks for, if any. */
export function formatColor(value: ElementValue, code: string, allocation?: FormatAllocation): string | undefined {
  if (!code.includes('[')) return undefined
  // Padding expands 2 input units to 3 body units. Body concatenations, tag
  // slices/lowercase/captures and currency escaping fit 24 B per retained unit;
  // the fixed part covers four Section/Condition records and their array slots.
  allocation?.allocate(24 * sectionUnits(code) + 512)
  const list = sections(code)
  if (list.some(s => s.unsupported)) return undefined
  const { index } = select(value, list)
  return index >= 0 ? list[index]?.color : undefined
}

/** Cell display only: negative 1900 dates/times fill the cell with hashes.
 * Keep formula TEXT's finite contracts separate; use the actual selected
 * section so quoted date letters and non-admitting conditions do not count.
 * Elapsed-duration formats retain their existing signed display contract. */
export function negativeDateOverflow(value: number, code: string, semantics: ResolvedSemantics, allocation?: FormatAllocation): boolean {
  if (!(value < 0) || semantics.dateSystem !== '1900') return false
  allocation?.allocate(24 * sectionUnits(code) + 512) // retained section bodies, expansions, and records
  const list = sections(code), { index } = select(value, list)
  if (index < 0 || list.some(section => section.unsupported)) return false
  const body = list[index].body
  return dateSection(body, allocation, list[index].names?.era === 'roc')
}

/**
 * Cell text for formats the finite grammar diagnoses; undefined when this layer
 * cannot render the code either (the caller then keeps its fallback).
 */
export function formatExtended(value: ElementValue, code: string, semantics: ResolvedSemantics, general: (n: number) => string, allocation?: FormatAllocation): string | typeof NO_SECTION | undefined {
  // Above the section workspace (24 B/unit), the exclusive extended branches
  // need at most 72 B/unit for elapsed tokens/slots plus their filtered slots,
  // or scientific captures/placeholder arrays. Three expanded body/mask copies
  // need at most 9 B/unit. 128 B/unit covers these together, including cleaned
  // codes/output; finite Number text and four section records fit the fixed part.
  // The finite formatter still observes its own arbitrary text ('@') builders.
  // Authored codes are capped at MAX_FORMAT_CODE_UNITS (255, parse.ts), so per
  // cell this is a constant of at most 128 * 255 + 1024 = 33,664 bytes; the
  // per-unit price stays so the same model also bounds constructed codes.
  allocation?.allocate(128 * sectionUnits(code) + 1024)
  const list = sections(code)
  if (list.some(s => s.unsupported)) return undefined
  const { index, signed } = select(value, list)
  if (index === -2) return NO_SECTION
  if (typeof value === 'number' && Number.isFinite(value) && index >= 0) {
    const region: RegionProfile = regionOf(semantics.locale) ?? US_REGION, picked = list[index]
    // The system long date and time ignore the code saved beside the tag.
    const body = picked.system === 'date' ? region.longDate : picked.system === 'time' ? region.longTime : picked.body, shape = structural(body)
    const magnitude = Math.abs(value), sign = signed ? '-' : ''
    if (/^\s*general\s*$/i.test(shape)) return sign + general(magnitude)
    if (body.includes(ELAPSED_OPEN) || /s\.0/i.test(shape)) { const t = elapsed(magnitude, body, region.decimal); return t === undefined ? undefined : sign + t }
    if (/E[+-]/i.test(shape)) { const t = scientific(magnitude, body, shape, semantics, allocation); return t === undefined ? undefined : sign + t }
    if (shape.includes('/') && !/[ymdhs]/i.test(shape.replace(/E/gi, ''))) { const t = fraction(magnitude, shape); return t === undefined ? undefined : sign + t }
    // Plain numeric/date body: '?' pads like '#'. The selected section alone
    // goes to the finite grammar (its sign already decided above).
    const result = formatCommon(signed ? value : magnitude, body.replace(/\?/g, (m, at: number) => shape[at] === '?' ? '#' : m), semantics, allocation, picked.system === 'date' && region.longDateNames ? { names: region.longDateNames } : picked.names)
    return result.kind === 'text' ? result.text : undefined
  }
  // Text values (and numbers whose section is absent) use the cleaned code.
  if (list.some(s => s.body.includes(ELAPSED_OPEN) || s.condition)) {
    if (typeof value === 'string' || typeof value === 'boolean') return typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : value
    return undefined
  }
  const cleaned = list.map(s => s.body.replace(/\?/g, '#')).join(';')
  const result = formatCommon(value, cleaned, semantics, allocation)
  return result.kind === 'text' ? result.text : undefined
}

/** `0.00E+00`, `##0.0E+0`: the mantissa through the finite grammar, an exponent
 * that is a multiple of the integer placeholder count (engineering notation). */
function scientific(x: number, body: string, shape: string, semantics: ResolvedSemantics, allocation?: FormatAllocation): string | undefined {
  const at = shape.search(/E[+-]/i)
  const mantissaCode = body.slice(0, at), rest = body.slice(at + 2), plus = shape[at + 1] === '+'
  const digits = /^[0#?]+/.exec(rest)?.[0] ?? ''
  if (!digits) return undefined
  const intPart = structural(mantissaCode).split('.')[0]
  const step = Math.max(1, (intPart.match(/[0#?]/g) ?? []).length)
  const decimals = (structural(mantissaCode).split('.')[1]?.match(/[0#?]/g) ?? []).length
  let exponent = x === 0 ? 0 : Math.floor(Math.log10(x))
  exponent = step > 1 ? Math.floor(exponent / step) * step : exponent
  let mantissa = x / 10 ** exponent
  // Rounding can carry the mantissa to the next power (9.999 -> 10.00).
  if (x !== 0 && Number(mantissa.toFixed(decimals)) >= 10 ** step) { exponent += step; mantissa = x / 10 ** exponent }
  const head = formatCommon(mantissa, mantissaCode.replace(/\?/g, '#'), semantics, allocation)
  if (head.kind !== 'text') return undefined
  const e = String(Math.abs(exponent)).padStart((digits.match(/0/g) ?? []).length, '0')
  const tail = rest.slice(digits.length).replace(/"([^"]*)"/g, '$1').replace(/\\(.)/g, '$1')
  return `${head.text}E${exponent < 0 ? '-' : plus ? '+' : ''}${e}${tail}`
}

/** `# ?/?`, `# ??/??`, `?/?`, `# ?/8`: an optional whole part, then the closest
 * fraction whose denominator fits the placeholders (or the fixed one). */
function fraction(x: number, shape: string): string | undefined {
  const m = /^\s*(?:([#0?,]+)\s+)?([#0?]+)\s*\/\s*([#0?]+|\d+)\s*$/.exec(shape)
  if (!m) return undefined
  const [, wholePh, numPh, denPh] = m
  let whole = wholePh ? Math.floor(x) : 0
  const part = wholePh ? x - whole : x
  let num: number, den: number
  if (/^\d+$/.test(denPh)) {
    den = Number(denPh)
    if (!(den > 0)) return undefined
    num = Math.round(part * den)
  } else {
    const max = 10 ** denPh.length - 1
    num = Math.round(part); den = 1
    let best = Math.abs(part - num)
    for (let d = 2; d <= max && best > 0; d++) {
      const n = Math.round(part * d), error = Math.abs(part - n / d)
      if (error < best - 1e-12) { best = error; num = n; den = d }
    }
  }
  if (wholePh && num >= den) { whole += Math.floor(num / den); num %= den }
  const width = numPh.length + 1 + denPh.length
  const wholeText = whole > 0 ? String(whole) : wholePh?.includes('0') ? '0' : ''
  if (num === 0) return wholePh ? (wholeText || '0') + ' '.repeat(width + 1) : `0/${denPh.replace(/[#0?]/g, '1').slice(0, 1)}`
  const numText = String(num).padStart(numPh.length, numPh.includes('0') ? '0' : ' ')
  const denText = /^\d+$/.test(denPh) ? denPh : String(den).padEnd(denPh.length, ' ')
  return `${wholeText ? `${wholeText} ` : wholePh ? ' ' : ''}${numText}/${denText}`
}

/** Elapsed time (`[h]:mm:ss`, `[mm]:ss`, `[ss].00`) and time of day with
 * second fractions (`mm:ss.0`). The leading bracket unit is
 * not wrapped; the serial is rounded to the shown second fraction (whole
 * seconds otherwise) and the smaller units are truncated from it. */
function elapsed(days: number, body: string, decimal = '.'): string | undefined {
  type Tok = { t: 'lit'; text: string } | { t: 'unit'; ch: 'h' | 'm' | 's'; len: number; elapsed: boolean } | { t: 'frac'; digits: number }
  const toks: Tok[] = []
  for (let i = 0; i < body.length; i++) {
    const ch = body[i], lower = ch.toLowerCase()
    if (ch === '"') { const end = body.indexOf('"', i + 1); toks.push({ t: 'lit', text: body.slice(i + 1, end) }); i = end }
    else if (ch === '\\') { toks.push({ t: 'lit', text: body[i + 1] ?? '' }); i++ }
    else if (ch === ELAPSED_OPEN) {
      const end = body.indexOf(ELAPSED_CLOSE, i), tag = body.slice(i + 1, end)
      toks.push({ t: 'unit', ch: tag[0] as 'h' | 'm' | 's', len: tag.length, elapsed: true }); i = end
    } else if (lower === 'h' || lower === 'm' || lower === 's') {
      let len = 1
      while (body[i + len]?.toLowerCase() === lower) len++
      toks.push({ t: 'unit', ch: lower, len, elapsed: false }); i += len - 1
    } else if (ch === '.' && body[i + 1] === '0') {
      let digits = 0
      while (body[i + 1 + digits] === '0') digits++
      toks.push({ t: 'frac', digits }); i += digits
    } else if (/[0#?ydaAeE@]/.test(ch)) return undefined
    else toks.push({ t: 'lit', text: ch })
  }
  // Without an elapsed unit this is time of day with second fractions (mm:ss.0).
  const lead = toks.find((t): t is Extract<Tok, { t: 'unit' }> => t.t === 'unit' && t.elapsed)
  if (toks.filter(t => t.t === 'unit' && t.elapsed).length > 1 || (!lead && !toks.some(t => t.t === 'frac'))) return undefined
  const digits = Math.min(3, toks.reduce((d, t) => t.t === 'frac' ? Math.max(d, t.digits) : d, 0))
  const scale = 10 ** digits
  const total = Math.round(days * 86400 * scale)
  const seconds = Math.floor(total / scale), fraction = total % scale
  const hours = Math.floor(seconds / 3600)
  const minutesTotal = Math.floor(seconds / 60)
  const pad = (n: number, len: number) => String(n).padStart(len >= 2 ? 2 : 1, '0')
  let out = ''
  for (const t of toks) {
    if (t.t === 'lit') out += t.text
    else if (t.t === 'frac') out += decimal + String(fraction).padStart(digits, '0').slice(0, t.digits).padEnd(t.digits, '0')
    else if (t.elapsed) {
      const n = t.ch === 'h' ? hours : t.ch === 'm' ? minutesTotal : seconds
      out += String(n).padStart(t.len, '0')
    } else if (t.ch === 'h') out += pad(hours % 24, t.len)
    else if (t.ch === 'm') out += pad(minutesTotal % 60, t.len)
    else out += pad(seconds % 60, t.len)
  }
  return out
}
