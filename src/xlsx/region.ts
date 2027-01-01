/**
 * Regional settings for workbook contents: the formats Excel takes from the
 * computer's region instead of the file. A region is separate from the viewer's
 * language (`locale`): English menus can show Taiwan dates.
 *
 * What follows the region:
 * - the built-in date and time formats (ids 14 and 22; `[$-F800]`, `[$-F400]`);
 * - the decimal and thousands separators of every number format, and the date
 *   separator a bare `/` stands for;
 * - month and weekday names of `mmm`, `mmmm`, `ddd`, `dddd`;
 * - the built-in currency and accounting formats (ids 5-8, 37-44) and the
 *   format a macro's Currency write gives a General cell;
 * - the order of a typed text date (`DATEVALUE("1/2/2027")`).
 *
 * Provenance (docs/validation/xlsx-region.md). Every region was read from
 * Excel 16.0 for Windows with the Windows regional format set to it. Excel's
 * own language was Traditional Chinese in those readings, and untagged month
 * and weekday names were English in every region: names follow the language
 * Excel is installed in, which `region` does not set. The East Asian local
 * weekday names (`aaaa`) of Japan, Korea and China are that language's own.
 */

export type DateOrder = 'mdy' | 'dmy' | 'ymd'

export interface RegionNames {
  readonly months: readonly string[]
  readonly monthsShort: readonly string[]
  readonly weekdays: readonly string[]
  readonly weekdaysShort: readonly string[]
}

export interface RegionProfile {
  /** Canonical tag, e.g. 'zh-TW'. */
  readonly tag: string
  readonly decimal: string
  readonly group: string
  /** What a bare `/` in a date format shows. */
  readonly dateSeparator: string
  /** Built-in id 14, as an invariant format code (a bare `/` is the region's separator). */
  readonly shortDate: string
  /** `[$-F800]`: the system long date. */
  readonly longDate: string
  /** `[$-F400]`: the system time. */
  readonly longTime: string
  /** Order of an all-numeric text date. */
  readonly dateOrder: DateOrder
  /** Names an untagged `mmm`/`ddd` shows under this region. */
  readonly names: RegionNames
  /** Names of the system long date (`[$-F800]`), where they are the region's own while untagged codes stay English (measured: Germany, Spain). */
  readonly longDateNames?: RegionNames
  /** Local weekday names of `aaa`/`aaaa`; absent where Excel has no such token. */
  readonly localWeekdays?: { readonly long: readonly string[]; readonly short: readonly string[] }
  /** Built-in format ids whose code differs from the file format's US table. */
  readonly builtin: Readonly<Record<number, string>>
  /** The format a macro's Currency write gives a General cell. */
  readonly writtenCurrency: string
  /** TEXT() format strings use this region's own letters or separators. */
  readonly localizedCodes: boolean
  /** What an `AM/PM` token shows (measured: 下午, 午後, 오후); absent: AM and PM. */
  readonly ampm?: readonly [string, string]
  /** The name TEXT() knows the General format by, where it is not `General` (measured: `General` is then #VALUE!). */
  readonly generalName?: string
  /** TEXT() date letters of a region with its own (measured): the letter that stands for year and for day, whether an upper-case M is the month and a lower-case m always minutes. */
  readonly textLetters?: { readonly year: string; readonly day?: string; readonly upperMonth?: boolean }
}

const EN: RegionNames = {
  months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'],
  monthsShort: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  weekdays: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  weekdaysShort: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
}
const DE: RegionNames = {
  months: ['Januar', 'Februar', 'März', 'April', 'Mai', 'Juni', 'Juli', 'August', 'September', 'Oktober', 'November', 'Dezember'],
  monthsShort: ['Jan', 'Feb', 'Mrz', 'Apr', 'Mai', 'Jun', 'Jul', 'Aug', 'Sep', 'Okt', 'Nov', 'Dez'],
  weekdays: ['Sonntag', 'Montag', 'Dienstag', 'Mittwoch', 'Donnerstag', 'Freitag', 'Samstag'],
  weekdaysShort: ['So', 'Mo', 'Di', 'Mi', 'Do', 'Fr', 'Sa'],
}
const ES: RegionNames = {
  months: ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'],
  monthsShort: ['ene.', 'feb.', 'mar.', 'abr.', 'may.', 'jun.', 'jul.', 'ago.', 'sep.', 'oct.', 'nov.', 'dic.'],
  weekdays: ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'],
  weekdaysShort: ['do.', 'lu.', 'ma.', 'mi.', 'ju.', 'vi.', 'sá.'],
}

/** Currency and accounting built-ins (ids 5-8, 37-44) for a symbol and the two
 * negative shapes Excel builds them from: parentheses (Windows pattern 0) or a
 * leading minus. `after` puts the symbol behind the number with a space. */
function moneyFormats(symbol: string, shape: 'parentheses' | 'minus' | 'minus-after-symbol', after = false): Record<number, string> {
  const s = /^[$]$/.test(symbol) ? '$' : `"${symbol}"`
  const whole = '#,##0', cents = '#,##0.00'
  const pos = (n: string) => after ? `${n} ${s}` : `${s}${n}`
  const neg = (n: string) => shape === 'parentheses' ? `(${pos(n)})` : shape === 'minus-after-symbol' && !after ? `${s}-${n}` : `-${pos(n)}`
  const pad = shape === 'parentheses' ? '_)' : ''
  const plain = (n: string) => shape === 'parentheses' ? `(${n})` : `-${n}`
  const money = (n: string, red: boolean) => `${pos(n)}${pad};${red ? '[Red]' : ''}${neg(n)}`
  const number = (n: string, red: boolean) => `${n}${pad};${red ? '[Red]' : ''}${plain(n)}`
  const accounting = (n: string, sym: boolean, zero: string) => after
    ? `_-* ${n}${sym ? ` ${s}` : ''}_-;-* ${n}${sym ? ` ${s}` : ''}_-;_-* ${zero}${sym ? ` ${s}` : ''}_-;_-@_-`
    : shape === 'minus-after-symbol'
      ? `_ ${sym ? s : ''}* ${n}_ ;_ ${sym ? s : ''}* -${n}_ ;_ ${sym ? s : ''}* ${zero}_ ;_ @_ `
    : shape === 'parentheses'
      ? `_(${sym ? `${s}` : ''}* ${n}_);_(${sym ? `${s}` : ''}* (${n});_(${sym ? `${s}` : ''}* ${zero}_);_(@_)`
      : `_-${sym ? s : ''}* ${n}_-;-${sym ? s : ''}* ${n}_-;_-${sym ? s : ''}* ${zero}_-;_-@_-`
  return {
    5: money(whole, false), 6: money(whole, true), 7: money(cents, false), 8: money(cents, true),
    37: number(whole, false), 38: number(whole, true), 39: number('#,##0.00', false), 40: number('#,##0.00', true),
    41: accounting(whole, false, '"-"'), 42: accounting(whole, true, '"-"'),
    43: accounting('#,##0.00', false, '"-"??'), 44: accounting(cents, true, '"-"??'),
  }
}

function profile(p: Omit<RegionProfile, 'builtin' | 'writtenCurrency' | 'localizedCodes' | 'names'> & {
  names?: RegionNames; money: Record<number, string>; builtin?: Record<number, string>; localizedCodes?: boolean
}): RegionProfile {
  const { money, builtin, names, localizedCodes, ...rest } = p
  // Measured in every region whose short date pads the day: ids 15, 16 and 30 pad it too (30 keeps month-day-year).
  const padded: Record<number, string> = /dd/.test(p.shortDate) ? { 15: 'dd-mmm-yy', 16: 'dd-mmm', 30: 'mm/dd/yy' } : {}
  return Object.freeze({ ...rest, names: names ?? EN, builtin: Object.freeze({ ...money, ...padded, ...builtin }), writtenCurrency: money[7], localizedCodes: localizedCodes ?? false })
}

/** Built-in times of a region whose 12-hour clock shows a leading zero hour (Taiwan); a padded 24-hour clock pads ids 20-22 only. */
const PADDED_24: Record<number, string> = { 20: 'hh:mm', 21: 'hh:mm:ss' }
const PADDED_HOURS: Record<number, string> = { 18: 'hh:mm AM/PM', 19: 'hh:mm:ss AM/PM', 20: 'hh:mm', 21: 'hh:mm:ss' }
const ROC_DATE = '[$-404]e/m/d', ROC_LONG = '[$-404]e"年"m"月"d"日"'
const ZH_WEEK = { long: ['星期日', '星期一', '星期二', '星期三', '星期四', '星期五', '星期六'], short: ['週日', '週一', '週二', '週三', '週四', '週五', '週六'] }

const REGIONS: Readonly<Record<string, RegionProfile>> = Object.freeze({
  'en-US': profile({ tag: 'en-US', decimal: '.', group: ',', dateSeparator: '/', shortDate: 'm/d/yyyy', longDate: 'dddd, mmmm d, yyyy', longTime: 'h:mm:ss AM/PM', dateOrder: 'mdy', money: moneyFormats('$', 'parentheses') }),
  'en-GB': profile({ tag: 'en-GB', decimal: '.', group: ',', dateSeparator: '/', shortDate: 'dd/mm/yyyy', longDate: 'dd mmmm yyyy', longTime: 'hh:mm:ss', dateOrder: 'dmy', money: moneyFormats('£', 'minus'), builtin: { ...PADDED_24, 22: 'dd/mm/yyyy hh:mm' } }),
  'zh-TW': profile({ tag: 'zh-TW', decimal: '.', group: ',', dateSeparator: '/', shortDate: 'yyyy/m/d', longDate: 'yyyy"年"m"月"d"日"', longTime: '上午/下午 hh:mm:ss', dateOrder: 'ymd', localWeekdays: ZH_WEEK, money: moneyFormats('$', 'minus'), builtin: { ...PADDED_HOURS, 22: 'yyyy/m/d hh:mm', 27: ROC_DATE, 28: ROC_LONG, 30: 'm/d/yy', 31: 'yyyy"年"m"月"d"日"', 36: ROC_DATE, 50: ROC_DATE, 57: ROC_DATE, 58: ROC_LONG } }),
  'zh-CN': profile({ tag: 'zh-CN', ampm: ['上午', '下午'], generalName: 'G/通用格式', decimal: '.', group: ',', dateSeparator: '/', shortDate: 'yyyy/m/d', longDate: 'yyyy"年"m"月"d"日"', longTime: 'h:mm:ss', dateOrder: 'ymd', localWeekdays: { long: ZH_WEEK.long, short: ['周日', '周一', '周二', '周三', '周四', '周五', '周六'] }, money: moneyFormats('¥', 'minus-after-symbol') }),
  'zh-HK': profile({ tag: 'zh-HK', ampm: ['上午', '下午'], decimal: '.', group: ',', dateSeparator: '/', shortDate: 'd/m/yyyy', longDate: 'yyyy"年"m"月"d"日"', longTime: 'h:mm:ss', dateOrder: 'dmy', localWeekdays: ZH_WEEK, money: moneyFormats('HK$', 'parentheses') }),
  'ja-JP': profile({ tag: 'ja-JP', ampm: ['午前', '午後'], generalName: 'G/標準', decimal: '.', group: ',', dateSeparator: '/', shortDate: 'yyyy/mm/dd', longDate: 'yyyy"年"m"月"d"日"', longTime: 'h:mm:ss', dateOrder: 'ymd', localWeekdays: { long: ['日曜日', '月曜日', '火曜日', '水曜日', '木曜日', '金曜日', '土曜日'], short: ['日', '月', '火', '水', '木', '金', '土'] }, money: moneyFormats('¥', 'minus') }),
  'ko-KR': profile({ tag: 'ko-KR', ampm: ['오전', '오후'], generalName: 'G/표준', decimal: '.', group: ',', dateSeparator: '-', shortDate: 'yyyy/mm/dd', longDate: 'yyyy"년" m"월" d"일" aaaa', longTime: '오전/오후 h:mm:ss', dateOrder: 'ymd', localWeekdays: { long: ['일요일', '월요일', '화요일', '수요일', '목요일', '금요일', '토요일'], short: ['일', '월', '화', '수', '목', '금', '토'] }, money: moneyFormats('₩', 'minus') }),
  'de-DE': profile({ tag: 'de-DE', decimal: ',', group: '.', dateSeparator: '.', shortDate: 'dd/mm/yyyy', longDate: 'dddd, d. mmmm yyyy', longTime: 'hh:mm:ss', dateOrder: 'dmy', longDateNames: DE, localizedCodes: true, money: moneyFormats('€', 'minus', true), generalName: 'Standard', textLetters: { year: 'J', day: 'T', upperMonth: true }, builtin: { ...PADDED_24, 15: 'dd. mmm yy', 16: 'dd. mmm', 17: 'mmm yy', 22: 'dd/mm/yyyy hh:mm' } }),
  'es-ES': profile({ tag: 'es-ES', decimal: ',', group: '.', dateSeparator: '/', shortDate: 'dd/mm/yyyy', longDate: 'dddd, d" de "mmmm" de "yyyy', longTime: 'h:mm:ss', dateOrder: 'dmy', longDateNames: ES, localizedCodes: true, generalName: 'Estándar', textLetters: { year: 'a' }, money: moneyFormats('€', 'minus', true) }),
})

export const US_REGION: RegionProfile = REGIONS['en-US']
/** The regions with a profile, in a stable order. */
export const REGION_TAGS: readonly string[] = Object.freeze(Object.keys(REGIONS))

/** The profile of an exact canonical tag ('zh-TW'); undefined for any other string. */
export function regionOf(tag: string | undefined): RegionProfile | undefined {
  return typeof tag === 'string' && Object.prototype.hasOwnProperty.call(REGIONS, tag) ? REGIONS[tag] : undefined
}

const BY_LANGUAGE: Readonly<Record<string, string>> = { ja: 'ja-JP', ko: 'ko-KR', de: 'de-DE', es: 'es-ES' }

/**
 * The supported region nearest a BCP 47 tag, in any case and with `-` or `_`;
 * undefined when there is none. A tag names a region by its country subtag
 * ('en-GB', 'zh-Hant-TW'); a bare language uses its home region ('ja' is
 * Japan, 'zh' is China, 'zh-Hant' is Taiwan, 'en' is the United States).
 */
export function resolveRegion(tag: string): string | undefined {
  if (typeof tag !== 'string' || tag.length > 64) return undefined
  const [language, ...rest] = tag.toLowerCase().split(/[-_]\w[-_]/)[0].split(/[-_]/)
  const has = (part: string) => rest.includes(part)
  if (language === 'en') return has('gb') ? 'en-GB' : rest.some(part => /^[a-z]{2}$/.test(part) && part !== 'us') ? undefined : 'en-US'
  if (language === 'zh') {
    if (has('hk') || has('mo')) return has('mo') ? undefined : 'zh-HK'
    if (has('tw')) return 'zh-TW'
    if (has('cn') || has('sg')) return has('sg') ? undefined : 'zh-CN'
    if (rest.some(part => /^[a-z]{2}$/.test(part))) return undefined
    return has('hant') ? 'zh-TW' : 'zh-CN'
  }
  const home = BY_LANGUAGE[language]
  if (!home) return undefined
  const country = rest.find(part => /^[a-z]{2}$/.test(part))
  return !country || home.toLowerCase().endsWith(`-${country}`) ? home : undefined
}

const warned = new Set<string>()
/** The canonical region of a host's `region` option: en-US for none, and for an unknown tag with one console warning. */
export function regionOption(tag: string | undefined): string {
  if (tag === undefined) return 'en-US'
  const region = resolveRegion(tag)
  if (region !== undefined) return region
  const shown = String(tag).slice(0, 64)
  if (!warned.has(shown) && warned.size < 32) {
    warned.add(shown)
    console.warn(`[officeview] region ${JSON.stringify(shown)} is not supported; workbook contents use en-US.`)
  }
  return 'en-US'
}

/** What an explicit locale tag (`[$-404]`) changes in its section. */
export interface TaggedLocale {
  readonly names?: RegionNames
  readonly localWeekdays?: RegionProfile['localWeekdays']
  /** `e` is the Republic of China year. */
  readonly era?: 'roc'
}
const ZH_TW_NAMES: RegionNames = {
  months: ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'],
  monthsShort: ['一月', '二月', '三月', '四月', '五月', '六月', '七月', '八月', '九月', '十月', '十一月', '十二月'],
  weekdays: ZH_WEEK.long, weekdaysShort: ZH_WEEK.short,
}
const en: TaggedLocale = { names: EN }, de: TaggedLocale = { names: DE }, es: TaggedLocale = { names: ES }
/** By Windows LCID. 0x404 is measured in Excel; the rest are Windows' names. */
const TAGGED: Readonly<Record<number, TaggedLocale>> = {
  0x409: en, 0x809: en, 0xc09: en, 0x1009: en, 0x407: de, 0x807: de, 0xc07: de, 0x40a: es, 0xc0a: es, 0x80a: es,
  0x404: { names: ZH_TW_NAMES, localWeekdays: ZH_WEEK, era: 'roc' },
}
export function taggedLocale(lcid: number): TaggedLocale | undefined { return TAGGED[lcid] }
