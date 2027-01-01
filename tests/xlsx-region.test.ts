// @vitest-environment node
// Regional settings for workbook contents (src/xlsx/region.ts). The zh-TW rows
// are readings from Excel 16.0 (build 20430) for Windows under the Taiwan
// region; see docs/validation/xlsx-region.md. Other regions check Windows'
// regional data for that culture, not a desktop Excel measurement.
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { parseXlsx } from '../src/xlsx/parse'
import { cellDisplayText, formatValue } from '../src/xlsx/render'
import { REGION_TAGS, regionOf, resolveRegion } from '../src/xlsx/region'
import { createChartFormatter, sourceFormat } from '../src/charts/format'
import { stampWorkbookEpoch } from '../src/charts/fill'
import { createChartWorkspace } from '../src/charts/workspace'
import { dateTextParse } from '../src/xlsx/formula/functions/datetime'
import { evaluateFormula } from '../src/xlsx/formula/evaluator'
import { currencyFormat, writtenCurrencyFormat, WRITTEN_CURRENCY_FORMAT } from '../src/xlsx/vba/overlay'
import type { ResolvedSemantics } from '../src/xlsx/formula/types'
import type { XlsxCellStyle, XlsxSheet } from '../src/xlsx/types'

const semantics = (locale: string): ResolvedSemantics => ({ dateSystem: '1900', locale, timeZone: 'UTC', epochNowMs: 0, unicode: { version: 2, source: 'explicit' } })
const sheetFor = (locale: string): XlsxSheet => ({ name: 'S', rows: [], cols: [], merges: [], mergeRanges: [], semantics: semantics(locale) })
const shown = (locale: string, style: Partial<XlsxCellStyle>, values: readonly number[]) => {
  const sheet = sheetFor(locale)
  return values.map(value => cellDisplayText(sheet, { value, style: { numFmtId: 164, ...style } as XlsxCellStyle }))
}
// 2027-01-01 13:30, 2026-01-01 00:05, 2026-11-23 23:59:59, then plain numbers.
const DATES = [46388.5625, 46023.003472222, 46349.999988]
const NUMBERS = [1234567.891, -1234567.891, 0, 0.5, -37.905]

describe('resolving a region tag', () => {
  it.each([
    ['en-US', 'en-US'], ['en', 'en-US'], ['EN_us', 'en-US'], ['en-GB', 'en-GB'], ['zh-TW', 'zh-TW'], ['zh-Hant', 'zh-TW'], ['zh-Hant-TW', 'zh-TW'],
    ['zh', 'zh-CN'], ['zh-Hans-CN', 'zh-CN'], ['zh-HK', 'zh-HK'], ['zh-Hant-HK', 'zh-HK'], ['ja', 'ja-JP'], ['ja-JP', 'ja-JP'], ['ko', 'ko-KR'],
    ['de', 'de-DE'], ['de-DE', 'de-DE'], ['es', 'es-ES'], ['es-ES', 'es-ES'], ['zh-TW-u-ca-roc', 'zh-TW'],
  ])('%s is %s', (tag, region) => { expect(resolveRegion(tag)).toBe(region) })
  // A country without a profile is not folded into its language's home region:
  // Austria, Mexico and Australia have their own separators, dates or currency.
  it.each(['fr-FR', 'de-AT', 'de-CH', 'es-MX', 'en-AU', 'en-CA', 'zh-SG', 'zh-MO', 'zh-MY', 'zh-US', 'zh-Hant-MY', 'xx', '', 'x'.repeat(200)])('%s has no region', tag => { expect(resolveRegion(tag)).toBeUndefined() })
  it('has a profile for each of the nine regions and only for a canonical tag', () => {
    expect(REGION_TAGS).toEqual(['en-US', 'en-GB', 'zh-TW', 'zh-CN', 'zh-HK', 'ja-JP', 'ko-KR', 'de-DE', 'es-ES'])
    for (const tag of REGION_TAGS) expect(regionOf(tag)?.tag).toBe(tag)
    for (const tag of ['zh-tw', 'ja', 'toString', '__proto__', 'constructor']) expect(regionOf(tag)).toBeUndefined()
  })
})

describe('Taiwan, as Excel for Windows shows it', () => {
  it.each([
    [14, ['2027/1/1', '2026/1/1', '2026/11/23']],
    [15, ['1-Jan-27', '1-Jan-26', '23-Nov-26']],
    [16, ['1-Jan', '1-Jan', '23-Nov']],
    [17, ['Jan-27', 'Jan-26', 'Nov-26']],
    [18, ['01:30 PM', '12:05 AM', '11:59 PM']],
    [19, ['01:30:00 PM', '12:05:00 AM', '11:59:59 PM']],
    [20, ['13:30', '00:05', '23:59']],
    [21, ['13:30:00', '00:05:00', '23:59:59']],
    [22, ['2027/1/1 13:30', '2026/1/1 00:05', '2026/11/23 23:59']],
    [27, ['116/1/1', '115/1/1', '115/11/23']],
    [28, ['116年1月1日', '115年1月1日', '115年11月23日']],
    [30, ['1/1/27', '1/1/26', '11/23/26']],
    [31, ['2027年1月1日', '2026年1月1日', '2026年11月23日']],
    [36, ['116/1/1', '115/1/1', '115/11/23']],
    [50, ['116/1/1', '115/1/1', '115/11/23']],
    [57, ['116/1/1', '115/1/1', '115/11/23']],
    [58, ['116年1月1日', '115年1月1日', '115年11月23日']],
  ] as const)('built-in date id %i', (numFmtId, expected) => {
    expect(shown('zh-TW', { numFmtId }, DATES)).toEqual(expected)
    // A negative date fills the cell with hashes, also under the ROC calendar.
    expect(shown('zh-TW', { numFmtId }, [-37.905])).toEqual(['#'])
  })
  it('serial 0 keeps the Gregorian year under the ROC calendar', () => {
    expect(shown('zh-TW', { numFmtId: 27 }, [0])).toEqual(['1900/1/0'])
    expect(shown('zh-TW', { numFmtId: 28 }, [0])).toEqual(['1900年1月0日'])
  })
  it.each([
    [5, ['$1,234,568', '-$1,234,568', '$0', '$1', '-$38']],
    [6, ['$1,234,568', '-$1,234,568', '$0', '$1', '-$38']],
    [7, ['$1,234,567.89', '-$1,234,567.89', '$0.00', '$0.50', '-$37.91']],
    [8, ['$1,234,567.89', '-$1,234,567.89', '$0.00', '$0.50', '-$37.91']],
    [37, ['1,234,568', '-1,234,568', '0', '1', '-38']],
    [38, ['1,234,568', '-1,234,568', '0', '1', '-38']],
    [39, ['1,234,567.89', '-1,234,567.89', '0.00', '0.50', '-37.91']],
    [40, ['1,234,567.89', '-1,234,567.89', '0.00', '0.50', '-37.91']],
    // Accounting: Excel fills the cell width between the symbol and the number, and pads the `??` of a zero
    // with two spaces (" $-   "). The viewer drops the fill and, as under en-US, that padding.
    [41, [' 1,234,568 ', '-1,234,568 ', ' - ', ' 1 ', '-38 ']],
    [42, [' $1,234,568 ', '-$1,234,568 ', ' $- ', ' $1 ', '-$38 ']],
    [43, [' 1,234,567.89 ', '-1,234,567.89 ', ' - ', ' 0.50 ', '-37.91 ']],
    [44, [' $1,234,567.89 ', '-$1,234,567.89 ', ' $- ', ' $0.50 ', '-$37.91 ']],
  ] as const)('built-in currency and accounting id %i', (numFmtId, expected) => {
    expect(shown('zh-TW', { numFmtId }, NUMBERS)).toEqual(expected)
  })
  it.each([
    ['General', ['46388.5625', '46023.00347', '46349.99999']],
    ['m/d/yyyy', ['1/1/2027', '1/1/2026', '11/23/2026']],
    ['mmm', ['Jan', 'Jan', 'Nov']],
    ['mmmm', ['January', 'January', 'November']],
    ['mmmmm', ['J', 'J', 'N']],
    ['ddd', ['Fri', 'Thu', 'Mon']],
    ['dddd', ['Friday', 'Thursday', 'Monday']],
    ['aaa', ['週五', '週四', '週一']],
    ['aaaa', ['星期五', '星期四', '星期一']],
    ['yyyy-mm-dd', ['2027-01-01', '2026-01-01', '2026-11-23']],
    ['dd/mm/yyyy', ['01/01/2027', '01/01/2026', '23/11/2026']],
    ['d mmmm yyyy', ['1 January 2027', '1 January 2026', '23 November 2026']],
    ['[$-409]d mmmm yyyy', ['1 January 2027', '1 January 2026', '23 November 2026']],
    ['[$-404]d mmmm yyyy', ['1 一月 2027', '1 一月 2026', '23 十一月 2026']],
    ['[$-404]aaaa', ['星期五', '星期四', '星期一']],
    ['[$-407]d. mmmm yyyy', ['1. Januar 2027', '1. Januar 2026', '23. November 2026']],
    ['[$-407]dddd', ['Freitag', 'Donnerstag', 'Montag']],
    ['[$-F800]dddd, mmmm dd, yyyy', ['2027年1月1日', '2026年1月1日', '2026年11月23日']],
    ['[$-F400]h:mm:ss AM/PM', ['下午 01:30:00', '上午 12:05:00', '下午 11:59:59']],
  ] as const)('saved format %s', (formatCode, expected) => {
    // A code saved in the file is not a built-in: "m/d/yyyy" stays month first.
    expect(shown('zh-TW', formatCode === 'General' ? { numFmtId: 0 } : { formatCode }, DATES)).toEqual(expected)
  })
  it('keeps a saved currency format as the file has it', () => {
    expect(shown('zh-TW', { formatCode: '#,##0 ;(#,##0)' }, NUMBERS)).toEqual(['1,234,568 ', '(1,234,568)', '0 ', '1 ', '(38)'])
    expect(shown('zh-TW', { formatCode: '[$€-407]#,##0.00' }, NUMBERS)).toEqual(['€1,234,567.89', '-€1,234,567.89', '€0.00', '€0.50', '-€37.91'])
  })
  it.each([
    ['2027/1/2', 46389], ['2027-01-02', 46389], ['1/2/27', 36949], ['27/1/2', 46389],
    ['1/2/2027', '#VALUE!'], ['13/2/2027', '#VALUE!'], ['2/13/2027', '#VALUE!'],
  ] as const)('DATEVALUE("%s")', (text, expected) => {
    const result = dateTextParse(text, '1900', 'zh-TW')
    if (typeof expected === 'number') expect(result).toEqual({ status: 'parsed', serial: expected })
    else expect(result.status).toBe('invalid-date')
  })
  it('TEXT reads its code as written, whatever the region', () => {
    const ctx = { semantics: semantics('zh-TW') } as never
    expect(evaluateFormula('TEXT(46388.5625,"m/d/yyyy")', ctx)).toBe('1/1/2027')
    expect(evaluateFormula('TEXT(46388.5625,"yyyy/m/d")', ctx)).toBe('2027/1/1')
    expect(evaluateFormula('TEXT(1234567.891,"#,##0.00")', ctx)).toBe('1,234,567.89')
    expect(evaluateFormula('TEXT(46388.5625,"mmmm")', ctx)).toBe('January')
    expect(evaluateFormula('TEXT(46388.5625,"dddd")', ctx)).toBe('Friday')
    expect(evaluateFormula('TEXT(46388.5625,"aaaa")', ctx)).toBe('星期五')
  })
  it('gives a macro Currency write the format Excel reports', () => {
    expect(writtenCurrencyFormat('zh-TW')).toBe('$#,##0.00;-$#,##0.00')
    expect(writtenCurrencyFormat('en-US')).toBe(WRITTEN_CURRENCY_FORMAT)
    expect(writtenCurrencyFormat(undefined)).toBe(WRITTEN_CURRENCY_FORMAT)
    expect(shown('zh-TW', { numFmtId: 7, formatCode: writtenCurrencyFormat('zh-TW') }, [-37.905])).toEqual(['-$37.91'])
    // A macro's Currency write stays a Currency cell in every region, quoted symbol or not.
    for (const tag of REGION_TAGS) expect(currencyFormat({ numFmtId: 7, formatCode: writtenCurrencyFormat(tag) } as never), tag).toBe(true)
    expect(currencyFormat({ numFmtId: 164, formatCode: '"£"#,##0.00;-"£"#,##0.00' } as never)).toBe(false)
  })
})

// Readings from Excel 16.0 (build 20430) for Windows with the Windows regional format set to each region.
describe('the other regions, measured in Excel', () => {
  it.each([
    ['en-US', '1/1/2027', '1/1/2027 13:30', '1:30 PM', '13:30'],
    ['en-GB', '01/01/2027', '01/01/2027 13:30', '1:30 PM', '13:30'],
    ['zh-CN', '2027/1/1', '2027/1/1 13:30', '1:30 下午', '13:30'],
    ['zh-HK', '1/1/2027', '1/1/2027 13:30', '1:30 下午', '13:30'],
    ['ja-JP', '2027/01/01', '2027/01/01 13:30', '1:30 午後', '13:30'],
    ['ko-KR', '2027-01-01', '2027-01-01 13:30', '1:30 오후', '13:30'],
    ['de-DE', '01.01.2027', '01.01.2027 13:30', '1:30 PM', '13:30'],
    ['es-ES', '01/01/2027', '01/01/2027 13:30', '1:30 PM', '13:30'],
  ])('%s built-in dates and times', (region, date, dateTime, twelve, twentyFour) => {
    expect([14, 22, 18, 20].map(id => formatValue(46388.5625, id, semantics(region)))).toEqual([date, dateTime, twelve, twentyFour])
  })
  // 2026-01-01 00:05 under ids 15, 16, 17, 20, 21, 22 and 30: what pads, and Germany's own day-month forms.
  it.each([
    ['en-US', ['1-Jan-26', '1-Jan', 'Jan-26', '0:05', '0:05:00', '1/1/2026 0:05']],
    ['en-GB', ['01-Jan-26', '01-Jan', 'Jan-26', '00:05', '00:05:00', '01/01/2026 00:05', '01/01/26']],
    ['zh-CN', ['1-Jan-26', '1-Jan', 'Jan-26', '0:05', '0:05:00', '2026/1/1 0:05']],
    ['zh-HK', ['1-Jan-26', '1-Jan', 'Jan-26', '0:05', '0:05:00', '1/1/2026 0:05']],
    ['ja-JP', ['01-Jan-26', '01-Jan', 'Jan-26', '0:05', '0:05:00', '2026/01/01 0:05', '01/01/26']],
    ['ko-KR', ['01-Jan-26', '01-Jan', 'Jan-26', '0:05', '0:05:00', '2026-01-01 0:05', '01-01-26']],
    ['de-DE', ['01. Jan 26', '01. Jan', 'Jan 26', '00:05', '00:05:00', '01.01.2026 00:05', '01.01.26']],
    ['es-ES', ['01-Jan-26', '01-Jan', 'Jan-26', '0:05', '0:05:00', '01/01/2026 0:05', '01/01/26']],
  ] as const)('%s pads the built-in dates and clocks as Excel does', (region, texts) => {
    expect([15, 16, 17, 20, 21, 22, 30].slice(0, texts.length).map(id => formatValue(46023.003472222, id, semantics(region)))).toEqual(texts)
  })
  it.each([
    ['en-GB', ['01 January 2027', '13:30:00']], ['zh-CN', ['2027年1月1日', '13:30:00']], ['zh-HK', ['2027年1月1日', '13:30:00']], ['ja-JP', ['2027年1月1日', '13:30:00']],
    ['ko-KR', ['2027년 1월 1일 금요일', '오후 1:30:00']], ['de-DE', ['Freitag, 1. Januar 2027', '13:30:00']], ['es-ES', ['viernes, 1 de enero de 2027', '13:30:00']],
  ] as const)('%s system long date and time', (region, texts) => {
    expect(['[$-F800]dddd, mmmm dd, yyyy', '[$-F400]h:mm:ss AM/PM'].map(formatCode => shown(region, { formatCode }, DATES.slice(0, 1))[0])).toEqual(texts)
  })
  it.each([
    ['en-GB', [' 1,234,568 ', '-1,234,568 ', ' £1,234,568 ', '-£1,234,568 ']],
    ['zh-CN', [' 1,234,568 ', ' -1,234,568 ', ' ¥1,234,568 ', ' ¥-1,234,568 ']],
    ['zh-HK', [' 1,234,568 ', ' (1,234,568)', ' HK$1,234,568 ', ' HK$(1,234,568)']],
    ['ja-JP', [' 1,234,568 ', '-1,234,568 ', ' ¥1,234,568 ', '-¥1,234,568 ']],
    ['ko-KR', [' 1,234,568 ', '-1,234,568 ', ' ₩1,234,568 ', '-₩1,234,568 ']],
    ['de-DE', [' 1.234.568 ', '-1.234.568 ', ' 1.234.568 € ', '-1.234.568 € ']],
    ['es-ES', [' 1.234.568 ', '-1.234.568 ', ' 1.234.568 € ', '-1.234.568 € ']],
  ] as const)('%s accounting formats (Excel fills the gap a * leaves to the column width; the viewer shows none)', (region, texts) => {
    const sem = semantics(region)
    expect([formatValue(1234567.891, 41, sem), formatValue(-1234567.891, 41, sem), formatValue(1234567.891, 42, sem), formatValue(-1234567.891, 42, sem)]).toEqual(texts)
  })
  it.each([
    ['en-US', '1,234,567.89', '$1,234,567.89 ', '($37.91)', '-37.905'],
    ['en-GB', '1,234,567.89', '£1,234,567.89', '-£37.91', '-37.905'],
    ['zh-CN', '1,234,567.89', '¥1,234,567.89', '¥-37.91', '-37.905'],
    ['zh-HK', '1,234,567.89', 'HK$1,234,567.89 ', '(HK$37.91)', '-37.905'],
    ['ja-JP', '1,234,567.89', '¥1,234,567.89', '-¥37.91', '-37.905'],
    ['ko-KR', '1,234,567.89', '₩1,234,567.89', '-₩37.91', '-37.905'],
    ['de-DE', '1.234.567,89', '1.234.567,89 €', '-37,91 €', '-37,905'],
    ['es-ES', '1.234.567,89', '1.234.567,89 €', '-37,91 €', '-37,905'],
  ])('%s separators and currency', (region, grouped, money, negative, general) => {
    const sem = semantics(region)
    expect([formatValue(1234567.891, 4, sem), formatValue(1234567.891, 7, sem), formatValue(-37.905, 7, sem), formatValue(-37.905, 0, sem)]).toEqual([grouped, money, negative, general])
  })
  it('Germany: the date separator of a bare slash, decimal commas in every number format, and English names outside the long date', () => {
    // Measured on an Excel whose own language is not German: untagged names stay English; the system long date and a [$-407] tag are German.
    expect(shown('de-DE', { formatCode: 'dddd, d. mmmm yyyy' }, DATES.slice(0, 1))).toEqual(['Friday, 1. January 2027'])
    expect(shown('de-DE', { formatCode: '[$-407]dddd, d. mmmm yyyy' }, DATES.slice(0, 1))).toEqual(['Freitag, 1. Januar 2027'])
    expect(shown('de-DE', { formatCode: 'yyyy/m/d' }, DATES.slice(0, 1))).toEqual(['2027.1.1'])
    expect(shown('de-DE', { formatCode: 'dd/mm/yyyy' }, DATES.slice(0, 1))).toEqual(['01.01.2027'])
    expect(shown('de-DE', { formatCode: 'dd"/"mm"/"yyyy' }, DATES.slice(0, 1))).toEqual(['01/01/2027'])
    expect(shown('de-DE', { formatCode: '[$-F800]dddd, mmmm dd, yyyy' }, DATES.slice(0, 1))).toEqual(['Freitag, 1. Januar 2027'])
    expect(shown('de-DE', { formatCode: '[$-409]dddd' }, DATES.slice(0, 1))).toEqual(['Friday'])
    expect(shown('de-DE', { formatCode: '0.00E+00' }, [1234567.891])).toEqual(['1,23E+06'])
    expect(shown('de-DE', { formatCode: '0.0%' }, [0.1234])).toEqual(['12,3%'])
    expect(shown('de-DE', { formatCode: '#,##0.00 "kg."' }, [1234.5])).toEqual(['1.234,50 kg.'])
    expect(shown('de-DE', { formatCode: '[h]:mm:ss.0' }, [1.5])).toEqual(['36:00:00,0'])
    expect(shown('de-DE', { numFmtId: 0 }, [0.5, 1e21])).toEqual(['0,5', '1E+21'])
  })
  it('Spain and Korea: the long date and time of the region', () => {
    expect(shown('es-ES', { formatCode: '[$-F800]dddd, mmmm dd, yyyy' }, DATES.slice(0, 1))).toEqual(['viernes, 1 de enero de 2027'])
    expect(shown('ko-KR', { formatCode: '[$-F400]h:mm:ss AM/PM' }, DATES.slice(0, 1))).toEqual(['오후 1:30:00'])
    expect(shown('ja-JP', { formatCode: 'aaaa' }, DATES.slice(0, 1))).toEqual(['金曜日'])
  })
  it('a local weekday token outside East Asia stays unsupported, with a diagnostic', () => {
    const sheet = sheetFor('de-DE')
    expect(cellDisplayText(sheet, { value: 46388, style: { numFmtId: 164, formatCode: 'aaaa' } as XlsxCellStyle })).toBe('46388')
    expect((sheet as unknown as { diagnostics: Array<{ message: string }> }).diagnostics[0].message).toMatch(/aaa/)
  })
  it.each([
    ['en-GB', '13/2/2027', 46431], ['de-DE', '13.2.2027', 46431], ['de-DE', '13/2/2027', 46431], ['es-ES', '1/2/2027', 46419],
    ['zh-HK', '1/2/2027', 46419], ['ja-JP', '2027/1/2', 46389], ['ko-KR', '2027-1-2', 46389], ['ko-KR', '2027/1/2', 46389], ['de-DE', '2027-01-02', 46389],
  ] as const)('%s reads the text date %s', (region, text, serial) => {
    expect(dateTextParse(text, '1900', region)).toEqual({ status: 'parsed', serial })
  })
  // [text, then the serial or '#VALUE!' per region] as Excel's DATEVALUE answered.
  const ORDER = ['en-GB', 'zh-CN', 'zh-HK', 'ja-JP', 'ko-KR', 'de-DE', 'es-ES'] as const
  it.each([
    ['1/2/2027', [46419, 'X', 46419, 'X', 'X', 46419, 46419]],
    ['2027/1/2', [46389, 46389, 46389, 46389, 46389, 46389, 46389]],
    ['2027-01-02', [46389, 46389, 46389, 46389, 46389, 46389, 46389]],
    ['13/2/2027', [46431, 'X', 46431, 'X', 'X', 46431, 46431]],
    ['2/13/2027', ['X', 'X', 'X', 'X', 'X', 'X', 'X']],
    ['1.2.2027', ['X', 'X', 'X', 'X', 'X', 46419, 'X']],
    ['1-2-2027', [46419, 'X', 46419, 'X', 'X', 46419, 46419]],
    ['27/1/2', [37283, 46389, 37283, 46389, 46389, 37283, 37283]],
    ['1/2/27', [46419, 36949, 46419, 36949, 36949, 46419, 46419]],
    ['2027年1月2日', [undefined, 46389, undefined, 46389, 46389, undefined, undefined]],
  ] as const)('DATEVALUE("%s") in each region', (text, answers) => {
    ORDER.forEach((region, index) => {
      const answer = answers[index]
      if (answer === undefined) return // #VALUE! in Excel; the viewer refuses text with letters it does not read (a gate, also #VALUE!)
      const parsed = dateTextParse(text, '1900', region)
      expect([region, parsed.status === 'parsed' ? parsed.serial : parsed.status]).toEqual([region, answer === 'X' ? 'invalid-date' : answer])
    })
  })
  it('a text date with a month name stays a capability gate, not an invented date', () => {
    expect(dateTextParse('2 Jan 2027', '1900', 'en-GB').status).toBe('unsupported-locale')
    expect(dateTextParse('2. Januar 2027', '1900', 'de-DE').status).toBe('unsupported-locale')
    expect(dateTextParse('31/2/2027', '1900', 'en-GB').status).toBe('invalid-date')
  })
  it('TEXT reads German and Spanish format strings in their own notation', () => {
    const text = (region: string, value: number, code: string) => evaluateFormula(`TEXT(${value},"${code.replace(/"/g, '""')}")`, { semantics: semantics(region) } as never)
    for (const region of ['de-DE', 'es-ES']) {
      expect([region, text(region, 1234567.891, '#.##0,00'), text(region, 1234.5, '0,00'), text(region, 1234.5, '0.00'), text(region, 0.5, '0%'), text(region, 7, '000')])
        .toEqual([region, '1.234.567,89', '1234,50', '1.235', '50%', '007'])
      expect(text(region, 46388.5625, 'General')).toBe('#VALUE!')
      expect(text(region, 46388.5625, 'hh:MM')).toBe('13:30')
    }
    expect(text('de-DE', 46388.5625, 'TT.MM.JJJJ')).toBe('01.01.2027')
    // Each section is a number or a date code on its own: a date section does not change a number section's marks.
    expect(text('de-DE', 1234.56, '0,00;TT.MM.JJJJ')).toBe('1234,56')
    expect(text('de-DE', 1234.56, '#.##0,00;TT.MM.JJJJ')).toBe('1.234,56')
    expect(text('de-DE', 46388.5625, 'JJJJ-MM-TT hh:mm:ss')).toBe('2027-01-01 13:30:00')
    expect(text('de-DE', 46388.5625, 'TTTT, T. MMMM JJJJ')).toBe('Friday, 1. January 2027')
    expect(text('de-DE', 46388.5625, 'MM')).toBe('01')
    expect(text('de-DE', 46388.5625, 'Standard')).toBe('46388,5625')
    expect(text('es-ES', 46388.5625, 'dd/mm/aaaa')).toBe('01/01/2027')
    expect(text('es-ES', 46388.5625, 'aaaa-mm-dd hh:mm:ss')).toBe('2027-01-01 13:30:00')
    expect(text('es-ES', 46388.5625, 'dddd, d "de" mmmm "de" aaaa')).toBe('Friday, 1 de January de 2027')
    expect(text('es-ES', 46388.5625, 'aaaa')).toBe('2027')
    expect(text('es-ES', 46388.5625, 'Estándar')).toBe('46388,5625')
    expect(evaluateFormula('TEXT("abc","0.00")', { semantics: semantics('de-DE') } as never)).toBe('abc')
  })
  it('TEXT refuses the letters Excel reads as something else there, and never reads them as a US code', () => {
    // Excel shows "yyyy-30-dd" for the first under Germany and "yyyy-01-01" under Spain; the viewer refuses these.
    for (const [region, code] of [['de-DE', 'yyyy-mm-dd'], ['de-DE', 'mmmm'], ['de-DE', 'dddd'], ['de-DE', 'mm'], ['es-ES', 'yyyy-mm-dd'], ['es-ES', 'TT.MM.JJJJ'], ['de-DE', '[Red]0,00']] as const) {
      const c = { semantics: semantics(region) } as { unsupportedFeatures?: Set<string> }
      expect([region, code, evaluateFormula(`TEXT(46388.5625,"${code}")`, c as never)]).toEqual([region, code, '#NAME?'])
      expect(c.unsupportedFeatures?.has('format-unsupported')).toBe(true)
    }
  })
  it('TEXT knows General by its name in the region', () => {
    const general = (region: string, name: string) => evaluateFormula(`TEXT(46388.5625,"${name}")`, { semantics: semantics(region) } as never)
    expect(['en-US', 'en-GB', 'zh-TW', 'zh-HK'].map(region => general(region, 'General'))).toEqual(['46388.5625', '46388.5625', '46388.5625', '46388.5625'])
    expect(['zh-CN', 'ja-JP', 'ko-KR'].map(region => general(region, 'General'))).toEqual(['#VALUE!', '#VALUE!', '#VALUE!'])
    expect([general('zh-CN', 'G/通用格式'), general('ja-JP', 'G/標準'), general('ko-KR', 'G/표준')]).toEqual(['46388.5625', '46388.5625', '46388.5625'])
    expect(evaluateFormula('TEXT(1E+20,"General")', { semantics: semantics('en-US') } as never)).toBe('1E+20')
    const us = (value: string) => evaluateFormula(`TEXT(${value},"General")`, { semantics: semantics('en-US') } as never)
    expect(['0.00001', '0.000012345678', '0.0000000001', '-0.5', '0', '123456789012', '1234567.891', '-37.905', '99999999999.9', '99999999999', '9999.99999999'].map(us))
      .toEqual(['0.00001', '1.23457E-05', '1E-10', '-0.5', '0', '1.23457E+11', '1234567.891', '-37.905', '1E+11', '99999999999', '10000'])
    expect(evaluateFormula('TEXT(0.1,"General")', { semantics: semantics('de-DE') } as never)).toBe('#VALUE!')
  })
})

describe('the region option of the parser', () => {
  async function workbook() {
    const zip = await JSZip.loadAsync(await buildXlsx([{ name: 'Data', rows: [{ r: 1, cells: [{ ref: 'A1', v: 46388.5625 }, { ref: 'B1', v: -37.905 }, { ref: 'C1', formula: 'DATEVALUE("13/2/2027")' }, { ref: 'D1', v: 1234.5 }] }] }]))
    const styles = await zip.file('xl/styles.xml')!.async('string'), at = styles.indexOf('</cellXfs>')
    const base = styles.slice(styles.indexOf('<cellXfs'), at).split('<xf ').length - 1
    const xf = (id: number) => `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`
    zip.file('xl/styles.xml', styles.slice(0, at) + xf(14) + xf(7) + styles.slice(at))
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    zip.file('xl/worksheets/sheet1.xml', sheet.replace(/<c r="A1"(?: s="\d+")?/, `<c r="A1" s="${base}"`).replace(/<c r="B1"(?: s="\d+")?/, `<c r="B1" s="${base + 1}"`))
    return zip.generateAsync({ type: 'uint8array' })
  }
  const texts = async (region?: string) => {
    const doc = await parseXlsx(await OfficePackage.load(await workbook()), region === undefined ? {} : { region })
    const sheet = doc.sheets[0]
    return { locale: sheet.semantics?.locale, cells: sheet.rows[0].cells.map(cell => cellDisplayText(sheet, cell)) }
  }
  it('is en-US by default and for an unknown tag', async () => {
    const us = { locale: 'en-US', cells: ['1/1/2027', '($37.91)', '#VALUE!', '1234.5'] }
    expect(await texts()).toEqual(us)
    expect(await texts('xx-XX')).toEqual(us)
  })
  it('shows Taiwan, German and British contents, and evaluates text dates in the region order', async () => {
    expect(await texts('zh-Hant-TW')).toEqual({ locale: 'zh-TW', cells: ['2027/1/1', '-$37.91', '#VALUE!', '1234.5'] })
    expect(await texts('de')).toEqual({ locale: 'de-DE', cells: ['01.01.2027', '-37,91 €', '46431', '1234,5'] })
    expect(await texts('en-GB')).toEqual({ locale: 'en-GB', cells: ['01/01/2027', '-£37.91', '46431', '1234.5'] })
  })
})

describe('chart labels follow the workbook region', () => {
  it('formats label codes with the region names and separators', () => {
    const us = createChartFormatter(createChartWorkspace('mobile')), de = createChartFormatter(createChartWorkspace('mobile'), 'de-DE'), tw = createChartFormatter(createChartWorkspace('mobile'), 'zh-TW')
    expect(us.format(1234.5, '#,##0.00', '1900')).toBe('1,234.50')
    expect(de.format(1234.5, '#,##0.00', '1900')).toBe('1.234,50')
    expect(de.format(1234.5, undefined, '1900')).toBe('1234,5')
    expect(de.format(46388, 'mmmm', '1900')).toBe('January')
    expect(de.format(46388, 'm/d/yyyy', '1900')).toBe('1.1.2027')
    expect(tw.format(46388, 'aaaa', '1900')).toBe('星期五')
    expect(tw.format(1234.5, undefined, '1900')).toBe('1234.5')
  })
  it('reads a built-in format id as the region code', () => {
    expect(sourceFormat({ numFmtId: 14 })).toBe('m/d/yyyy')
    expect(sourceFormat({ numFmtId: 14 }, 'zh-TW')).toBe('yyyy/m/d')
    expect(sourceFormat({ numFmtId: 22 }, 'zh-TW')).toBe('yyyy/m/d hh:mm')
    expect(sourceFormat({ numFmtId: 14 }, 'de-DE')).toBe('dd/mm/yyyy')
    expect(sourceFormat({ numFmtId: 2 }, 'de-DE')).toBe('0.00')
    expect(sourceFormat({ numFmtId: 14, formatCode: 'yyyy' }, 'de-DE')).toBe('yyyy')
  })
  it('stamps the region on chart models, and nothing for en-US', () => {
    const drawings = (): Parameters<typeof stampWorkbookEpoch>[0] => [{ content: { kind: 'xlsxChart', chart: { groups: [], axes: [], categories: [] } } }] as never
    const chartOf = (list: ReturnType<typeof drawings>) => (list![0].content as unknown as { chart: { region?: string; workbookEpoch?: string } }).chart
    const us = drawings(), before = chartOf(us)
    stampWorkbookEpoch(us, '1900', 'en-US')
    expect(chartOf(us)).toBe(before)
    const tw = drawings()
    stampWorkbookEpoch(tw, '1904', 'zh-TW')
    expect(chartOf(tw)).toMatchObject({ region: 'zh-TW', workbookEpoch: '1904' })
    const de = drawings()
    stampWorkbookEpoch(de, '1900', 'de-DE')
    expect(chartOf(de).region).toBe('de-DE')
    expect(chartOf(de).workbookEpoch).toBeUndefined()
  })
})
