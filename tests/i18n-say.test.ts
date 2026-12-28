import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { fmt } from '../src/i18n/fmt'
import { EN, say } from '../src/i18n/say'
import type { Fmt, TextSource } from '../src/i18n/types'
import type { XlsxSheet } from '../src/xlsx/types'
import { LARGE_EXPORT_MESSAGE, sheetPaintable } from '../src/render/paint'

const area = {
  'a.x': 'Hello',
  'a.n': ({ n }: { n: number }, f: Fmt) => f.plural(n, { one: `${n} page`, other: `${n} pages` }),
}
const src = (over?: object, table: object = {}, tag = 'de') => ({ tag, table, over, f: fmt(tag) }) as TextSource

describe('looking a message up', () => {
  it('uses the host text, then the language, then English', () => {
    expect(say(src({ 'a.x': 'Host' }, { 'a.x': 'Hallo' }), area)('a.x')).toBe('Host')
    expect(say(src(undefined, { 'a.x': 'Hallo' }), area)('a.x')).toBe('Hallo')
    expect(say(src(), area)('a.x')).toBe('Hello')
  })
  it('is blank while the text loads', () => {
    expect(say(undefined, area)('a.x')).toBe('')
    expect(say(undefined, area)('a.n', { n: 2 })).toBe('')
  })
  it('runs English and host functions with the formatter', () => {
    expect(say(EN, area)('a.n', { n: 1 })).toBe('1 page')
    expect(say(EN, area)('a.n', { n: 2 })).toBe('2 pages')
    expect(say(src({ 'a.n': ({ n }: { n: number }, f: Fmt) => f.num(n) }), area)('a.n', { n: 1234 })).toBe('1.234')
  })
})

describe('formatting for the language', () => {
  it('writes numbers, percentages, plurals and lists', () => {
    expect(fmt('de').percent(0.72)).toBe('72\u00a0%')
    expect(fmt('en-US').percent(0.72)).toBe('72%')
    expect(fmt('ja').plural(1, { other: '1 件' })).toBe('1 件')
    expect(fmt('en-US').list(['a', 'b', 'c'])).toBe('a, b, and c')
  })
  it('rounds a percentage as the zoom always was', () => {
    // 1224 / 960 * 100 is 127.49999999999999, where Intl alone says 128%.
    expect(['en-US', 'ja'].map((tag) => fmt(tag).percent(1224 / 960))).toEqual(['127%', '127%'])
    expect(fmt('de').percent(1224 / 960)).toBe('127\u00a0%')
  })
  it('writes a time as hours and minutes', () => {
    const at = new Date(2026, 11, 28, 15, 4, 59)
    expect(fmt('de').time(at)).toBe('15:04')
    expect(fmt('en-US').time(at).replace(/\s/g, ' ')).toBe('3:04 PM')
  })
})

it('nothing here imports React', () => {
  for (const f of ['say', 'fmt', 'types', 'en/core', 'en/errors']) expect(readFileSync(`src/i18n/${f}.ts`, 'utf8')).not.toMatch(/from ['"]react/)
})

describe('the page that stands in for a sheet too large to export', () => {
  const sheet: XlsxSheet = { name: 'Data', rows: [{ index: 16_385, cells: [{ ref: 'A16386', row: 16_385, col: 0, value: 'far', styleIndex: 0 }] }], cols: [], merges: [], mergeRanges: [] }
  function lines(text?: () => TextSource | undefined) {
    const page = sheetPaintable(sheet, {}, undefined, text)
    expect(page.refusal?.length).toBeGreaterThan(0)
    return () => {
      const drawn: string[] = []
      const ctx = { save() {}, restore() {}, fillRect() {}, fillText: (s: string) => { drawn.push(s) } }
      page.paint(ctx as unknown as CanvasRenderingContext2D)
      return drawn
    }
  }
  const english = ['Sheet "Data" is too large for a static image.', 'This sheet is too large to export as one image.', 'Choose a range or print selected pages.']

  it('is in English when no text is given', () => { expect(lines()()).toEqual(english) })
  it('says the same as the message shown when printing', () => { expect(english.slice(1).join(' ')).toBe(LARGE_EXPORT_MESSAGE) })
  it('reads the text again at each paint', () => {
    let now: TextSource | undefined
    const paint = lines(() => now)
    expect(paint().join('')).toBe('')
    now = src(undefined, { 'core.tooLarge': ({ name }: { name: string }) => `${name}: zu groß`, 'core.tooLargeWhy': 'Grund', 'core.tooLargeFix': 'Abhilfe' })
    expect(paint()).toEqual(['Data: zu groß', 'Grund', 'Abhilfe'])
  })
})
