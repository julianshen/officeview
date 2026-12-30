import { expect, it } from 'vitest'
import { ASSISTANT, assistantRows, csv, LOCALES, rows } from '../scripts/i18n-review'
import { english } from '../src/debug/marked'
import enGB from '../src/i18n/locales/en-GB'
import zhHK from '../src/i18n/locales/zh-HK'

const keys = (tag: (typeof LOCALES)[number]) => rows(tag).slice(1).map(([key]) => key)

it('every message of a complete language is in its sheet once', () => {
  expect(LOCALES).toHaveLength(8)
  for (const tag of LOCALES.filter((t) => t !== 'en-GB' && t !== 'zh-HK')) expect(keys(tag).sort(), tag).toEqual(Object.keys(english).sort())
})
it('zh-HK and en-GB list only their own', () => {
  expect(keys('zh-HK')).toEqual(Object.keys(zhHK))
  expect(keys('en-GB')).toEqual(Object.keys(enGB))
})
it('commas, quotes and line breaks survive', () => {
  expect(csv([['plain', 'one, two', 'say "hi"'], ['', 'first\nsecond', '幻灯片']])).toBe('\uFEFFplain,"one, two","say ""hi"""\r\n,"first\nsecond",幻灯片\r\n')
})
it('a row shows the English, the translation and where it is read', () => {
  expect(rows('de')[0]).toEqual(['Key', 'English', 'Translation', 'Where'])
  expect(rows('de').find(([key]) => key === 'paged.slideOf')).toEqual(['paged.slideOf', 'Slide 3 of 10', 'Folie 3 von 10', 'Page toolbar, status line and thumbnails'])
})
it('no cell is empty or holds a stand-in', () => {
  for (const tag of LOCALES) for (const row of rows(tag)) {
    expect(row, tag).toHaveLength(4)
    for (const cell of row) { expect(cell, row[0]).toMatch(/\S/); expect(cell, row[0]).not.toMatch(/RAW|DETAIL|NOTE/) }
  }
})
it('the assistant has a sheet for each of its languages', () => {
  expect(assistantRows('de').find(([key]) => key === 'step.readSlide')).toEqual(['step.readSlide', 'Reading slide 4', 'Folie 4 wird gelesen', 'A line in the conversation: what the assistant is doing or did'])
  for (const tag of Object.keys(ASSISTANT) as (keyof typeof ASSISTANT)[]) for (const row of assistantRows(tag)) for (const cell of row) expect(cell, `${tag} ${row[0]}`).toMatch(/\S/)
})
