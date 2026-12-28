import { describe, expect, it } from 'vitest'
import { core } from '../src/i18n/en/core'
import { errors } from '../src/i18n/en/errors'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import enGB from '../src/i18n/locales/en-GB'
import es from '../src/i18n/locales/es'
import ja from '../src/i18n/locales/ja'
import ko from '../src/i18n/locales/ko'
import zhCN from '../src/i18n/locales/zh-CN'
import zhHK from '../src/i18n/locales/zh-HK'
import zhTW from '../src/i18n/locales/zh-TW'
import { resolveLocale } from '../src/i18n/resolve'
import type { Fmt, ViewerMessages } from '../src/i18n/types'

it.each([
  ['en', 'en-US'], ['en-US', 'en-US'], ['en-PH', 'en-US'], ['en-GB', 'en-GB'], ['en-AU', 'en-GB'], ['en-NZ', 'en-GB'],
  ['en-IE', 'en-GB'], ['en-IN', 'en-GB'], ['en-ZA', 'en-GB'], ['en-CA', 'en-GB'],
  ['zh', 'zh-CN'], ['zh-CN', 'zh-CN'], ['zh-SG', 'zh-CN'], ['zh-Hans', 'zh-CN'], ['zh-Hans-HK', 'zh-CN'],
  ['zh-TW', 'zh-TW'], ['zh-Hant', 'zh-TW'], ['zh-Hant-TW', 'zh-TW'],
  ['zh-HK', 'zh-HK'], ['zh-MO', 'zh-HK'], ['zh-Hant-HK', 'zh-HK'], ['zh-Hant-MO', 'zh-HK'],
  ['ja-JP', 'ja'], ['ko-KR', 'ko'], ['de-AT', 'de'], ['es-419', 'es'],
  ['ZH-tw', 'zh-TW'], ['zh_TW', 'zh-TW'], ['fr', undefined], ['nonsense', undefined], ['', undefined],
])('%s is %s', (tag, want) => { expect(resolveLocale(tag)).toBe(want) })

// After a single letter come settings (`-u-ca-` is a calendar) or private notes (`-x-`), never the region.
it.each([
  ['en-US-u-ca-gregory', 'en-US'], ['en-GB-u-ca-gregory', 'en-GB'], ['zh-TW-x-hk', 'zh-TW'], ['zh_CN_x_Hant', 'zh-CN'],
  ['zh-Hant-HK-u-nu-hanidec', 'zh-HK'], ['de-t-en-gb', 'de'], ['x-en-gb', undefined],
])('%s is %s, whatever its extensions say', (tag, want) => { expect(resolveLocale(tag)).toBe(want) })

type FnKeys = { [K in keyof ViewerMessages]: ViewerMessages[K] extends string ? never : K }[keyof ViewerMessages]
/** One sample for each message with arguments. Numbers stay under 1,000, so no separator hides them. */
const SAMPLES: { [K in FnKeys]: Parameters<ViewerMessages[K]>[0] } = {
  'core.page': { w: 816, h: 999 },
  'core.tooLarge': { name: 'Data' },
  'errors.open': { detail: 'DETAIL' },
  'errors.notOffice': { raw: 'RAW' },
  'errors.damaged': { raw: 'RAW' },
  'errors.openDocument': { kind: 'spreadsheet' },
  'errors.notOpened': { detail: 'DETAIL' },
  'errors.download': { status: 'HTTP 404' },
}
const english: ViewerMessages = { ...core, ...errors }
const TABLES: Record<string, Partial<ViewerMessages>> = { 'en-US': english, 'en-GB': enGB, 'zh-CN': zhCN, 'zh-TW': zhTW, 'zh-HK': zhHK, ja, ko, de, es }

function text(table: Partial<ViewerMessages>, tag: string, key: string): string {
  const m = table[key as keyof ViewerMessages] as string | ((args: unknown, f: Fmt) => string)
  return typeof m === 'string' ? m : m(SAMPLES[key as FnKeys], fmt(tag))
}

describe.each(Object.entries(TABLES))('%s', (tag, table) => {
  it('has only clean text', () => {
    for (const key of Object.keys(table)) {
      const s = text(table, tag, key)
      expect(s, key).toMatch(/\S/)
      expect(s, key).toBe(s.trim())
      expect(s, key).not.toMatch(/undefined|\[object|NaN/)
    }
  })
  it('shows every value it is given', () => {
    for (const key of Object.keys(table).filter((k) => k in SAMPLES)) {
      const { raw, ...values } = SAMPLES[key as FnKeys] as Record<string, unknown>
      const s = text(table, tag, key)
      for (const v of Object.values(values)) expect(s, key).toContain(String(v))
      if (raw && tag !== 'en-US') expect(s, key).not.toContain(raw)
    }
  })
})

it('a complete table translates every message', () => {
  for (const [tag, table] of Object.entries({ 'zh-CN': zhCN, 'zh-TW': zhTW, ja, ko, de, es }))
    for (const key of Object.keys(english)) expect(text(table, tag, key), `${tag} ${key}`).not.toBe(text(english, 'en-US', key))
})
it('a partial table holds only what differs from the one it falls back to', () => {
  for (const [table, base] of [[enGB, english], [zhHK, zhTW]] as const)
    for (const key of Object.keys(table)) expect(text(table, 'x', key), key).not.toBe(text(base, 'x', key))
})
