import { english } from './english'
import type { AssistantMessages, Fmt, Source, T } from './types'

/** Places whose English follows British spelling, as in the viewer. */
const BRITISH = ['gb', 'au', 'nz', 'ie', 'in', 'za', 'ca']

/** The supported language nearest a BCP 47 tag, by the viewer's rules (its `src/i18n/resolve.ts`); undefined when there is none. */
export function resolveLocale(tag: string): string | undefined {
  const [language, ...rest] = tag.toLowerCase().split(/[-_]\w[-_]/)[0].split(/[-_]/)
  const has = (part: string) => rest.includes(part)
  if (language === 'en') return BRITISH.some(has) ? 'en-GB' : 'en-US'
  if (language === 'zh') {
    if (has('hans')) return 'zh-CN'
    if (has('hk') || has('mo')) return 'zh-HK'
    return has('hant') || has('tw') ? 'zh-TW' : 'zh-CN'
  }
  return ['ja', 'ko', 'de', 'es'].includes(language) ? language : undefined
}

export function fmt(locale: string): Fmt {
  let plain: Intl.NumberFormat | undefined
  return {
    num: (n) => (plain ??= new Intl.NumberFormat(locale)).format(n),
    plural: (n, forms) => (new Intl.PluralRules(locale).select(n) === 'one' && forms.one) || forms.other,
  }
}

type Table = () => Promise<Partial<AssistantMessages>>
const none: Table = async () => ({})
/** Each language is a file of its own. `scripts/build-package.ts` allows these dynamic imports and no other. */
const TABLES: Readonly<Record<string, Table>> = {
  // No message of the assistant is spelled differently in British English, or worded differently in Hong Kong.
  'en-US': none,
  'en-GB': none,
  'zh-CN': async () => (await import('./locales/zh-CN')).default,
  'zh-TW': async () => (await import('./locales/zh-TW')).default,
  'zh-HK': async () => (await import('./locales/zh-TW')).default,
  ja: async () => (await import('./locales/ja')).default,
  ko: async () => (await import('./locales/ko')).default,
  de: async () => (await import('./locales/de')).default,
  es: async () => (await import('./locales/es')).default,
}

export const EN: Source = { table: {} }

const warned = new Set<string>()
export function warnOnce(message: string, ...details: unknown[]): void {
  if (warned.has(message)) return
  warned.add(message)
  console.warn(message, ...details)
}

/** Loads one language. A tag with no translation gives American English; a file that cannot be loaded gives undefined, and a later call tries again. */
export async function loadLanguage(locale: string): Promise<Source | undefined> {
  const found = resolveLocale(locale)
  if (!found) warnOnce(`[officeview] no translation for locale "${locale}"; the assistant uses American English`)
  const tag = found ?? 'en-US'
  try {
    return { tag, table: await TABLES[tag]() }
  } catch (error) {
    warnOnce(`[officeview] the assistant's text for "${tag}" could not be loaded; it uses American English`, error)
    return undefined
  }
}

/** Text from a source: the host's own messages first, then the language, then English. Without a source every text is blank. */
export function say(source: Source | undefined, over?: Partial<AssistantMessages>): T {
  const f = fmt(source?.tag ?? 'en-US')
  return (key, ...args) => {
    if (!source) return ''
    const message = (over?.[key] ?? source.table[key] ?? english[key]) as string | ((args: unknown, f: Fmt) => string)
    return typeof message === 'string' ? message : message(args[0], f)
  }
}

export const sayEnglish = say(EN)
