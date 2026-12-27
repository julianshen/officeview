import { documentNotices, type AnyDoc } from '../components/loadOfficeSource'
import { errors } from './en/errors'
import { fmt } from './fmt'
import { mainErrorText } from './mainErrors'
import { resolveLocale, type Locale } from './resolve'
import { EN, say } from './say'
import type { TextRef, TextSource, ViewerMessages } from './types'

type Table = Partial<ViewerMessages>

export interface Loaded extends TextSource {
  /** What a reader sees for an error raised while opening a file. */
  error(e: unknown, over?: Table): string
  /** The load notices of a document. */
  notices(doc: AnyDoc, over?: Table): string[]
}

const TABLES: Record<Locale, () => Promise<Table>> = {
  'en-US': async () => ({}),
  'en-GB': async () => (await import('./locales/en-GB')).default,
  'zh-CN': async () => (await import('./locales/zh-CN')).default,
  'zh-TW': async () => (await import('./locales/zh-TW')).default,
  'zh-HK': async () => {
    const [base, own] = await Promise.all([import('./locales/zh-TW'), import('./locales/zh-HK')])
    return { ...base.default, ...own.default }
  },
  ja: async () => (await import('./locales/ja')).default,
  ko: async () => (await import('./locales/ko')).default,
  de: async () => (await import('./locales/de')).default,
  es: async () => (await import('./locales/es')).default,
}

const warned = new Set<string>()
function supported(tag: string): Locale {
  const found = resolveLocale(tag)
  if (!found && !warned.has(tag)) {
    warned.add(tag)
    console.warn(`[officeview] no translation for locale "${tag}"; the interface uses American English`)
  }
  return found ?? 'en-US'
}

/** The text of a message named by id. The id comes from data, so the compiler cannot match it to its arguments. */
function named(source: TextSource, { id, args }: TextRef): string {
  return (say(source, errors) as unknown as (id: string, args?: Record<string, unknown>) => string)(id, args)
}

/** Loads one language. Without a locale it is English, with no tag. */
export async function load(locale?: string): Promise<Loaded> {
  const tag = locale ? supported(locale) : undefined
  const source: TextSource = tag ? { tag, table: await TABLES[tag](), f: fmt(tag) } : EN
  return {
    ...source,
    error(e, over) {
      const message = e instanceof Error ? e.message : String(e)
      const ref = (e as { text?: TextRef } | undefined)?.text ?? mainErrorText(message) ?? { id: 'errors.open', args: { detail: message } }
      return named({ ...source, over }, ref)
    },
    notices: (doc, over) => documentNotices(doc, (d) => d.text ? named({ ...source, over }, d.text) : d.message),
  }
}
