import type { DrawnWords } from '../drawing/drawnText'
import { documentNotices, type AnyDoc } from '../components/loadOfficeSource'
import { codeText } from './codes'
import { errors } from './en/errors'
import { fmt } from './fmt'
import { mainErrorText } from './mainErrors'
import { resolveLocale, type Locale } from './resolve'
import { EN, say } from './say'
import type { Fmt, TextRef, TextSource, ViewerMessages } from './types'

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
/** A file and its viewer each load the language, so what is wrong with it is said once. */
function warnOnce(message: string, ...details: unknown[]): void {
  if (warned.has(message)) return
  warned.add(message)
  console.warn(message, ...details)
}
function supported(tag: string): Locale {
  const found = resolveLocale(tag)
  if (!found) warnOnce(`[officeview] no translation for locale "${tag}"; the interface uses American English`)
  return found ?? 'en-US'
}

/**
 * The text of a message named by id. The id comes from data, so the compiler cannot match it to its arguments.
 * A message that throws, the host's own or one named without its values, gives the English instead.
 */
function named(source: TextSource, { id, args }: TextRef, english: string): string {
  try {
    return (say(source, errors) as unknown as (id: string, args?: Record<string, unknown>) => string)(id, args)
  } catch (e) {
    console.warn(`[officeview] message "${id}" failed`, e)
    return english
  }
}

/** What an error says about its own text. Hosts reject with anything, and a Response has a `text` too. */
function ownText(e: unknown): TextRef | undefined {
  const ref = (e as { text?: Partial<TextRef> } | undefined)?.text
  return typeof ref?.id === 'string' && Object.keys(errors).includes(ref.id) ? ref as TextRef : undefined
}

/** The rules that recognise why a chart is a card. They sit with the viewer's controls, which every viewer loads anyway. */
let chartReasonId: ((reason: string) => string | undefined) | undefined
const chartRules = () => import('../components/viewerControls').then((m) => { chartReasonId = m.chartReasonId }, (e: unknown) => warnOnce('[officeview] the reasons for undrawn charts could not be loaded', e))

/** Text painted into pages. The painters hold the English, so a message without a translation is left to them. */
function drawnWords({ tag, table, f }: TextSource, over?: Table): DrawnWords {
  const text: DrawnWords['text'] = (id, args) => {
    const m = (over as Record<string, unknown> | undefined)?.[id] ?? (table as Record<string, unknown>)[id]
    try {
      return typeof m === 'function' ? String((m as (args: unknown, f: Fmt) => unknown)(args, f)) : m as string | undefined
    } catch (e) {
      warnOnce(`[officeview] message "${id}" failed`, e)
      return undefined
    }
  }
  return { ...(tag ? { tag } : {}), text, reason: (raw) => text(chartReasonId?.(raw) ?? 'controls.chartWhyOther', { raw, detail: raw }) ?? raw }
}

const loaded = (source: TextSource): Loaded => ({
  ...source,
  drawn: (over) => drawnWords(source, over),
  error(e, over) {
    const message = e instanceof Error ? e.message : String(e)
    const ref = ownText(e) ?? codeText(e, message) ?? mainErrorText(message) ?? { id: 'errors.open', args: { detail: message } }
    return named({ ...source, over }, ref, message)
  },
  notices: (doc, over) => documentNotices(doc, (d) => d.text ? named({ ...source, over }, d.text, d.message) : d.message),
})

/** English, with no tag: for a viewer without a locale, or one whose language stalls or fails. */
export const english = loaded(EN)

/** Loads one language. Gives nothing when its table cannot be loaded; a later call tries again. */
export async function load(locale?: string): Promise<Loaded | undefined> {
  if (!locale) return english
  const tag = supported(locale)
  const [table] = await Promise.all([TABLES[tag]().catch((e: unknown) => warnOnce(`[officeview] the text for "${tag}" could not be loaded; the interface uses American English`, e)), chartRules()])
  return table ? loaded({ tag, table, f: fmt(tag) }) : undefined
}
