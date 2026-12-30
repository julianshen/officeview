import type { Fmt, TextSource } from '../i18n/types'

/**
 * Interface text that is painted into a page, slide or sheet: the card of a chart that cannot be drawn, and the labels
 * of a timeline. A painter is many calls below the viewer that knows the language, and other canvases may come between,
 * so the language holds for the length of one (synchronous) paint instead of travelling through every call.
 */
export interface DrawnWords {
  /** The language. Absent for a host that gave only texts of its own. */
  tag?: string
  /** A message, or undefined where the English one applies. */
  text(id: string, args?: Record<string, unknown>): string | undefined
  /** Why a chart is a card, for the engine's English sentence. */
  reason(raw: string): string
}
type Drawn = (words?: DrawnWords) => unknown

let now: { words?: DrawnWords; said: Drawn[] } | undefined

/** Paints in a language. Gives what was worded, to find out later whether another language would read differently. */
export function drawnIn(words: DrawnWords | undefined, paint: () => void): readonly Drawn[] {
  const before = now, mine = now = { words, said: [] as Drawn[] }
  try { paint() } finally { now = before }
  return mine.said
}
/** For a painter: what `make` gives in the language of this paint. */
export function drawn<T>(make: (words?: DrawnWords) => T): T {
  now?.said.push(make)
  return make(now?.words)
}
/** The text of a paint in a language. Two that are equal need no second paint. */
export const drawnKey = (said: readonly Drawn[], words?: DrawnWords): string => said.length ? JSON.stringify(said.map((make) => make(words))) : ''

const warned = new Set<string>()
/** A file and its viewer each load the language, and a page is painted many times, so what is wrong is said once. */
export function warnOnce(message: string, ...details: unknown[]): void {
  if (warned.has(message)) return
  warned.add(message)
  console.warn(message, ...details)
}

let chartReasonId: ((reason: string) => string | undefined) | undefined
/** Set by the viewer's controls when they load: the rules that recognise why a chart is a card. */
export function registerChartReasons(rules: typeof chartReasonId): void { chartReasonId = rules }

/** The painted text of a source. The painters hold the English, so a message nobody gave is left to them. */
export function drawnWords({ tag, table, f }: TextSource, over?: TextSource['over']): DrawnWords {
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
