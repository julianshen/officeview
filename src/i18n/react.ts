import { createContext, useContext, useEffect, useMemo, useState } from 'react'
import { EN, say } from './say'
import type { Loaded } from './load'
import type { Area, T, TextSource, ViewerMessages } from './types'

/** The text of the viewer above. Undefined while its language loads. */
export const TextContext = createContext<TextSource | undefined>(EN)

/** A chunk that fails to load warns once; the viewer goes on without it. */
export const warnChunk = (e: unknown) => console.warn('[officeview] chunk not loaded', e)

/** @internal Tests stall or fail the language file through this. `english` words messages while a language is missing. */
export const textLoader: { load: () => Promise<typeof import('./load')>, english?: Loaded } = { load: () => import('./load') }

/**
 * Loads a language for what is `wanted`, again when either changes. `got` receives it, or null when it cannot be loaded.
 * It is also called with nothing, once, when a reader has been `waiting` for the same thing for 3 seconds; the language
 * may still arrive after that. An answer for an earlier language is dropped.
 */
export function useLanguage(waiting: unknown, wanted: unknown, locale: string | undefined, got: (x?: Loaded | null) => void): void {
  useEffect(() => {
    if (!waiting) return
    const late = setTimeout(() => { warnChunk('yet: language'); got() }, 3000)
    return () => clearTimeout(late)
  }, [waiting])
  useEffect(() => {
    let live = true
    if (wanted) void textLoader.load().then((m) => (textLoader.english = m.english, m.load(locale))).catch(warnChunk).then((x) => { if (live) got(x || null) })
    return () => { live = false }
  }, [wanted, locale])
}

/** The text for a viewer: undefined until its first language is ready; a change keeps the current text until then. */
export function useTextSource(locale?: string, over?: Partial<ViewerMessages>): TextSource | undefined {
  const [s, set] = useState<TextSource | undefined>(locale ? undefined : EN)
  useLanguage(!s, locale, locale, (x) => set((now) => x ?? now ?? EN))
  useEffect(() => { if (!locale) set(EN) }, [locale])
  return useMemo(() => s && over ? { ...s, over } : s, [s, over])
}

/** Text for an on-demand view. The function stays the same until the text changes, so it can be an effect's dependency. */
export function useText<A extends Area>(area: A): T<A> {
  const source = useContext(TextContext)
  return useMemo(() => say(source, area), [source, area])
}
