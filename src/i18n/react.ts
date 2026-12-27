import { createContext, useEffect, useMemo, useState } from 'react'
import { EN } from './say'
import type { Loaded } from './load'
import type { TextSource, ViewerMessages } from './types'

/** The text of the viewer above. Undefined while its language loads. */
export const TextContext = createContext<TextSource | undefined>(EN)

/** A chunk that fails to load warns once; the viewer goes on without it. */
export const warnChunk = (e: unknown) => console.warn('[officeview] chunk not loaded', e)

/** @internal Tests stall or fail the language file through this. */
export const textLoader = { load: () => import('./load') }

/** How long a reader waits for a language before the interface goes on in English. */
const WAIT_MS = 3000

/**
 * Loads a language. `done` gets nothing after 3 seconds or on failure (go on in English), and the language when it
 * arrives, even after that.
 */
export function requestText(locale: string | undefined, done: (x?: Loaded) => void): void {
  const late = setTimeout(done, WAIT_MS)
  void textLoader.load().then((m) => m.load(locale)).catch(warnChunk).then((x) => { clearTimeout(late); done(x || undefined) })
}

/** The text for a viewer: undefined until its first language is ready; a change keeps the current text until then. */
export function useTextSource(locale?: string, over?: Partial<ViewerMessages>): TextSource | undefined {
  const [s, set] = useState<TextSource | undefined>(locale ? undefined : EN)
  useEffect(() => {
    let live = true
    if (locale) requestText(locale, (x) => { if (live) set((now) => x ?? now ?? EN) })
    else set(EN)
    return () => { live = false }
  }, [locale])
  return useMemo(() => s && over ? { ...s, over } : s, [s, over])
}
