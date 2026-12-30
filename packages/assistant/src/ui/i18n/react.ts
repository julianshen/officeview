import { createContext, useContext, useEffect, useMemo, useState } from 'react'
import { useClientLayoutEffect } from '../styles'
import { EN, loadLanguage, say, sayEnglish, warnOnce } from './load'
import type { AssistantMessages, Source, T } from './types'

/** The text of the assistant and the language it is in. */
export interface Words {
  readonly t: T
  /** The language, for `data-ov-locale` and `lang`. Absent while it loads and when none is set. */
  readonly tag?: string
}

export const WordsContext = createContext<Words>({ t: sayEnglish })
export const useWords = (): Words => useContext(WordsContext)

/** @internal Tests stall or fail the language file through this. */
export const language = { load: loadLanguage }

/** How long the text stays blank for a first language that does not arrive, as in the viewer. */
export const LANGUAGE_WAIT_MS = 3000

/** Calls `read` with the viewer's language now and at each change: undefined for a viewer without one, null while there is no viewer. */
export type Follow = (read: (tag: string | undefined | null) => void) => (() => void) | undefined

/**
 * The assistant's text in `locale`, else in the language `follow` reports: that of the viewer beside it. Blank, not
 * English, until a language known from the start has loaded; a later change keeps the current text until the new one is
 * ready. A language that fails, or takes longer than LANGUAGE_WAIT_MS, leaves English.
 */
export function useAssistantWords(locale: string | undefined, over: Partial<AssistantMessages> | undefined, follow: Follow): Words {
  const [source, setSource] = useState<Source | undefined>(locale ? undefined : EN)
  const [inherited, setInherited] = useState<string | undefined>(undefined)
  useClientLayoutEffect(() => {
    if (locale) return undefined
    let first = true
    const stop = follow((tag) => {
      const early = first
      first = false
      // A viewer that is being replaced leaves the text as it is.
      if (tag === null) {
        if (early) setSource((now) => now ?? EN)
        return
      }
      // Before the first paint the text goes blank, so a reader does not see English turn into the viewer's language.
      if (!tag) setSource(EN)
      else if (early) setSource((now) => (now === EN ? undefined : now))
      setInherited(tag)
    })
    return () => {
      stop?.()
      setInherited(undefined)
    }
  }, [locale, follow])

  const wanted = locale || inherited
  useEffect(() => {
    if (!wanted) return undefined
    let live = true
    void language.load(wanted).then((loaded) => {
      if (live) setSource((now) => loaded ?? now ?? EN)
    })
    return () => {
      live = false
    }
  }, [wanted])
  const waiting = source === undefined
  useEffect(() => {
    if (!waiting) return undefined
    const late = setTimeout(() => {
      warnOnce('[officeview] the language of the assistant is late; it uses American English until then')
      setSource((now) => now ?? EN)
    }, LANGUAGE_WAIT_MS)
    return () => clearTimeout(late)
  }, [waiting])
  return useMemo(() => ({ t: say(source, over), tag: source?.tag }), [source, over])
}
