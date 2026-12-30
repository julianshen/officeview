/**
 * The text of one show. It is taken once, when the show starts, and kept until the show ends: Presenter View is
 * rendered once from its own root, and the menu and the notices are built without React.
 */
import { show } from '../i18n/en/show'
import { EN, say } from '../i18n/say'
import type { Fmt, T, TextSource } from '../i18n/types'

export interface ShowWords {
  t: T<typeof show>
  /** The language, for `lang` on what the show itself says; absent when the host set none. Never above a canvas. */
  tag: string | undefined
  /** Writes the time of day; absent when the host set no language, which leaves it to the browser. */
  f: Fmt | undefined
}

/** Without a source (a language still loading as the show starts) the show is in English. */
export const showWords = (source: TextSource = EN): ShowWords => ({ t: say(source, show), tag: source.tag, f: source.tag ? source.f : undefined })

/** `lang` on an element built without React. */
export const setLang = (el: HTMLElement, tag: string | undefined): void => { if (tag) el.lang = tag }
