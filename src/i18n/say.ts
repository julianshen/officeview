import { drawnWords } from '../drawing/drawnText'
import { fmt } from './fmt'
import type { Area, Message, T, TextSource } from './types'

/** English, with no language set by the host. */
export const EN: TextSource = { table: {}, f: fmt('en-US'), drawn: (over) => over && drawnWords(EN, over) }

/**
 * Text from an area: the host's own messages first, then the loaded language, then the area's English.
 * Without a source the language is still loading, and every text is blank.
 */
export function say<A extends Area>(s: TextSource | undefined, area: A): T<A> {
  return (key, ...args) => {
    if (!s) return ''
    const at = key as string
    const m = (s.over as Area | undefined)?.[at] ?? (s.table as Area)[at] ?? (area[at] as Message)
    return typeof m === 'string' ? m : m(args[0] as never, s.f)
  }
}
