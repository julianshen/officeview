import { useContext, useMemo } from 'react'
import { TextContext } from './react'
import { say } from './say'
import type { Area, T } from './types'

/** Text for an on-demand view. The function stays the same until the text changes, so it can be an effect's dependency. */
export function useText<A extends Area>(area: A): T<A> {
  const source = useContext(TextContext)
  return useMemo(() => say(source, area), [source, area])
}
