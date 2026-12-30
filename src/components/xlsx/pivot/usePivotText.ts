import { useContext, useMemo } from 'react'
import { TextContext } from '../../../i18n/react'
import { pivotWordsIn, type PivotText } from './pivotWords'

/** Text for the pivot controls, from the viewer's language. */
export function usePivotText(): PivotText {
  const source = useContext(TextContext)
  return useMemo(() => pivotWordsIn(source), [source])
}
