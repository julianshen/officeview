/**
 * The document's word count, counted in idle slices after render (spec
 * §6.11). null while counting, and for PPTX and static XLSX, which show no
 * count. One AbortController per document; a new document aborts the old run.
 * With `officeMath`, equations count as drawn (see wordCount.ts).
 */
import { useEffect, useState } from 'react'
import type { DocxDocument } from '../../docx/types'
import type { OfficeDocSource } from '../OfficeDoc'
import { countDocumentWords } from './wordCount'

export function useWordCount(document: OfficeDocSource, officeMath = false): number | null {
  const [state, setState] = useState<{ doc: OfficeDocSource; officeMath: boolean; words: number } | null>(null)
  useEffect(() => {
    if (!('sections' in document)) return
    const controller = new AbortController()
    countDocumentWords(document as DocxDocument, { signal: controller.signal, ...(officeMath ? { officeMath } : {}) })
      .then((words) => setState({ doc: document, officeMath, words }), () => { /* superseded */ })
    return () => controller.abort()
  }, [document, officeMath])
  // a stale count never shows for a replacement document or a flipped flag
  return state && state.doc === document && state.officeMath === officeMath ? state.words : null
}
