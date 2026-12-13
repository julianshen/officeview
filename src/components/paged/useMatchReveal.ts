/**
 * Bring the active search match into view inside the viewer: only when it is
 * out of view, a third of the way down from the top, and never through
 * scrollIntoView, so host ancestors never scroll. Lives with the viewer, not
 * the toolbar, so Find still scrolls with showToolbar={false}.
 */
import { useEffect, type RefObject } from 'react'
import type { SearchMatch } from '../../core/search'
import type { Transform } from '../../core/zoom'
import { contentYAt, pageOffsets } from '../scrollPan'
import { PAGE_PADDING_PX } from './metrics'
import type { PagedLayout } from './usePageTracking'

export function useMatchReveal(
  container: RefObject<HTMLElement | null>,
  layout: PagedLayout,
  transform: Transform,
  match: SearchMatch | undefined,
  reveal: (contentY: number) => void,
  request = 0,
): void {
  useEffect(() => {
    const el = container.current
    const spec = match && layout.specs[match.pageIndex]
    if (!el || !match || !spec) return
    const o = pageOffsets(layout.specs, layout.displayWidth, layout.gap)
    const scale = layout.displayWidth / spec.widthPx
    const rect = match.rects[0]
    const y = o.top[match.pageIndex] + (rect ? rect.y * scale : 0)
    const s = { scrollTop: el.scrollTop, panY: transform.panY, zoom: transform.zoom, padding: PAGE_PADDING_PX }
    const top = contentYAt(0, s)
    const bottom = contentYAt(el.clientHeight, s)
    if (y >= top && y + (rect ? rect.height * scale : 0) <= bottom) return
    reveal(Math.max(o.top[match.pageIndex], y - (bottom - top) / 3))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [match, request])
}
