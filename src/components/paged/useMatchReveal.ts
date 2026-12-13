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

/** Whether the whole of the match's first rect is inside the viewer's viewport. */
export function matchInView(el: HTMLElement, layout: PagedLayout, transform: Transform, match: SearchMatch): boolean {
  const spec = layout.specs[match.pageIndex]
  if (!spec) return false
  const { y, height } = matchSpan(layout, match)
  const s = { scrollTop: el.scrollTop, panY: transform.panY, zoom: transform.zoom, padding: PAGE_PADDING_PX }
  return y >= contentYAt(0, s) && y + height <= contentYAt(el.clientHeight, s)
}

function matchSpan(layout: PagedLayout, match: SearchMatch): { top: number; y: number; height: number } {
  const o = pageOffsets(layout.specs, layout.displayWidth, layout.gap)
  const scale = layout.displayWidth / layout.specs[match.pageIndex].widthPx
  const rect = match.rects[0]
  const top = o.top[match.pageIndex]
  return { top, y: top + (rect ? rect.y * scale : 0), height: rect ? rect.height * scale : 0 }
}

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
    if (!el || !match || !layout.specs[match.pageIndex] || matchInView(el, layout, transform, match)) return
    const { top, y } = matchSpan(layout, match)
    const s = { scrollTop: el.scrollTop, panY: transform.panY, zoom: transform.zoom, padding: PAGE_PADDING_PX }
    reveal(Math.max(top, y - (contentYAt(el.clientHeight, s) - contentYAt(0, s)) / 3))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [match, request])
}
