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

type Span = { top: number; y: number; height: number; x: number; width: number }

/** The viewport in content px: native scroll and transform pan on each axis map through contentYAt. */
function viewBox(el: HTMLElement, transform: Transform) {
  const v = { scrollTop: el.scrollTop, panY: transform.panY, zoom: transform.zoom, padding: PAGE_PADDING_PX }
  const h = { scrollTop: el.scrollLeft, panY: transform.panX, zoom: transform.zoom, padding: PAGE_PADDING_PX }
  return { top: contentYAt(0, v), bottom: contentYAt(el.clientHeight, v), left: contentYAt(0, h), right: contentYAt(el.clientWidth, h) }
}

const fitsY = (b: ReturnType<typeof viewBox>, m: Span) => m.y >= b.top && m.y + m.height <= b.bottom
const fitsX = (b: ReturnType<typeof viewBox>, m: Span) => m.x >= b.left && m.x + m.width <= b.right

/** Whether the whole of the match's first rect is inside the viewer's viewport. */
export function matchInView(el: HTMLElement, layout: PagedLayout, transform: Transform, match: SearchMatch): boolean {
  if (!layout.specs[match.pageIndex]) return false
  const b = viewBox(el, transform), m = matchSpan(layout, match)
  return fitsY(b, m) && fitsX(b, m)
}

/** Pages stack at content x 0; the rect is in page px. */
function matchSpan(layout: PagedLayout, match: SearchMatch): Span {
  const o = pageOffsets(layout.specs, layout.displayWidth, layout.gap)
  const scale = layout.displayWidth / layout.specs[match.pageIndex].widthPx
  const rect = match.rects[0]
  const top = o.top[match.pageIndex]
  return rect
    ? { top, y: top + rect.y * scale, height: rect.height * scale, x: rect.x * scale, width: rect.width * scale }
    : { top, y: top, height: 0, x: 0, width: 0 }
}

/**
 * `reveal(y, x)` puts content y at the viewport top and, given x, centres content x across while zoomed.
 * An axis already showing the match keeps its position.
 */
export function useMatchReveal(
  container: RefObject<HTMLElement | null>,
  layout: PagedLayout,
  transform: Transform,
  match: SearchMatch | undefined,
  reveal: (contentY: number, contentX?: number) => void,
  request = 0,
): void {
  useEffect(() => {
    const el = container.current
    if (!el || !match || !layout.specs[match.pageIndex]) return
    const b = viewBox(el, transform), m = matchSpan(layout, match)
    const inY = fitsY(b, m), inX = fitsX(b, m)
    if (inY && inX) return
    reveal(inY ? b.top : Math.max(m.top, m.y - (b.bottom - b.top) / 3), inX ? undefined : m.x + m.width / 2)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [match, request])
}
