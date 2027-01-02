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
function viewBox(el: HTMLElement, transform: Transform, inset = 0) {
  // What an on-screen keyboard covers at the bottom is not in view, unless it leaves too little to show a line in.
  const height = el.clientHeight - inset >= 48 ? el.clientHeight - inset : el.clientHeight
  const v = { scrollTop: el.scrollTop, panY: transform.panY, zoom: transform.zoom, padding: PAGE_PADDING_PX }
  const h = { scrollTop: el.scrollLeft, panY: transform.panX, zoom: transform.zoom, padding: PAGE_PADDING_PX }
  return { top: contentYAt(0, v), bottom: contentYAt(height, v), left: contentYAt(0, h), right: contentYAt(el.clientWidth, h) }
}

/** What lies over the viewport's top right corner (the Find card), in the container's client px. */
export type Cover = { left: number; bottom: number }

/**
 * The top edge the match must clear, in content px: the viewport's, or the cover's bottom edge when the match
 * reaches under the cover's columns and the viewport has room for it below.
 */
function clearTop(el: HTMLElement, transform: Transform, b: ReturnType<typeof viewBox>, m: Span, cover: Cover | null | undefined): number {
  if (!cover) return b.top
  const h = { scrollTop: el.scrollLeft, panY: transform.panX, zoom: transform.zoom, padding: PAGE_PADDING_PX }
  if (m.x + m.width <= contentYAt(cover.left, h)) return b.top
  const under = contentYAt(cover.bottom, { scrollTop: el.scrollTop, panY: transform.panY, zoom: transform.zoom, padding: PAGE_PADDING_PX })
  return under + m.height <= b.bottom ? under : b.top
}

const fitsY = (b: ReturnType<typeof viewBox>, m: Span, top = b.top) => m.y >= top && m.y + m.height <= b.bottom
const fitsX = (b: ReturnType<typeof viewBox>, m: Span) => m.x >= b.left && m.x + m.width <= b.right

/** Whether the whole of the match's first rect is inside the viewer's viewport, and clear of `cover`. */
export function matchInView(el: HTMLElement, layout: PagedLayout, transform: Transform, match: SearchMatch, cover?: Cover | null, inset = 0): boolean {
  if (!layout.specs[match.pageIndex]) return false
  const b = viewBox(el, transform, inset), m = matchSpan(layout, match)
  return fitsY(b, m, clearTop(el, transform, b, m, cover)) && fitsX(b, m)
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
 * An axis already showing the match keeps its position. A match under the Find card counts as out of view.
 */
export function useMatchReveal(
  container: RefObject<HTMLElement | null>,
  layout: PagedLayout,
  transform: Transform,
  match: SearchMatch | undefined,
  reveal: (contentY: number, contentX?: number) => void,
  request = 0,
  /** What covers the viewport's top right corner now; `coverRev` changes when its box does. */
  cover?: () => Cover | null,
  coverRev = 0,
  /** CSS px of the viewport's bottom that an on-screen keyboard covers now; `coverRev` changes when it does. */
  inset?: () => number,
): void {
  useEffect(() => {
    const el = container.current
    if (!el || !match || !layout.specs[match.pageIndex]) return
    const b = viewBox(el, transform, inset?.() ?? 0), m = matchSpan(layout, match)
    const top = clearTop(el, transform, b, m, cover?.())
    const inY = fitsY(b, m, top), inX = fitsX(b, m)
    if (inY && inX) return
    // Under a cover the match goes just below it, which can show the end of the page before; otherwise a third of
    // the way down, never above its own page's top.
    const third = (b.bottom - b.top) / 3
    const y = top > b.top ? m.y - Math.max(third, top - b.top + m.height) : Math.max(m.top, m.y - third)
    reveal(inY ? b.top : y, inX ? undefined : m.x + m.width / 2)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [match, request, coverRev])
}
