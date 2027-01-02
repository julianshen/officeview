/**
 * Zoom for a streamed document (RemoteDocView): a pinch with two fingers, or Ctrl/Cmd and the wheel (a trackpad
 * pinch). Zoom 1 is the view as it opens, each unit at its own width or the view's, whichever is less; above 1 the
 * units grow and the view scrolls both ways. The point under the fingers stays under them.
 *
 * The pages are the server's pictures. While the fingers move, the picture already here is stretched; once they rest,
 * the units in view are asked for again at the scale bucket that suits the new size (`sharpBucket`), and a unit that
 * left the view goes back to the size it first had (`SHARP_KEPT`), so memory follows the view, not the reading.
 */
import { useEffect, useLayoutEffect, useRef, useState, type CSSProperties, type RefObject } from 'react'
import { bucketFor } from '../../stream/remote/remote-doc'

export const MAX_REMOTE_ZOOM = 5
/** A canvas larger than this is refused by some phones: the sharpest bucket asked for stays under it. */
export const MAX_CANVAS_PX = 16_000_000
/** How many units keep a picture sharper than the first one. */
export const SHARP_KEPT = 4
/** The fingers have rested this long: ask for sharper pictures. */
export const SETTLE_MS = 220

export const clampRemoteZoom = (z: number): number => (Number.isFinite(z) ? Math.min(MAX_REMOTE_ZOOM, Math.max(1, z)) : 1)

/**
 * The scale bucket for a unit shown `shown` times its page size: the smallest that covers it on this screen, never
 * under the one the view opens with, and never one whose picture passes `maxPx` (the opening one excepted).
 */
export function sharpBucket(shown: number, dpr: number, buckets: readonly number[], unit: { w: number; h: number }, maxPx = MAX_CANVAS_PX): number {
  const base = bucketFor(1, dpr, buckets)
  const fits = buckets.filter((b) => b >= base && (b === base || unit.w * b * unit.h * b <= maxPx))
  return bucketFor(Math.max(1, shown), dpr, fits.length ? fits : [base])
}

interface Anchor { unit: number; fx: number; fy: number; x: number; y: number }
export interface RemoteZoom {
  zoom: number
  /** The style of a unit's box and of its canvas at this zoom (undefined at zoom 1: the view's own sizing). */
  unitWidth(u: { w: number }): number | undefined
  /** The style of the column of units. */
  column: CSSProperties | undefined
}

/**
 * The zoom of one view. `onSettle` is called once the zoom has rested (and on its way back to 1), to repaint.
 */
export function useRemoteZoom(scroller: RefObject<HTMLElement | null>, key: unknown, gap: number, onSettle: () => void): RemoteZoom {
  const [view, setView] = useState({ zoom: 1, rev: 0, key })
  const [avail, setAvail] = useState<number>()
  // A new document opens at zoom 1.
  const zoom = view.key === key ? view.zoom : 1
  const at = useRef({ zoom, anchor: undefined as Anchor | undefined, settle: onSettle })
  at.current.zoom = zoom
  at.current.settle = onSettle

  useLayoutEffect(() => {
    const el = scroller.current
    if (!el) return
    const measure = () => setAvail(el.clientWidth ? Math.max(1, el.clientWidth - 2 * gap) : undefined)
    measure()
    if (typeof ResizeObserver === 'undefined') return
    const ro = new ResizeObserver(measure)
    ro.observe(el)
    return () => ro.disconnect()
  }, [scroller, gap])

  // After the units have their new size: the anchored point goes back under the fingers.
  useLayoutEffect(() => {
    const el = scroller.current, a = at.current.anchor
    if (!el || !a) return
    const r = el.querySelector(`[data-unit-wrap="${a.unit}"]`)?.getBoundingClientRect()
    if (!r) return
    el.scrollLeft += r.left + a.fx * r.width - a.x
    el.scrollTop += r.top + a.fy * r.height - a.y
  }, [scroller, view])

  useEffect(() => {
    const el = scroller.current
    if (!el) return
    let frame = 0, timer: ReturnType<typeof setTimeout> | undefined
    let next: number | undefined
    const settle = () => { clearTimeout(timer); timer = setTimeout(() => at.current.settle(), SETTLE_MS) }
    const flush = () => {
      frame = 0
      if (next === undefined) return
      const z = next
      next = undefined
      setView((was) => ({ zoom: z, rev: was.rev + 1, key }))
    }
    const apply = (z: number) => {
      next = clampRemoteZoom(z)
      if (!frame) frame = requestAnimationFrame(flush)
      settle()
    }
    /** The point of the document under a client point: a unit and where in it, as fractions of its box. */
    const anchorAt = (x: number, y: number): Anchor | undefined => {
      const wraps = [...el.querySelectorAll<HTMLElement>('[data-unit-wrap]')]
      let best: { unit: number; r: DOMRect; far: number } | undefined
      for (const w of wraps) {
        const r = w.getBoundingClientRect(), far = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0
        if (!best || far < best.far) best = { unit: Number(w.dataset.unitWrap), r, far }
        if (!far) break
      }
      if (!best || !best.r.width || !best.r.height) return undefined
      return { unit: best.unit, fx: (x - best.r.left) / best.r.width, fy: (y - best.r.top) / best.r.height, x, y }
    }

    // ---- two fingers ----
    let pinch: { span: number; zoom: number } | undefined
    const two = (e: TouchEvent) => {
      const a = e.touches[0]!, b = e.touches[1]!
      return { span: Math.hypot(a.clientX - b.clientX, a.clientY - b.clientY), x: (a.clientX + b.clientX) / 2, y: (a.clientY + b.clientY) / 2 }
    }
    const start = (e: TouchEvent) => {
      if (e.touches.length !== 2) { pinch = undefined; return }
      const t = two(e)
      if (!t.span) return
      pinch = { span: t.span, zoom: next ?? at.current.zoom }
      at.current.anchor = anchorAt(t.x, t.y)
    }
    const move = (e: TouchEvent) => {
      if (!pinch || e.touches.length !== 2) return
      // Ours: not the browser's page zoom, and not a scroll under the fingers.
      if (e.cancelable) e.preventDefault()
      const t = two(e), a = at.current.anchor
      if (a) { a.x = t.x; a.y = t.y }
      apply(pinch.zoom * (t.span / pinch.span))
    }
    const end = (e: TouchEvent) => { if (e.touches.length < 2) pinch = undefined }
    // Safari's own pinch events: the page is not zoomed under the view.
    const gesture = (e: Event) => { if (e.cancelable) e.preventDefault() }

    // ---- Ctrl/Cmd and the wheel (a trackpad pinch arrives so) ----
    const wheel = (e: WheelEvent) => {
      if (!e.ctrlKey && !e.metaKey) return
      e.preventDefault()
      at.current.anchor = anchorAt(e.clientX, e.clientY)
      apply((next ?? at.current.zoom) * Math.exp(-e.deltaY * (e.deltaMode === 1 ? 0.05 : 0.01)))
    }
    el.addEventListener('touchstart', start, { passive: true })
    el.addEventListener('touchmove', move, { passive: false })
    el.addEventListener('touchend', end)
    el.addEventListener('touchcancel', end)
    el.addEventListener('gesturestart', gesture)
    el.addEventListener('gesturechange', gesture)
    el.addEventListener('wheel', wheel, { passive: false })
    return () => {
      if (frame) cancelAnimationFrame(frame)
      clearTimeout(timer)
      el.removeEventListener('touchstart', start)
      el.removeEventListener('touchmove', move)
      el.removeEventListener('touchend', end)
      el.removeEventListener('touchcancel', end)
      el.removeEventListener('gesturestart', gesture)
      el.removeEventListener('gesturechange', gesture)
      el.removeEventListener('wheel', wheel)
    }
  }, [scroller, key])

  const zoomed = zoom > 1
  return {
    zoom,
    unitWidth: (u) => (zoomed ? Math.min(u.w, avail ?? u.w) * zoom : undefined),
    // As wide as its widest unit, so the view scrolls to both of its sides.
    column: zoomed ? { width: 'max-content', minWidth: '100%', boxSizing: 'border-box' } : undefined,
  }
}

/** Puts a canvas back to `width` px across, keeping its picture (a unit that left the view gives its memory back). */
export function shrinkCanvas(canvas: HTMLCanvasElement, width: number): void {
  if (!canvas.width || width >= canvas.width) return
  const height = Math.max(1, Math.round(canvas.height * width / canvas.width))
  const copy = canvas.ownerDocument.createElement('canvas')
  copy.width = width; copy.height = height
  const to = copy.getContext('2d')
  if (!to) return
  to.imageSmoothingQuality = 'high'
  to.drawImage(canvas, 0, 0, width, height)
  canvas.width = width; canvas.height = height
  canvas.getContext('2d')?.drawImage(copy, 0, 0)
}
