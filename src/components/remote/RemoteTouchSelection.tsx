/**
 * Text selection by touch in a streamed document (RemoteDocView), as in the paged viewer (paged/TouchSelection.tsx):
 *
 * - Press and hold to start a selection under the finger; keep the finger down and drag to grow it.
 * - A finished selection has a handle at each end. Dragging a handle moves that end.
 * - While the finger moves an end, a loupe above it shows the page under the finger.
 * - A menu stands by the selection: Copy and Select all. A tap elsewhere clears the selection.
 *
 * The server owns the text, so a hold selects a short span around the finger (it cannot know the word), and every
 * change of the selection is a request whose rects come back a moment later: the handles follow the answers.
 * There is no Find or Share in this menu: both need the selected text, which the client only gets by a copy.
 */
import { useEffect, useLayoutEffect, useRef, useState, type ReactElement, type PointerEvent as ReactPointerEvent, type RefObject } from 'react'
import { createPortal } from 'react-dom'
import { Check, Copy, TextSelect } from 'lucide-react'
import { controls } from '../../i18n/en/controls'
import { useText } from '../../i18n/react'
import { Icon } from '../Icon'
import { insetFocusRing } from '../ui/kit'
import { HANDLE_TARGET_PX, LONG_PRESS_MS, LOUPE, MENU_HEIGHT, PRESS_SLOP_PX, edgeScroll, loupePlace, loupeZoom, menuPlace } from '../touchGeometry'
import type { RemoteTouch } from './RemoteText'
import { fixedPoint, selectionEnds, wordAt, wordsTo, type End } from './remoteTouch'

type Side = 'start' | 'end'
interface Place { left: number; top: number; height: number }
const KNOB = 14
const QUIET = ['-webkit-touch-callout', '-webkit-user-select', 'user-select']
const COPIED_MS = 1600
const uiTarget = (target: EventTarget | null): boolean => target instanceof Element && !!target.closest('[data-officeview-ui], [data-ov-remote-chrome], button, input')

export function RemoteTouchSelection({ scroller, units, touch, zoom = 1 }: {
  scroller: RefObject<HTMLElement | null>
  units: ReadonlyArray<{ w: number; h: number }>
  touch: RemoteTouch
  /** The view's zoom: a change moves every handle. */
  zoom?: number
}): ReactElement | null {
  const c = useText(controls)
  const [touchMode, setTouchMode] = useState(false)
  const [places, setPlaces] = useState<{ start: Place; end: Place }>()
  const [view, setView] = useState({ top: 0, left: 0, height: 0 })
  const [menuWidth, setMenuWidth] = useState(0)
  const [dragging, setDragging] = useState(false)
  const [copied, setCopied] = useState(false)
  /** The finger's caret on screen while an end moves (client px), for the loupe. */
  const [loupe, setLoupe] = useState<{ x: number; top: number; bottom: number; unit: number }>()
  const menuRef = useRef<HTMLDivElement | null>(null)
  const loupeRef = useRef<HTMLCanvasElement | null>(null)
  const now = useRef({ touch, units })
  now.current = { touch, units }

  const wrapOf = (unit: number): HTMLElement | null => scroller.current?.querySelector<HTMLElement>(`[data-unit-wrap="${unit}"]`) ?? null
  /** An end of the selection on screen (client px). */
  const onScreen = (e: End): { x: number; top: number; bottom: number } | undefined => {
    const wrap = wrapOf(e.unit), u = now.current.units[e.unit]
    if (!wrap || !u) return undefined
    const r = wrap.getBoundingClientRect(), sx = r.width / u.w, sy = r.height / u.h
    return { x: r.left + e.x * sx, top: r.top + e.top * sy, bottom: r.top + e.bottom * sy }
  }

  // ---- the drag in progress: a held press or a handle ----
  const drag = useRef<{ last: { x: number; y: number }; to(x: number, y: number): void } | null>(null)
  const frame = useRef(0)
  const stopScroll = () => { if (frame.current) cancelAnimationFrame(frame.current); frame.current = 0 }
  const edgeLoop = () => {
    frame.current = 0
    const el = scroller.current, d = drag.current
    if (!el || !d) return
    const r = el.getBoundingClientRect(), by = edgeScroll(d.last.y, r.top, r.bottom), was = el.scrollTop
    if (by) { el.scrollTop = was + by; if (el.scrollTop !== was) d.to(d.last.x, d.last.y) }
    frame.current = requestAnimationFrame(edgeLoop)
  }
  const beginDrag = (x: number, y: number, to: (x: number, y: number) => void) => {
    drag.current = { last: { x, y }, to }
    setDragging(true)
    stopScroll()
    frame.current = requestAnimationFrame(edgeLoop)
  }
  const moveDrag = (x: number, y: number) => { const d = drag.current; if (d) { d.last = { x, y }; d.to(x, y) } }
  const endDrag = () => { drag.current = null; stopScroll(); setDragging(false); setLoupe(undefined) }
  useEffect(() => () => { drag.current = null; stopScroll() }, [])
  /** The loupe's caret for a finger at a client point over `unit`: a line's height around it. */
  const loupeAtPoint = (x: number, y: number, unit: number) => setLoupe({ x, top: y - 10, bottom: y + 10, unit })

  // ---- press and hold ----
  useEffect(() => {
    const el = scroller.current
    if (!el) return
    const touches = new Set<number>()
    let press: { id: number; x: number; y: number; unit: number; timer: ReturnType<typeof setTimeout> | undefined; moved: boolean; held: boolean } | null = null
    let touching = false
    const cancel = () => { if (press) { clearTimeout(press.timer); if (press.held) endDrag(); press = null } }
    const hold = (mine: NonNullable<typeof press>) => {
      if (press !== mine || mine.moved) return
      const { touch } = now.current
      const held = touch.pointIn(mine.unit, mine.x, mine.y)
      mine.held = true
      touch.select(wordAt(held))
      loupeAtPoint(mine.x, mine.y, mine.unit)
      let unit = mine.unit
      beginDrag(mine.x, mine.y, (x, y) => {
        unit = now.current.touch.unitAt(x, y, unit)
        now.current.touch.select(wordsTo(held, now.current.touch.pointIn(unit, x, y)))
        loupeAtPoint(x, y, unit)
      })
    }
    const down = (e: PointerEvent) => {
      touching = e.pointerType === 'touch'
      setTouchMode(touching)
      if (!touching) return
      for (const name of QUIET) el.style.setProperty(name, 'none')
      touches.add(e.pointerId)
      if (uiTarget(e.target)) return
      if (touches.size > 1) { if (press && !press.held) cancel(); return }
      const wrap = e.target instanceof Element ? e.target.closest('[data-unit-wrap]') : null
      const mine = { id: e.pointerId, x: e.clientX, y: e.clientY, unit: wrap ? Number(wrap.getAttribute('data-unit-wrap')) : -1, moved: false, held: false, timer: undefined as ReturnType<typeof setTimeout> | undefined }
      // A hold beside the pages selects nothing; a tap there still clears.
      if (mine.unit >= 0) mine.timer = setTimeout(() => hold(mine), LONG_PRESS_MS)
      press = mine
    }
    const move = (e: PointerEvent) => {
      if (!press || e.pointerId !== press.id) return
      if (press.held) { e.stopPropagation(); moveDrag(e.clientX, e.clientY) }
      else if (Math.hypot(e.clientX - press.x, e.clientY - press.y) > PRESS_SLOP_PX) { press.moved = true; clearTimeout(press.timer) }
    }
    const up = (e: PointerEvent) => {
      touches.delete(e.pointerId)
      if (!press || e.pointerId !== press.id) return
      const { held, moved } = press
      cancel()
      if (!held && !moved && e.type === 'pointerup' && now.current.touch.selected()) now.current.touch.clear()
    }
    const touchMove = (e: TouchEvent) => { if (drag.current && e.cancelable) e.preventDefault() }
    const menu = (e: Event) => { if (touching) e.preventDefault() }
    // A tap outside the viewer puts the selection away too.
    const root = el.parentElement ?? el
    let outside: { id: number; x: number; y: number } | null = null
    const outsideDown = (e: PointerEvent) => {
      outside = e.pointerType === 'touch' && e.target instanceof Node && !root.contains(e.target) ? { id: e.pointerId, x: e.clientX, y: e.clientY } : null
    }
    const outsideUp = (e: PointerEvent) => {
      const was = outside
      if (!was || e.pointerId !== was.id) return
      outside = null
      if (e.type === 'pointerup' && Math.hypot(e.clientX - was.x, e.clientY - was.y) <= PRESS_SLOP_PX && now.current.touch.selected()) now.current.touch.clear()
    }
    const doc = el.ownerDocument
    doc.addEventListener('pointerdown', outsideDown, true)
    doc.addEventListener('pointerup', outsideUp, true)
    doc.addEventListener('pointercancel', outsideUp, true)
    el.addEventListener('pointerdown', down)
    el.addEventListener('pointermove', move)
    el.addEventListener('pointerup', up)
    el.addEventListener('pointercancel', up)
    el.addEventListener('touchmove', touchMove, { passive: false })
    el.addEventListener('contextmenu', menu)
    return () => {
      cancel()
      doc.removeEventListener('pointerdown', outsideDown, true)
      doc.removeEventListener('pointerup', outsideUp, true)
      doc.removeEventListener('pointercancel', outsideUp, true)
      el.removeEventListener('pointerdown', down)
      el.removeEventListener('pointermove', move)
      el.removeEventListener('pointerup', up)
      el.removeEventListener('pointercancel', up)
      el.removeEventListener('touchmove', touchMove)
      el.removeEventListener('contextmenu', menu)
      for (const name of QUIET) el.style.removeProperty(name)
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [scroller])

  // ---- handles ----
  const ends = selectionEnds(touch.rects, touch.range())
  const shown = touchMode && !!ends
  // A selection cleared under the finger ends the drag.
  const none = !touch.rects.length && !touch.selected()
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => { if (none && drag.current) endDrag() }, [none])
  const key = ends ? `${ends.start.unit}:${ends.start.x}:${ends.start.top}-${ends.end.unit}:${ends.end.x}:${ends.end.bottom}` : ''
  useLayoutEffect(() => {
    const el = scroller.current
    if (!shown || !el || !ends) { setPlaces(undefined); return }
    const measure = () => {
      const box = el.getBoundingClientRect()
      const place = (e: End): Place | undefined => {
        const at = onScreen(e)
        return at && { left: at.x - box.left - el.clientLeft + el.scrollLeft, top: at.top - box.top - el.clientTop + el.scrollTop, height: at.bottom - at.top }
      }
      const start = place(ends.start), end = place(ends.end)
      const next = start && end ? { start, end } : undefined
      setPlaces((was) => JSON.stringify(was) === JSON.stringify(next) ? was : next)
      setView((was) => was.top === el.scrollTop && was.left === el.scrollLeft && was.height === el.clientHeight ? was : { top: el.scrollTop, left: el.scrollLeft, height: el.clientHeight })
    }
    measure()
    let raf = 0
    const later = () => { if (!raf) raf = requestAnimationFrame(() => { raf = 0; measure() }) }
    el.addEventListener('scroll', later, { passive: true })
    const ro = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(later)
    ro?.observe(el)
    return () => { if (raf) cancelAnimationFrame(raf); el.removeEventListener('scroll', later); ro?.disconnect() }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shown, key, zoom, units])
  useLayoutEffect(() => {
    const width = menuRef.current?.offsetWidth ?? 0
    if (width !== menuWidth) setMenuWidth(width)
  })

  const handleDown = (pressed: Side) => (e: ReactPointerEvent<HTMLDivElement>) => {
    const live = selectionEnds(now.current.touch.rects, now.current.touch.range())
    if (!live || e.pointerType !== 'touch') return
    e.preventDefault()
    e.stopPropagation()
    try { e.currentTarget.setPointerCapture?.(e.pointerId) } catch { /* capture is an optimization */ }
    // Overlapping handles of a short selection: the finger takes the one whose knob it is nearer.
    const away = (which: Side): number => {
      const s = onScreen(live[which])
      return s ? Math.hypot(e.clientX - s.x, e.clientY - (s.bottom + KNOB / 2)) : Infinity
    }
    const other: Side = pressed === 'start' ? 'end' : 'start'
    const side: Side = away(other) < away(pressed) ? other : pressed
    const fixed = fixedPoint(live, side), at = onScreen(live[side])
    // The finger holds the knob under the line: the caret stays on the line, that far from the finger.
    const grab = at ? { x: e.clientX - at.x, y: e.clientY - (at.top + at.bottom) / 2 } : { x: 0, y: 0 }
    let unit = live[side].unit
    loupeAtPoint(e.clientX - grab.x, e.clientY - grab.y, unit)
    beginDrag(e.clientX, e.clientY, (x, y) => {
      const px = x - grab.x, py = y - grab.y
      unit = now.current.touch.unitAt(px, py, unit)
      now.current.touch.select({ anchor: fixed, focus: now.current.touch.pointIn(unit, px, py) })
      loupeAtPoint(px, py, unit)
    })
  }
  const handleMove = (e: ReactPointerEvent<HTMLDivElement>) => { if (drag.current) { e.stopPropagation(); moveDrag(e.clientX, e.clientY) } }
  const handleUp = (e: ReactPointerEvent<HTMLDivElement>) => { if (drag.current) { e.stopPropagation(); endDrag() } }

  // ---- loupe ----
  const el = scroller.current, layer = el?.parentElement ?? null
  const loupeAt = loupe && layer ? (() => {
    // In the window's own coordinates (the loupe is `fixed`): the host decides what the view is positioned
    // against, and the part of the view on screen is what the loupe must stay inside.
    const l = layer.getBoundingClientRect()
    const left = Math.max(0, l.left), top = Math.max(0, l.top)
    const at = loupePlace({ x: loupe.x - left, top: loupe.top - top, bottom: loupe.bottom - top }, { width: Math.min(window.innerWidth, l.right) - left, height: Math.min(window.innerHeight, l.bottom) - top })
    return { left: left + at.left, top: top + at.top }
  })() : undefined
  useEffect(() => {
    const canvas = loupeRef.current
    if (!canvas || !loupe || !loupeAt) return
    const id = requestAnimationFrame(() => {
      const source = scroller.current?.querySelector<HTMLCanvasElement>(`canvas[data-unit="${loupe.unit}"]`), ctx = canvas.getContext('2d')
      if (!source || !ctx) return
      const rect = source.getBoundingClientRect()
      if (!rect.width || !source.width) return
      const dpr = Math.min(window.devicePixelRatio || 1, 3)
      const w = Math.round(LOUPE.width * dpr), h = Math.round(LOUPE.height * dpr)
      if (canvas.width !== w || canvas.height !== h) { canvas.width = w; canvas.height = h }
      const backing = source.width / rect.width
      const natural = now.current.units[loupe.unit]?.w ?? rect.width
      const zoomBy = loupeZoom(rect.width / natural)
      const sw = LOUPE.width / zoomBy, sh = LOUPE.height / zoomBy
      const cx = loupe.x - rect.left, cy = (loupe.top + loupe.bottom) / 2 - rect.top
      ctx.clearRect(0, 0, w, h)
      const x0 = Math.max(0, cx - sw / 2), y0 = Math.max(0, cy - sh / 2)
      const x1 = Math.min(rect.width, cx + sw / 2), y1 = Math.min(rect.height, cy + sh / 2)
      if (x1 <= x0 || y1 <= y0) return
      ctx.imageSmoothingQuality = 'high'
      ctx.drawImage(source, x0 * backing, y0 * backing, (x1 - x0) * backing, (y1 - y0) * backing,
        (x0 - (cx - sw / 2)) * zoomBy * dpr, (y0 - (cy - sh / 2)) * zoomBy * dpr, (x1 - x0) * zoomBy * dpr, (y1 - y0) * zoomBy * dpr)
    })
    return () => cancelAnimationFrame(id)
  })

  const copy = () => {
    void now.current.touch.copy().then((done) => {
      if (!done) return
      setCopied(true)
      setTimeout(() => setCopied(false), COPIED_MS)
    })
  }

  if (!el || !layer) return null
  const handle = (side: Side, at: Place): ReactElement => (
    <div key={side} data-officeview-ui="selection-handle" data-ov-remote-chrome="" data-side={side} aria-hidden="true"
      onPointerDown={handleDown(side)} onPointerMove={handleMove} onPointerUp={handleUp} onPointerCancel={handleUp}
      style={{ position: 'absolute', zIndex: 3, touchAction: 'none', left: at.left - HANDLE_TARGET_PX / 2, top: at.top + at.height + KNOB / 2 - HANDLE_TARGET_PX / 2, width: HANDLE_TARGET_PX, height: HANDLE_TARGET_PX }}>
      <span style={{ position: 'absolute', left: HANDLE_TARGET_PX / 2 - 1, bottom: HANDLE_TARGET_PX / 2, width: 2, height: at.height + KNOB / 2, background: 'var(--ov-color-accent)', borderRadius: 1 }} />
      <span style={{ position: 'absolute', left: (HANDLE_TARGET_PX - KNOB) / 2, top: (HANDLE_TARGET_PX - KNOB) / 2, width: KNOB, height: KNOB, borderRadius: '50%', background: 'var(--ov-color-accent)', boxShadow: '0 0 0 2px var(--ov-color-surface)' }} />
    </div>
  )
  const item = `ov:flex ov:items-center ov:gap-1.5 ov:shrink-0 ov:min-w-11 ov:border-0 ov:bg-transparent ov:text-on-dock ov:text-sm ov:px-3 ov:cursor-pointer ${insetFocusRing}`
  const menu = places && !dragging ? (() => {
    const at = menuPlace(
      // Across, the menu is placed in the part of a zoomed page that is in view.
      { start: { left: places.start.left - view.left, top: places.start.top }, end: { left: places.end.left - view.left, bottom: places.end.top + places.end.height } },
      { top: view.top, height: view.height || el.clientHeight, width: el.clientWidth }, Math.min(menuWidth, el.clientWidth - 8))
    return (
      <div ref={menuRef} role="toolbar" aria-label={c('controls.selectionMenu')} data-officeview-ui="selection-menu" data-ov-remote-chrome=""
        className="ov:absolute ov:z-3 ov:flex ov:items-stretch ov:whitespace-nowrap ov:overflow-x-auto ov:rounded-control ov:bg-dock ov:shadow-popover"
        style={{ height: MENU_HEIGHT, left: at.left + view.left, top: at.top, maxWidth: el.clientWidth - 8, visibility: menuWidth ? undefined : 'hidden' }}>
        <button type="button" data-officeview-ui="selection-copy" data-state={copied ? 'copied' : 'idle'} onClick={copy} className={item}>
          <Icon icon={copied ? Check : Copy} name={copied ? 'check' : 'copy'} />{copied ? c('controls.copied') : c('controls.copy')}
        </button>
        <button type="button" data-officeview-ui="selection-select-all" onClick={() => now.current.touch.select({ all: true })} className={item}>
          <Icon icon={TextSelect} name="text-select" />{c('controls.selectAll')}
        </button>
      </div>
    )
  })() : null
  return <>
    {places && createPortal(<>{handle('start', places.start)}{handle('end', places.end)}{menu}</>, el)}
    {loupeAt && createPortal(
      <canvas ref={loupeRef} data-officeview-ui="selection-loupe" data-ov-remote-chrome="" aria-hidden="true"
        style={{ position: 'fixed', zIndex: 20, pointerEvents: 'none', left: loupeAt.left, top: loupeAt.top, width: LOUPE.width, height: LOUPE.height, boxSizing: 'border-box', borderRadius: LOUPE.height / 2, border: '1px solid var(--ov-color-border)', background: 'var(--ov-color-surface)', boxShadow: 'var(--ov-shadow-popover)' }} />,
      layer)}
  </>
}
