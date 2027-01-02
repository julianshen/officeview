/**
 * Text selection by touch in the paged viewer (Word, PowerPoint and paged Excel pages), part of the lazy chrome.
 *
 * - Press and hold a word to select it; keep the finger down and drag to grow the selection.
 * - A finished selection has a handle at each end. Dragging a handle moves that end.
 * - While the finger moves an end, a loupe above it shows the text under the finger, which the finger covers.
 * - A menu stands by the selection: Copy, Select all, Find (this text) and Share. A tap elsewhere clears the selection.
 *
 * The pages scroll natively (`touch-action: pan-y`), and a browser decides that at touchstart. So the hold is
 * timed here, and once it has started a selection the touchmoves are cancelled, which is what keeps the page from
 * scrolling under the finger. Until then every move is the browser's, so scrolling and pinching are unchanged.
 *
 * The handles and the menu are portalled into the scroll container, so they scroll with the pages. The loupe is
 * a canvas, so it lives in the viewer's wrapper: every canvas in the scroll container is a page.
 */
import { useEffect, useLayoutEffect, useRef, useState, type ReactElement, type PointerEvent as ReactPointerEvent, type RefObject } from 'react'
import { createPortal } from 'react-dom'
import { Ban, Check, Copy, Search, Share2, TextSelect } from 'lucide-react'
import type { TextIndex } from '../../core/search'
import { hitTest, isEmptyRange, textForRange, type CaretPos, type SelectionRange } from '../../core/selection'
import type { Transform } from '../../core/zoom'
import { controls } from '../../i18n/en/controls'
import { paged } from '../../i18n/en/paged'
import { useText } from '../../i18n/react'
import type { Paintable } from '../../render/paint'
import { Icon } from '../Icon'
import { insetFocusRing } from '../ui/kit'
import { HANDLE_TARGET_PX, LONG_PRESS_MS, LOUPE, MENU_HEIGHT, PRESS_SLOP_PX, allRange, caretBox, edgeScroll, extendFromWord, findQuery, loupePlace, loupeZoom, menuPlace, moveEnd, wordAt } from './touchSelect'

export interface TouchSelectionProps {
  containerRef: RefObject<HTMLDivElement | null>
  pages: readonly Paintable[]
  selection: SelectionRange | undefined
  select(range: SelectionRange | undefined): void
  /** The text index, built on first use. */
  index(): Promise<TextIndex>
  copy?: { state: 'idle' | 'done' | 'failed'; onCopy(): void }
  /** Searches the document for a text (the menu's Find). Absent when the viewer shows no Find bar. */
  find?(text: string): void
  transform: Transform
  /** The pages' displayed width: a change moves every handle. */
  displayWidth: number
}

type Side = 'start' | 'end'
/** A caret's place in the scroll container's content (CSS px), where the handles are laid out. */
interface Place { left: number; top: number; height: number }
interface Loupe { caret: CaretPos; side: Side }

const KNOB = 14
const QUIET = ['-webkit-touch-callout', '-webkit-user-select', 'user-select']

const uiTarget = (target: EventTarget | null): boolean => target instanceof Element && !!target.closest('[data-officeview-ui], button, input')

export function TouchSelection(p: TouchSelectionProps): ReactElement | null {
  const { containerRef, pages, selection } = p
  const t = useText(paged), c = useText(controls)
  // Handles belong to a selection made by touch: a mouse user keeps the plain highlight.
  const [touchMode, setTouchMode] = useState(false)
  const [index, setIndex] = useState<TextIndex>()
  const [places, setPlaces] = useState<{ start: Place; end: Place; width: number }>()
  // The part of the scrolled content in view, which the menu stays inside.
  const [view, setView] = useState({ top: 0, height: 0 })
  const [menuWidth, setMenuWidth] = useState(0)
  const menuRef = useRef<HTMLDivElement | null>(null)
  const [loupe, setLoupe] = useState<Loupe>()
  const [dragging, setDragging] = useState(false)
  const loupeRef = useRef<HTMLCanvasElement | null>(null)
  // The latest props, for listeners attached once.
  const now = useRef(p)
  now.current = p
  const indexRef = useRef<TextIndex | undefined>(undefined)
  const readIndex = async (): Promise<TextIndex> => {
    const built = await now.current.index()
    if (indexRef.current !== built) { indexRef.current = built; setIndex(built) }
    return built
  }
  // A new document has a new index: drop the old one with its pages.
  useEffect(() => { indexRef.current = undefined; setIndex(undefined) }, [pages])
  // A selection made another way (a double tap) needs the index for its handles too.
  useEffect(() => { if (selection && touchMode && !indexRef.current) void readIndex() }, [selection, touchMode])

  const canvases = (): HTMLCanvasElement[] => Array.from(containerRef.current?.querySelectorAll('canvas') ?? [])
  /** Page px per CSS px of page `i`'s canvas, with the canvas's box. */
  const pageBox = (i: number): { rect: DOMRect; scale: number } | undefined => {
    const canvas = canvases()[i]
    if (!canvas) return undefined
    const rect = canvas.getBoundingClientRect()
    const natural = now.current.pages[i]?.spec.widthPx ?? rect.width
    return { rect, scale: rect.width > 0 ? natural / rect.width : 1 }
  }
  /** The caret nearest a point on screen. `strict`: only on text, which is what tells a held word from a held margin. */
  const caretAt = (built: TextIndex, x: number, y: number, strict: boolean): CaretPos | undefined => {
    const list = canvases()
    let best = -1, bestDistance = Infinity
    list.forEach((canvas, i) => {
      const r = canvas.getBoundingClientRect()
      const distance = Math.max(r.top - y, y - r.bottom, 0)
      if (distance < bestDistance) { best = i; bestDistance = distance }
    })
    const box = best < 0 ? undefined : pageBox(best)
    if (!box) return undefined
    const { rect, scale } = box
    if (strict && (bestDistance > 0 || x < rect.left || x > rect.right)) return undefined
    const clamp = (v: number, max: number) => Math.min(max, Math.max(0, v))
    return hitTest(built, best, clamp(x - rect.left, rect.width) * scale, clamp(y - rect.top, rect.height) * scale, { strict })
  }
  /** A selection end on screen (client px). */
  const caretOnScreen = (built: TextIndex, caret: CaretPos, side: Side): { x: number; top: number; bottom: number; pageIndex: number } | undefined => {
    const at = caretBox(built, caret, side), box = at && pageBox(at.pageIndex)
    if (!at || !box) return undefined
    const { rect, scale } = box
    return { pageIndex: at.pageIndex, x: rect.left + at.x / scale, top: rect.top + at.top / scale, bottom: rect.top + at.bottom / scale }
  }

  // ---- the drag in progress: a held press or a handle ----
  const drag = useRef<{ last: { x: number; y: number }; to(x: number, y: number): void } | null>(null)
  const frame = useRef(0)
  const stopScroll = () => { if (frame.current) cancelAnimationFrame(frame.current); frame.current = 0 }
  /** While the finger rests near the top or bottom edge the pages scroll under it and the selection follows. */
  const edgeLoop = () => {
    frame.current = 0
    const el = containerRef.current, d = drag.current
    if (!el || !d) return
    // Zoomed, the pages pan by transform and the container does not scroll.
    if (now.current.transform.zoom <= 1) {
      const r = el.getBoundingClientRect(), by = edgeScroll(d.last.y, r.top, r.bottom), before = el.scrollTop
      if (by) { el.scrollTop = before + by; if (el.scrollTop !== before) d.to(d.last.x, d.last.y) }
    }
    frame.current = requestAnimationFrame(edgeLoop)
  }
  const beginDrag = (x: number, y: number, to: (x: number, y: number) => void) => {
    drag.current = { last: { x, y }, to }
    setDragging(true)
    stopScroll()
    frame.current = requestAnimationFrame(edgeLoop)
  }
  const moveDrag = (x: number, y: number) => {
    const d = drag.current
    if (!d) return
    d.last = { x, y }
    d.to(x, y)
  }
  const endDrag = () => {
    drag.current = null
    stopScroll()
    setDragging(false)
    setLoupe(undefined)
  }
  useEffect(() => () => { drag.current = null; stopScroll() }, [])
  // A selection cleared under the finger (Escape on a keyboard) ends the drag: its next frame at an edge would
  // otherwise restore the selection, and the handle that would end it is gone.
  const cleared = !selection
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => { if (cleared && drag.current) endDrag() }, [cleared])

  // ---- press and hold ----
  useEffect(() => {
    const el = containerRef.current
    if (!el) return
    // The pages' own element: the viewer sets no selection style on it, so these are ours to set and take back.
    const content = el.firstElementChild instanceof HTMLElement ? el.firstElementChild : null
    const touches = new Set<number>()
    let press: { id: number; x: number; y: number; timer: ReturnType<typeof setTimeout> | undefined; moved: boolean; held: boolean } | null = null
    let touching = false
    const cancel = () => { if (press) { clearTimeout(press.timer); if (press.held) endDrag(); press = null } }
    const hold = async (mine: NonNullable<typeof press>) => {
      const built = await readIndex()
      if (press !== mine || mine.moved) return
      const caret = caretAt(built, mine.x, mine.y, true)
      const word = caret && wordAt(built, caret)
      if (!word) return
      mine.held = true
      now.current.select(word)
      setLoupe({ caret: word.end, side: 'end' })
      beginDrag(mine.x, mine.y, (x, y) => {
        const at = caretAt(built, x, y, false)
        if (!at) return
        const next = extendFromWord(word, at)
        now.current.select(next.range)
        setLoupe({ caret: at, side: next.side })
      })
    }
    const down = (e: PointerEvent) => {
      touching = e.pointerType === 'touch'
      setTouchMode(touching)
      if (!touching) return
      // iOS: no callout or native selection over the pages while a finger selects on the canvas.
      for (const name of QUIET) content?.style.setProperty(name, 'none')
      touches.add(e.pointerId)
      if (uiTarget(e.target)) return
      // A second finger is a pinch: it ends a hold that has not selected yet and never starts one.
      if (touches.size > 1) { if (press && !press.held) cancel(); return }
      const mine = { id: e.pointerId, x: e.clientX, y: e.clientY, moved: false, held: false, timer: undefined as ReturnType<typeof setTimeout> | undefined }
      mine.timer = setTimeout(() => void hold(mine), LONG_PRESS_MS)
      press = mine
    }
    const move = (e: PointerEvent) => {
      if (!press || e.pointerId !== press.id) return
      if (press.held) {
        // The viewer's own handler would pan a zoomed page with this finger.
        e.stopPropagation()
        moveDrag(e.clientX, e.clientY)
      } else if (Math.hypot(e.clientX - press.x, e.clientY - press.y) > PRESS_SLOP_PX) {
        press.moved = true
        clearTimeout(press.timer)
      }
    }
    const up = (e: PointerEvent) => {
      touches.delete(e.pointerId)
      if (!press || e.pointerId !== press.id) return
      const { held, moved } = press
      cancel()
      // A tap on the pages (not a scroll, not the end of a hold) puts the selection away.
      if (!held && !moved && e.type === 'pointerup' && now.current.selection) now.current.select(undefined)
    }
    // Cancelling the touchmove is what stops the native scroll once a hold has started a selection.
    const touchMove = (e: TouchEvent) => { if (drag.current && e.cancelable) e.preventDefault() }
    // Android fires contextmenu on a long press: the hold is ours.
    const menu = (e: Event) => { if (touching) e.preventDefault() }
    // A tap outside the viewer puts the selection away too, as a tap beside selected text does on a phone. The
    // viewer's own controls around the pages (the toolbar's Copy acts on the selection) are not outside.
    const root = el.parentElement
    let outside: { id: number; x: number; y: number } | null = null
    const outsideDown = (e: PointerEvent) => {
      outside = e.pointerType === 'touch' && e.target instanceof Node && !(root ?? el).contains(e.target) ? { id: e.pointerId, x: e.clientX, y: e.clientY } : null
    }
    const outsideUp = (e: PointerEvent) => {
      const was = outside
      if (!was || e.pointerId !== was.id) return
      outside = null
      if (e.type === 'pointerup' && Math.hypot(e.clientX - was.x, e.clientY - was.y) <= PRESS_SLOP_PX && now.current.selection) now.current.select(undefined)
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
      for (const name of QUIET) content?.style.removeProperty(name)
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [containerRef])

  // ---- handles ----
  const shown = touchMode && !!index && !!selection && !isEmptyRange(selection)
  const key = selection ? `${selection.start.pageIndex}:${selection.start.lineIndex}:${selection.start.charIndex}-${selection.end.pageIndex}:${selection.end.lineIndex}:${selection.end.charIndex}` : ''
  useLayoutEffect(() => {
    const el = containerRef.current
    if (!shown || !el || !index || !selection) { setPlaces(undefined); return }
    const measure = () => {
      const c = el.getBoundingClientRect()
      const place = (caret: CaretPos, side: Side): Place | undefined => {
        const at = caretOnScreen(index, caret, side)
        return at && { left: at.x - c.left - el.clientLeft + el.scrollLeft, top: at.top - c.top - el.clientTop + el.scrollTop, height: at.bottom - at.top }
      }
      const start = place(selection.start, 'start'), end = place(selection.end, 'end')
      const next = start && end ? { start, end, width: el.clientWidth } : undefined
      setPlaces(was => JSON.stringify(was) === JSON.stringify(next) ? was : next)
    }
    measure()
    if (typeof ResizeObserver === 'undefined') return
    const ro = new ResizeObserver(measure)
    ro.observe(el)
    return () => ro.disconnect()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [shown, key, index, p.transform, p.displayWidth, pages])

  useLayoutEffect(() => {
    const el = containerRef.current
    if (!shown || !el) return
    let frame = 0
    const read = () => { frame = 0; setView(was => was.top === el.scrollTop && was.height === el.clientHeight ? was : { top: el.scrollTop, height: el.clientHeight }) }
    const later = () => { if (!frame) frame = requestAnimationFrame(read) }
    read()
    el.addEventListener('scroll', later, { passive: true })
    const ro = typeof ResizeObserver === 'undefined' ? undefined : new ResizeObserver(later)
    ro?.observe(el)
    return () => { if (frame) cancelAnimationFrame(frame); el.removeEventListener('scroll', later); ro?.disconnect() }
  }, [shown, containerRef])
  useLayoutEffect(() => {
    const width = menuRef.current?.offsetWidth ?? 0
    if (width !== menuWidth) setMenuWidth(width)
  })

  // ---- the menu's actions ----
  const selectAll = async () => {
    const all = allRange(await readIndex())
    if (all) now.current.select(all)
  }
  const selectedText = async (): Promise<string> => {
    const built = await readIndex(), sel = now.current.selection
    return sel ? textForRange(built, sel) : ''
  }
  const findSelection = async () => {
    const query = findQuery(await selectedText())
    if (!query) return
    now.current.find?.(query)
    // The matches are highlighted now, this one among them.
    now.current.select(undefined)
  }
  const canShare = typeof navigator !== 'undefined' && typeof navigator.share === 'function'
  const share = async () => {
    const text = await selectedText()
    if (!text) return
    try { await navigator.share({ text }) } catch { /* the reader closed the share sheet, or the browser refused */ }
  }

  const handleDown = (pressed: Side) => (e: ReactPointerEvent<HTMLDivElement>) => {
    const built = indexRef.current, sel = now.current.selection
    // A mouse or pen on a handle left by a finger: the handles go with touch mode, so a drag begun here would
    // lose the element that ends it.
    if (!built || !sel || e.pointerType !== 'touch') return
    // The handles of a short word overlap, and the later one covers the other's knob: the finger takes the handle
    // whose knob it is nearer, whichever element it landed on.
    const other: Side = pressed === 'start' ? 'end' : 'start'
    const away = (which: Side): number => {
      const c = caretOnScreen(built, which === 'start' ? sel.start : sel.end, which)
      return c ? Math.hypot(e.clientX - c.x, e.clientY - (c.bottom + KNOB / 2)) : Infinity
    }
    const side: Side = away(other) < away(pressed) ? other : pressed
    e.preventDefault()
    e.stopPropagation()
    try { e.currentTarget.setPointerCapture?.(e.pointerId) } catch { /* capture is an optimization */ }
    const fixed = side === 'start' ? sel.end : sel.start
    const at = caretOnScreen(built, side === 'start' ? sel.start : sel.end, side)
    // The finger holds the knob under the line: the caret stays on the line, that far from the finger.
    const grab = at ? { x: e.clientX - at.x, y: e.clientY - (at.top + at.bottom) / 2 } : { x: 0, y: 0 }
    setLoupe({ caret: side === 'start' ? sel.start : sel.end, side })
    beginDrag(e.clientX, e.clientY, (x, y) => {
      const caret = caretAt(built, x - grab.x, y - grab.y, false)
      const next = caret && moveEnd(fixed, caret)
      if (!caret || !next) return
      now.current.select(next.range)
      setLoupe({ caret, side: next.side })
    })
  }
  const handleMove = (e: ReactPointerEvent<HTMLDivElement>) => { if (drag.current) { e.stopPropagation(); moveDrag(e.clientX, e.clientY) } }
  const handleUp = (e: ReactPointerEvent<HTMLDivElement>) => { if (drag.current) { e.stopPropagation(); endDrag() } }

  // ---- loupe ----
  const layer = containerRef.current?.parentElement ?? null
  const loupeAt = loupe && index && layer ? (() => {
    const at = caretOnScreen(index, loupe.caret, loupe.side)
    if (!at) return undefined
    const l = layer.getBoundingClientRect()
    const place = loupePlace({ x: at.x - l.left, top: at.top - l.top, bottom: at.bottom - l.top }, { width: l.width, height: l.height })
    return { ...place, at }
  })() : undefined
  useEffect(() => {
    const canvas = loupeRef.current
    if (!canvas || !loupeAt) return
    // After this commit's page repaint, so the loupe shows the highlight as it now is.
    const id = requestAnimationFrame(() => {
      const source = canvases()[loupeAt.at.pageIndex], ctx = canvas.getContext('2d')
      if (!source || !ctx) return
      const rect = source.getBoundingClientRect()
      if (!rect.width || !source.width) return
      const dpr = Math.min(window.devicePixelRatio || 1, 3)
      const w = Math.round(LOUPE.width * dpr), h = Math.round(LOUPE.height * dpr)
      if (canvas.width !== w || canvas.height !== h) { canvas.width = w; canvas.height = h }
      // Backing pixels per CSS px of the page, and the part of the page the loupe shows.
      const backing = source.width / rect.width
      const natural = now.current.pages[loupeAt.at.pageIndex]?.spec.widthPx ?? rect.width
      const zoom = loupeZoom(rect.width / natural)
      const sw = LOUPE.width / zoom, sh = LOUPE.height / zoom
      const cx = loupeAt.at.x - rect.left, cy = (loupeAt.at.top + loupeAt.at.bottom) / 2 - rect.top
      ctx.clearRect(0, 0, w, h)
      // Clip the source to the page by hand: engines differ on a source rectangle that leaves the image.
      const x0 = Math.max(0, cx - sw / 2), y0 = Math.max(0, cy - sh / 2)
      const x1 = Math.min(rect.width, cx + sw / 2), y1 = Math.min(rect.height, cy + sh / 2)
      if (x1 <= x0 || y1 <= y0) return
      ctx.imageSmoothingQuality = 'high'
      ctx.drawImage(source, x0 * backing, y0 * backing, (x1 - x0) * backing, (y1 - y0) * backing,
        (x0 - (cx - sw / 2)) * zoom * dpr, (y0 - (cy - sh / 2)) * zoom * dpr, (x1 - x0) * zoom * dpr, (y1 - y0) * zoom * dpr)
    })
    return () => cancelAnimationFrame(id)
  })

  const el = containerRef.current
  if (!el || !layer) return null
  const handle = (side: Side, at: Place): ReactElement => (
    <div key={side} data-officeview-ui="selection-handle" data-side={side} aria-hidden="true"
      onPointerDown={handleDown(side)} onPointerMove={handleMove} onPointerUp={handleUp} onPointerCancel={handleUp}
      style={{
        position: 'absolute', zIndex: 3, touchAction: 'none', cursor: 'ew-resize',
        // The target is centred on the knob, which hangs under the line's end.
        left: at.left - HANDLE_TARGET_PX / 2, top: at.top + at.height + KNOB / 2 - HANDLE_TARGET_PX / 2, width: HANDLE_TARGET_PX, height: HANDLE_TARGET_PX,
      }}>
      <span style={{ position: 'absolute', left: HANDLE_TARGET_PX / 2 - 1, bottom: HANDLE_TARGET_PX / 2, width: 2, height: at.height + KNOB / 2, background: 'var(--ov-color-accent)', borderRadius: 1 }} />
      <span style={{ position: 'absolute', left: (HANDLE_TARGET_PX - KNOB) / 2, top: (HANDLE_TARGET_PX - KNOB) / 2, width: KNOB, height: KNOB, borderRadius: '50%', background: 'var(--ov-color-accent)', boxShadow: '0 0 0 2px var(--ov-color-surface)' }} />
    </div>
  )
  const item = `ov:flex ov:items-center ov:gap-1.5 ov:shrink-0 ov:min-w-11 ov:border-0 ov:bg-transparent ov:text-on-dock ov:text-sm ov:px-3 ov:cursor-pointer ${insetFocusRing}`
  const bubble = places && !dragging ? (() => {
    const at = menuPlace(
      { start: places.start, end: { left: places.end.left, bottom: places.end.top + places.end.height } },
      { top: view.top, height: view.height || el.clientHeight, width: places.width }, Math.min(menuWidth, places.width - 8))
    const state = p.copy?.state
    return (
      <div ref={menuRef} role="toolbar" aria-label={c('controls.selectionMenu')} data-officeview-ui="selection-menu"
        className="ov:absolute ov:z-3 ov:flex ov:items-stretch ov:whitespace-nowrap ov:overflow-x-auto ov:rounded-control ov:bg-dock ov:shadow-popover"
        style={{ height: MENU_HEIGHT, left: at.left, top: at.top, maxWidth: places.width - 8, visibility: menuWidth ? undefined : 'hidden' }}>
        {p.copy && (
          <button type="button" data-officeview-ui="selection-copy" data-state={state === 'done' ? 'copied' : state === 'failed' ? 'blocked' : 'idle'} onClick={p.copy.onCopy} className={item}>
            <Icon icon={state === 'done' ? Check : state === 'failed' ? Ban : Copy} name={state === 'done' ? 'check' : state === 'failed' ? 'ban' : 'copy'} />
            {state === 'done' ? t('paged.copied') : state === 'failed' ? t('paged.copyBlocked') : c('controls.copy')}
          </button>
        )}
        <button type="button" data-officeview-ui="selection-select-all" onClick={() => void selectAll()} className={item}>
          <Icon icon={TextSelect} name="text-select" />{c('controls.selectAll')}
        </button>
        {p.find && (
          <button type="button" data-officeview-ui="selection-find" onClick={() => void findSelection()} className={item}>
            <Icon icon={Search} name="search" />{t('paged.find')}
          </button>
        )}
        {canShare && (
          <button type="button" data-officeview-ui="selection-share" onClick={() => void share()} className={item}>
            <Icon icon={Share2} name="share" />{c('controls.share')}
          </button>
        )}
      </div>
    )
  })() : null
  return <>
    {places && createPortal(<>{handle('start', places.start)}{handle('end', places.end)}{bubble}</>, el)}
    {loupeAt && createPortal(
      <canvas ref={loupeRef} data-officeview-ui="selection-loupe" aria-hidden="true"
        style={{ position: 'absolute', zIndex: 20, pointerEvents: 'none', left: loupeAt.left, top: loupeAt.top, width: LOUPE.width, height: LOUPE.height, boxSizing: 'border-box', borderRadius: LOUPE.height / 2, border: '1px solid var(--ov-color-border)', background: 'var(--ov-color-surface)', boxShadow: 'var(--ov-shadow-popover)' }} />,
      layer)}
  </>
}
