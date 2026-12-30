/**
 * "See all slides" (slideshow spec 5.2 controls): every slide of the deck,
 * hidden ones included and marked, as buttons that jump to the slide (the
 * host-API `goTo`, so a hidden slide can be shown, spec 4.3).
 *
 * Thumbnails are leased presenter surfaces (S2-4 `grid(i)`), capped at 48:
 * only the scrolled-to window holds canvases, and a thumbnail scrolled out
 * of it is handed back with `releaseGrid` so its slot opens. The window is
 * computed from the scroller's own geometry on `scroll` (no
 * IntersectionObserver: the popup realm and jsdom both may lack it).
 *
 * A streamed deck (additive): `omitHidden` leaves hidden slides out of the
 * grid entirely (no cell, no thumbnail), and a `paint` that returns `false`
 * (the bitmap is not there yet) is retried on the next `version` change.
 */
import { useEffect, useLayoutEffect, useRef, useState, type ReactElement } from 'react'
import { buttonCls, focusRing } from '../../components/ui/kit'
import { showWords, type ShowWords } from '../words'

/** One grid cell in CSS px: a 160 × 90 thumbnail with its label and gaps. */
export const GRID_CELL = { w: 176, h: 128 }
/** The S2-4 surfaces' thumbnail cap. */
export const GRID_WINDOW_MAX = 48

/**
 * The deck indices `[start, end)` that hold thumbnails for a scroller box:
 * the visible rows plus one row either side, never more than 48. A box with
 * no layout (not yet laid out, or jsdom) holds the first 48.
 */
export function gridWindow(box: { top: number; width: number; height: number }, count: number): [number, number] {
  if (!(box.height > 0)) return [0, Math.min(count, GRID_WINDOW_MAX)]
  const cols = Math.max(1, Math.floor(box.width / GRID_CELL.w))
  const first = Math.floor(box.top / GRID_CELL.h)
  const visible = Math.ceil(box.height / GRID_CELL.h) * cols
  // The visible cells come first; a row of margin either side only while the cap still holds them all.
  const margin = visible + 2 * cols <= GRID_WINDOW_MAX ? 1 : 0
  const start = Math.max(0, first - margin) * cols
  const rows = Math.ceil(box.height / GRID_CELL.h) + 2 * margin
  return [Math.min(start, count), Math.min(count, start + Math.min(GRID_WINDOW_MAX, rows * cols))]
}

export interface SlideGridProps {
  count: number
  /** The deck index on screen (`aria-current`), or -1 at the end of the show. */
  current: number
  hidden(i: number): boolean
  /** The leased thumbnail canvas for deck index `i`. */
  thumb(i: number): HTMLCanvasElement
  /** Hands the thumbnail back. */
  release(i: number): boolean
  /** Paints the thumbnail; `false` means not ready yet, retried on the next `version` change. */
  paint(i: number, canvas: HTMLCanvasElement): boolean | void
  onJump(i: number): void
  /** Hidden slides get no cell at all (a streamed deck: hidden slides never appear). */
  omitHidden?: boolean
  /** The source's change counter: thumbnails whose paint returned `false` are painted again when it moves. */
  version?: number
  /** The grid covers the controls, so it carries its own close button. */
  onClose?(): void
  /** The show's text; English without it. */
  words?: ShowWords
}

/** A thumbnail button: its geometry, current-slide border and hidden fade stay in officeview.css. */
const THUMB = `ov:border ov:border-border ov:bg-surface ov:text-text ov:p-1 ov:rounded-control ov:cursor-pointer ov:hover:bg-hover ${focusRing}`
const CLOSE = buttonCls('outline', 'sm')

/** The deck indices the grid lists, in order: every slide, or the shown ones with `omitHidden`. */
const listed = (p: SlideGridProps): number[] => {
  const out: number[] = []
  for (let i = 0; i < p.count; i++) if (!p.omitHidden || !p.hidden(i)) out.push(i)
  return out
}

export function SlideGrid(p: SlideGridProps): ReactElement {
  const { t, tag } = p.words ?? showWords()
  const scroller = useRef<HTMLDivElement>(null)
  const list = listed(p)
  // The window is over cell positions; `list` maps a position to its deck index.
  const [range, setRange] = useState<[number, number]>(() => gridWindow({ top: 0, width: 0, height: 0 }, list.length))
  const held = useRef(new Map<number, HTMLCanvasElement>())
  const slots = useRef(new Map<number, HTMLElement>())
  /** Thumbnails whose paint said the picture is not there yet. */
  const unpainted = useRef(new Set<number>())
  const props = useRef(p)
  props.current = p
  const listRef = useRef(list)
  listRef.current = list

  const measure = () => {
    const el = scroller.current
    if (!el) return
    const next = gridWindow({ top: el.scrollTop, width: el.clientWidth, height: el.clientHeight }, listRef.current.length)
    setRange((r) => (r[0] === next[0] && r[1] === next[1] ? r : next))
  }

  const paintThumb = (i: number, c: HTMLCanvasElement) => {
    if (props.current.paint(i, c) === false) unpainted.current.add(i)
    else unpainted.current.delete(i)
  }

  // Lease the window, release what left it: never more than 48 held at once.
  useLayoutEffect(() => {
    const inWindow = new Set(listRef.current.slice(range[0], range[1]))
    const map = held.current
    for (const [i, c] of map) {
      if (inWindow.has(i)) continue
      c.remove()
      props.current.release(i)
      map.delete(i)
      unpainted.current.delete(i)
    }
    for (const i of inWindow) {
      if (map.has(i)) continue
      const c = props.current.thumb(i)
      map.set(i, c)
      c.setAttribute('aria-hidden', 'true')
      slots.current.get(i)?.append(c)
      if (c.width > 0) paintThumb(i, c)
    }
  }, [range])

  // A thumbnail not ready at lease is painted again once the source moves on (not at mount: the lease just painted).
  const seenVersion = useRef(p.version)
  useLayoutEffect(() => {
    if (seenVersion.current === p.version) return
    seenVersion.current = p.version
    for (const i of [...unpainted.current]) {
      const c = held.current.get(i)
      if (c && c.width > 0) paintThumb(i, c)
    }
  }, [p.version])

  // Every thumbnail goes back with the grid.
  useEffect(() => () => {
    for (const [i, c] of held.current) { c.remove(); props.current.release(i) }
    held.current.clear()
  }, [])

  // Focus the current slide when the grid opens (spec 9: focus management inside Presenter View);
  // the window follows the scroller (a listener on the scroller's own node: realm-safe).
  useLayoutEffect(() => {
    const box = scroller.current
    measure()
    const el = box?.querySelector<HTMLElement>('[aria-current="true"]') ?? box?.querySelector<HTMLElement>('button')
    el?.focus()
    box?.addEventListener('scroll', measure, { passive: true })
    return () => box?.removeEventListener('scroll', measure)
  }, [])

  const items: ReactElement[] = []
  for (let n = 0; n < list.length; n++) {
    const i = list[n]!
    const hidden = p.hidden(i), label = t(hidden ? 'show.slideHidden' : 'show.slide', { n: i + 1 })
    items.push(
      <li key={i}>
        <button
          type="button"
          className={THUMB}
          data-slide={i}
          data-hidden={hidden ? '' : undefined}
          aria-label={label}
          aria-current={i === p.current ? 'true' : undefined}
          onClick={() => p.onJump(i)}
        >
          <span
            data-officeview-presenter-thumb=""
            // Beyond the 48-thumbnail window (a very large grid pane): the cell says so instead of staying blank.
            data-unheld={n < range[0] || n >= range[1] ? '' : undefined}
            ref={(el) => {
              if (el) {
                slots.current.set(i, el)
                const c = held.current.get(i)
                if (c && c.parentNode !== el) el.append(c)
              } else slots.current.delete(i)
            }}
          />
          <span aria-hidden="true" lang={tag}>{label}</span>
        </button>
      </li>,
    )
  }
  return (
    <div data-officeview-presenter-grid="" ref={scroller} role="region" aria-label={t('show.allSlides')}>
      {p.onClose && <button type="button" className={CLOSE} data-officeview-presenter-grid-close="" lang={tag} aria-label={t('show.closeAll')} onClick={p.onClose}>{t('show.close')}</button>}
      <ul>{items}</ul>
    </div>
  )
}
