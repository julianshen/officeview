/**
 * The spine (Precision Paper §3): page or slide thumbnails beside the pages.
 * Each thumbnail is the page's own painter run at a small scale, painted the
 * first time it scrolls into the spine's view and one per idle slice, so a
 * long document costs nothing until its thumbnails are looked at. A thumbnail
 * is a canvas: like the pages, it puts no document text in the DOM.
 * Lazy-only, with the rest of the paged chrome.
 */
import { useContext, useEffect, useLayoutEffect, useRef, type ReactElement } from 'react'
import { paged } from '../../i18n/en/paged'
import { TextContext, useText } from '../../i18n/react'
import type { Paintable } from '../../render/paint'
import { focusRing } from '../ui/kit'
import type { PagedKind } from './PagedStatus'
import { SPINE_WIDTH } from './metrics'

/** A thumbnail's width in CSS px. */
const THUMB = 132
/** Backing-store scale cap: a thumbnail never needs more than 2x. */
const MAX_DPR = 2

const ITEM = `ov:flex ov:items-center ov:gap-3 ov:w-full ov:p-1 ov:border-0 ov:bg-transparent ov:rounded-control ov:text-xs ov:text-muted ov:tabular-nums ov:cursor-pointer ov:hover:bg-hover ov:aria-[current=page]:text-ring ov:aria-[current=page]:font-semibold ${focusRing}`
const PAPER = 'ov:block ov:shrink-0 ov:rounded-item ov:shadow-rest'
const PAPER_CURRENT = 'ov:block ov:shrink-0 ov:rounded-item ov:shadow-[0_0_0_2px_var(--ov-color-ring)]'

export interface SpineProps {
  pages: readonly Paintable[]
  kind: PagedKind
  /** 1-based page (or slide) in view. */
  current: number
  onGo(index: number): void
  /** Drawn over the pages (a pane too narrow to give the spine its own column). */
  overlay?: boolean
  /** Escape in the spine: the caller closes an overlay spine and returns focus. */
  onEscape?(): void
}

/** What each thumbnail was last painted from: a canvas React reuses for another document, or for the same pages
 * repainted (a watermark), is painted again. So is a page whose interface text changed (a sheet too large to draw). */
const paintedFrom = new WeakMap<HTMLCanvasElement, { pages: readonly Paintable[]; said?: string }>()
const wordsOf = (page?: Paintable) => page?.words?.().join()

type Idle = (cb: () => void) => void
const idle = (view: Window | null): Idle => (cb) => {
  const ric = (view as unknown as { requestIdleCallback?: (cb: () => void, o?: { timeout: number }) => number } | null)?.requestIdleCallback
  if (ric) ric.call(view, cb, { timeout: 500 }); else setTimeout(cb, 16)
}

export function Spine({ pages, kind, current, onGo, overlay = false, onEscape }: SpineProps): ReactElement {
  const root = useRef<HTMLElement | null>(null)
  const t = useText(paged), tag = useContext(TextContext)?.tag, slides = kind === 'slides'
  const said = pages.map(wordsOf).join('')

  // Paint thumbnails as they come into the spine's view, one per idle slice.
  useEffect(() => {
    const el = root.current
    if (!el) return
    const view = el.ownerDocument.defaultView
    const canvases = [...el.querySelectorAll<HTMLCanvasElement>('canvas[data-spine-index]')]
    const queue: HTMLCanvasElement[] = []
    let alive = true, running = false
    const later = idle(view)
    const pageOf = (canvas: HTMLCanvasElement) => pages[Number(canvas.dataset.spineIndex)]
    const isPainted = (canvas: HTMLCanvasElement) => { const from = paintedFrom.get(canvas); return from?.pages === pages && from.said === wordsOf(pageOf(canvas)) }
    const paintOne = (canvas: HTMLCanvasElement) => {
      const page = pageOf(canvas)
      if (!page || isPainted(canvas)) return
      paintedFrom.set(canvas, { pages, said: wordsOf(page) })
      const dpr = Math.min(MAX_DPR, view?.devicePixelRatio || 1)
      const k = THUMB * dpr / page.spec.widthPx
      canvas.width = Math.max(1, Math.round(page.spec.widthPx * k))
      canvas.height = Math.max(1, Math.round(page.spec.heightPx * k))
      const ctx = canvas.getContext('2d')
      if (!ctx) return
      try {
        ctx.fillStyle = '#ffffff'
        ctx.fillRect(0, 0, canvas.width, canvas.height)
        ctx.scale(k, k)
        page.paint(ctx)
      } catch { /* a page that cannot paint keeps its blank sheet */ }
    }
    const pump = () => {
      running = false
      if (!alive) return
      const next = queue.shift()
      if (!next) return
      paintOne(next)
      if (queue.length) { running = true; later(pump) }
    }
    const want = (canvas: HTMLCanvasElement) => {
      if (isPainted(canvas) || queue.includes(canvas)) return
      queue.push(canvas)
      if (!running) { running = true; later(pump) }
    }
    if (typeof IntersectionObserver === 'undefined') { canvases.slice(0, 12).forEach(want); return () => { alive = false } }
    const io = new IntersectionObserver((entries) => { for (const e of entries) if (e.isIntersecting) want(e.target as HTMLCanvasElement) }, { root: el, rootMargin: '200px 0px' })
    canvases.forEach((c) => io.observe(c))
    return () => { alive = false; io.disconnect() }
  }, [pages, said])

  // Keep the current thumbnail in the spine's own view (never scrollIntoView: that could scroll the host page).
  useLayoutEffect(() => {
    const el = root.current
    const item = el?.querySelector<HTMLElement>('[aria-current=page]')
    if (!el || !item) return
    const top = item.offsetTop, bottom = top + item.offsetHeight
    if (top < el.scrollTop) el.scrollTop = Math.max(0, top - 12)
    else if (bottom > el.scrollTop + el.clientHeight) el.scrollTop = bottom - el.clientHeight + 12
  }, [current, pages.length])

  return (
    <nav
      ref={root}
      aria-label={slides ? t('paged.slides') : t('paged.pages')}
      data-officeview-ui="spine"
      data-officeview-chrome=""
      data-overlay={overlay ? '' : undefined}
      onKeyDown={(e) => {
        if (e.key === 'Escape' && onEscape) { e.preventDefault(); e.stopPropagation(); onEscape(); return }
        if (e.key !== 'ArrowDown' && e.key !== 'ArrowUp' && e.key !== 'Home' && e.key !== 'End') return
        const items = [...(root.current?.querySelectorAll<HTMLElement>('button[data-spine-item]') ?? [])]
        const at = items.indexOf(e.target as HTMLElement)
        if (at < 0) return
        e.preventDefault()
        e.stopPropagation()
        const to = e.key === 'Home' ? 0 : e.key === 'End' ? items.length - 1 : Math.max(0, Math.min(items.length - 1, at + (e.key === 'ArrowDown' ? 1 : -1)))
        items[to]?.focus()
      }}
      style={{ width: SPINE_WIDTH }}
      className={`ov:box-border ov:flex ov:flex-col ov:gap-1 ov:p-3 ov:overflow-y-auto ov:text-text ov:border-r ov:border-border ${overlay ? 'ov:absolute ov:left-0 ov:top-0 ov:bottom-0 ov:z-6 ov:bg-surface ov:shadow-popover' : 'ov:relative ov:shrink-0 ov:bg-backdrop'}`}
    >
      <div aria-hidden="true" lang={tag} className="ov:px-1 ov:pb-2 ov:text-sm ov:font-semibold ov:text-text ov:select-none">{slides ? t('paged.slides') : t('paged.pages')}</div>
      {pages.map((page, i) => {
        const here = i + 1 === current, label = slides ? t('paged.slide', { n: i + 1 }) : t('paged.page', { n: i + 1 })
        return (
          <button key={i} type="button" data-spine-item="" aria-label={tag ? undefined : label} aria-current={here ? 'page' : undefined} onClick={() => onGo(i)} className={ITEM}>
            <canvas data-spine-index={i} aria-hidden="true" className={here ? PAPER_CURRENT : PAPER}
              style={{ width: THUMB, height: Math.round(THUMB * page.spec.heightPx / page.spec.widthPx), background: '#fff' }} />
            {/* The language goes on the label alone: on the button it would change how the canvas draws. */}
            {tag && <span lang={tag} className="ov:sr-only">{label}</span>}
            <span aria-hidden="true">{i + 1}</span>
          </button>
        )
      })}
    </nav>
  )
}
