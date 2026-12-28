/**
 * The Find inspector (Precision Paper §3, §6.1): a floating card at the top
 * right of the pages, shown while the identity bar's Find holds a query. It
 * lists the matches by page and steps through them. Escape or its close
 * button closes the card (Find keeps its query) and returns focus to the Find field.
 *
 * A match's line of text is shown only when the caller provides `snippet`
 * (copy allowed): with copy off no document text reaches the DOM, and a match
 * reads "Page 3, match 2".
 */
import { useContext, useLayoutEffect, useRef, type ReactElement } from 'react'
import { X } from 'lucide-react'
import type { SearchMatch } from '../../core/search'
import { paged } from '../../i18n/en/paged'
import { TextContext, useText } from '../../i18n/react'
import { Icon } from '../Icon'
import { buttonCls, focusRing, iconButtonCls, inspectorCls } from '../ui/kit'
import type { PagedKind } from './PagedStatus'

/** Matches listed around the active one: a long result list stays cheap. */
const WINDOW = 50

const ROW = `ov:flex ov:w-full ov:items-baseline ov:gap-2 ov:min-h-(--ov-control-height) ov:px-2 ov:py-1.5 ov:border-0 ov:rounded-item ov:bg-transparent ov:text-sm ov:text-text ov:text-left ov:cursor-pointer ov:hover:bg-hover ov:aria-[current=true]:bg-accent-pale ov:aria-[current=true]:font-medium ov:coarse:min-h-11 ${focusRing}`

export interface FindInspectorProps {
  /** Offset from the viewer's top edge: under the identity bar. */
  top: number
  kind: PagedKind
  matches: readonly SearchMatch[]
  active: number
  indexing: boolean
  snippet?(match: SearchMatch): string | undefined
  onPick(index: number): void
  onPrev(): void
  onNext(): void
  /** Closes the card; Find keeps its query and its matches. */
  onClose(): void
  /** The card's box changed, or the card went away. */
  onResize?(): void
}

/** The line's text around the match, trimmed to a readable length. */
function excerpt(text: string, start: number): string {
  const from = Math.max(0, start - 24)
  const cut = text.slice(from, from + 72).trim()
  return `${from > 0 ? '…' : ''}${cut}${from + 72 < text.length ? '…' : ''}`
}

export function FindInspector({ top, kind, matches, active, indexing, snippet, onPick, onPrev, onNext, onClose, onResize }: FindInspectorProps): ReactElement {
  const t = useText(paged), tag = useContext(TextContext)?.tag, slides = kind === 'slides'
  const list = useRef<HTMLDivElement | null>(null)
  const card = useRef<HTMLElement | null>(null)
  const resized = useRef(onResize)
  resized.current = onResize
  useLayoutEffect(() => {
    const el = card.current
    if (!el || typeof ResizeObserver === 'undefined') return
    const ro = new ResizeObserver(() => resized.current?.())
    ro.observe(el)
    return () => { ro.disconnect(); resized.current?.() }
  }, [])
  const count = matches.length
  const first = Math.max(0, Math.min(active - Math.floor(WINDOW / 2), count - WINDOW))
  const shown = matches.slice(first, first + WINDOW)

  // The active match stays in the list's own view.
  useLayoutEffect(() => {
    const el = list.current, row = el?.querySelector<HTMLElement>('[aria-current=true]')
    if (!el || !row) return
    const y = row.offsetTop - el.offsetTop
    if (y < el.scrollTop) el.scrollTop = y
    else if (y + row.offsetHeight > el.scrollTop + el.clientHeight) el.scrollTop = y + row.offsetHeight - el.clientHeight
  }, [active, first])

  // per-page ordinal, for a match shown without its text
  const ordinal = (index: number) => { let n = 1; for (let i = index - 1; i >= 0 && matches[i].pageIndex === matches[index].pageIndex; i--) n++; return n }

  return (
    <section
      ref={card}
      role="region"
      lang={tag}
      aria-label={t('paged.findResults')}
      data-officeview-ui="find-inspector"
      data-officeview-chrome=""
      onKeyDown={(e) => { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); onClose() } }}
      style={{ top }}
      className={`${inspectorCls} ov:absolute ov:right-3 ov:z-6 ov:flex ov:flex-col ov:gap-2 ov:max-h-[min(420px,calc(100%-160px))]`}
    >
      <header className="ov:flex ov:items-center ov:gap-2">
        <h2 className="ov:m-0 ov:grow ov:text-base ov:font-semibold ov:text-text">{t('paged.find')}</h2>
        <span data-testid="officeview-find-count" className="ov:shrink-0 ov:rounded-item ov:bg-accent-pale ov:px-2 ov:py-0.5 ov:text-xs ov:font-medium ov:text-text ov:tabular-nums">
          {indexing ? t('paged.findIndexing') : count === 0 ? t('paged.findNone') : t('paged.findCount', { n: count })}
        </span>
        <button type="button" aria-label={t('paged.findClose')} onClick={onClose} className={`${iconButtonCls} ov:shrink-0`}><Icon icon={X} name="x" /></button>
      </header>
      {count > 0 && (
        <div ref={list} role="list" className="ov:flex ov:flex-col ov:gap-0.5 ov:min-h-0 ov:overflow-y-auto">
          {shown.map((m, k) => {
            const i = first + k
            const text = snippet?.(m), n = m.pageIndex + 1
            return (
              <div role="listitem" key={i}>
                <button type="button" aria-current={i === active ? 'true' : undefined} onClick={() => onPick(i)} className={ROW}>
                  <span className="ov:shrink-0 ov:text-muted ov:tabular-nums ov:font-(family-name:--ov-font-mono) ov:text-xs">{slides ? t('paged.findSlide', { n }) : t('paged.findPage', { n })}</span>
                  {text
                    ? <span lang={tag && ''} className="ov:min-w-0 ov:truncate">{excerpt(text, m.start)}</span>
                    : <span className="ov:min-w-0 ov:truncate">{slides ? t('paged.slideMatch', { n, match: ordinal(i) }) : t('paged.pageMatch', { n, match: ordinal(i) })}</span>}
                </button>
              </div>
            )
          })}
        </div>
      )}
      <footer className="ov:flex ov:gap-2">
        <button type="button" onClick={onPrev} disabled={count === 0} className={`${buttonCls('outline')} ov:grow ov:basis-0`}>{t('paged.prev')}</button>
        <button type="button" onClick={onNext} disabled={count === 0} className={`${buttonCls('default')} ov:grow ov:basis-0`}>{t('paged.next')}</button>
      </footer>
    </section>
  )
}
