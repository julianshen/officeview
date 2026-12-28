/**
 * Tooltips (Precision Paper §5 `ov-tooltip`): a control's `title` shown as an
 * ink card under it, with its `aria-keyshortcuts` on a second, mono line.
 *
 * One delegated set of listeners per theme root. The card is decoration
 * (aria-hidden): the control keeps its accessible name, and its `title` stays
 * in the DOM except while the card shows, when it is set aside so the
 * browser's own tooltip does not show beside the card. A control whose only
 * name is its `title` is left to the browser. Touch never shows one.
 */
import { useEffect, type RefObject } from 'react'

const HOVER_DELAY_MS = 400
const CARD = 'ov:fixed ov:z-30 ov:pointer-events-none ov:flex ov:flex-col ov:gap-0.5 ov:max-w-60 ov:wrap-anywhere ov:rounded-item ov:bg-text ov:text-surface ov:text-xs ov:px-2 ov:py-1 ov:shadow-popover'
const KEYS = 'ov:font-(family-name:--ov-font-mono) ov:opacity-80'
const STASH = 'data-ov-title'

/** "Control+F" as written in aria-keyshortcuts, as a reader expects it. */
const keysText = (value: string) => value.split(' ').map((combo) => combo.replace(/\+/g, ' + ').replace('Control', 'Ctrl').replace('Meta', '⌘')).join('  /  ')

/** `inside` is any element in the viewer; tooltips cover its whole theme root. */
export function useTooltips(inside: RefObject<Element | null>): void {
  useEffect(() => {
    const root = inside.current?.closest<HTMLElement>('[data-ov-theme-root]')
    if (!root) return
    let shown: HTMLElement | null = null, card: HTMLElement | null = null, timer: ReturnType<typeof setTimeout> | undefined

    // A control renamed while its card shows (a toggle that was used) is given a new title: the card says that one.
    const renamed = new MutationObserver(() => {
      if (!shown?.hasAttribute('title')) return
      if (shown.title) show(shown); else hide()
    })
    const hide = () => {
      clearTimeout(timer)
      renamed.disconnect()
      card?.remove()
      card = null
      if (shown) {
        const title = shown.getAttribute(STASH)
        // A title the control was given while the card showed is the newer one: it stays.
        if (title !== null && !shown.hasAttribute('title')) shown.setAttribute('title', title)
        shown.removeAttribute(STASH)
        shown = null
      }
    }
    const show = (el: HTMLElement) => {
      const title = el.getAttribute('title')
      if (!title || !el.isConnected) return
      hide()
      shown = el
      el.setAttribute(STASH, title)
      el.removeAttribute('title')
      renamed.observe(el, { attributes: true, attributeFilter: ['title'] })
      const doc = root.ownerDocument
      card = doc.createElement('div')
      card.setAttribute('data-officeview-ui', 'tooltip')
      card.setAttribute('aria-hidden', 'true')
      card.className = CARD
      const said = el.closest('[lang]')
      if (said && root.contains(said)) card.setAttribute('lang', said.getAttribute('lang')!)
      card.append(Object.assign(doc.createElement('span'), { textContent: title }))
      const keys = el.getAttribute('aria-keyshortcuts')
      if (keys) card.append(Object.assign(doc.createElement('span'), { textContent: keysText(keys), className: KEYS }))
      root.append(card)
      // Under the control, centred; above it when there is no room below; kept inside the viewport.
      const view = doc.defaultView!, at = el.getBoundingClientRect(), box = card.getBoundingClientRect()
      const below = at.bottom + 6 + box.height <= view.innerHeight
      card.style.top = `${below ? at.bottom + 6 : Math.max(0, at.top - 6 - box.height)}px`
      card.style.left = `${Math.max(4, Math.min(view.innerWidth - box.width - 4, at.left + at.width / 2 - box.width / 2))}px`
    }
    /** The titled control an event is about, if the card may replace its native tooltip. */
    const target = (e: Event): HTMLElement | null => {
      const el = e.target instanceof Element ? e.target.closest<HTMLElement>(`[title], [${STASH}]`) : null
      if (!el || !root.contains(el) || el === root) return null
      return el.hasAttribute('aria-label') || el.hasAttribute('aria-labelledby') || (el.textContent ?? '').trim() !== '' ? el : null
    }
    const over = (e: PointerEvent) => {
      if (e.pointerType === 'touch') return
      const el = target(e)
      if (!el || el === shown) return
      hide()
      timer = setTimeout(() => show(el), HOVER_DELAY_MS)
    }
    const out = (e: PointerEvent) => {
      const el = target(e)
      const to = e.relatedTarget instanceof Node ? e.relatedTarget : null
      if (el && to && el.contains(to)) return
      hide()
    }
    const focus = (e: FocusEvent) => {
      const el = target(e)
      if (el && e.target instanceof Element && e.target.matches(':focus-visible')) show(el)
    }
    const key = (e: KeyboardEvent) => { if (e.key === 'Escape') hide() }
    root.addEventListener('pointerover', over)
    root.addEventListener('pointerout', out)
    root.addEventListener('pointerdown', hide)
    root.addEventListener('focusin', focus)
    root.addEventListener('focusout', hide)
    root.addEventListener('keydown', key)
    return () => {
      hide()
      root.removeEventListener('pointerover', over)
      root.removeEventListener('pointerout', out)
      root.removeEventListener('pointerdown', hide)
      root.removeEventListener('focusin', focus)
      root.removeEventListener('focusout', hide)
      root.removeEventListener('keydown', key)
    }
  }, [inside])
}
