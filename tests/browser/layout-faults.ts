/** Finds interface text that does not fit. Used with the longer languages, where a layout made for English breaks first. */
import type { Page } from '@playwright/test'
import { english, marked } from '../../src/debug/marked'
import { fmt } from '../../src/i18n/fmt'
import de from '../../src/i18n/locales/de'

/**
 * Controls whose text is cut off, that leave the viewer, or that overlap another control. Text made to end in "…" is
 * exempt, and so is what a reader can scroll to, or scroll out from under a control that stays in place.
 */
export function layoutFaults(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    const CONTROL = 'button, a[href], input, select, textarea, [role=button], [role^=menuitem], [role=option], [role=tab], [role=slider], [role=radio]'
    /** The grid's letters and numbers: no words, and the grid cuts them where it ends. The menus of a column are not part of them. */
    const inHeader = (el: Element): boolean => Boolean(el.closest('[data-officeview-ui=row-header], [data-officeview-ui=grid-headers], [data-officeview-ui=resize-handle]') && !el.closest('[data-officeview-ui=header-actions], [data-officeview-ui=header-lane]'))
    /** What opens over the rest, on purpose. */
    const LAYER = '[role=menu], [role=dialog], [role=listbox], [role=tooltip], [data-officeview-ui=sheet-navigator] [role=alert]'
    type Box = { left: number; top: number; right: number; bottom: number }
    interface Item { el: Element; box: Box; name: string; layer: Element | null; scroller: Element | null }
    const SLACK = 1
    const faults = new Set<string>()
    const scrolls = (el: Element, axis: 'x' | 'y'): boolean => {
      const s = getComputedStyle(el), way = axis === 'x' ? s.overflowX : s.overflowY
      return /auto|scroll/.test(way) && (axis === 'x' ? el.scrollWidth > el.clientWidth : el.scrollHeight > el.clientHeight)
    }
    /** For screen readers only: one pixel, or cut to nothing. */
    const unseen = (el: Element): boolean => {
      if (!el.checkVisibility({ opacityProperty: true, visibilityProperty: true })) return true
      for (let a: Element | null = el; a && a !== document.body; a = a.parentElement) {
        const r = a.getBoundingClientRect(), s = getComputedStyle(a)
        if (s.overflow !== 'visible' && (r.width <= 1 || r.height <= 1) || /inset\(50%\)/.test(s.clipPath) || /rect\(0(?:px)?,? 0/.test(s.clip)) return true
      }
      return false
    }
    const label = (el: Element, text = (el.textContent ?? '').replace(/\s+/g, ' ').trim()): string =>
      `"${(text || el.getAttribute('aria-label') || (el as HTMLInputElement).placeholder || '').slice(0, 60)}"${el.closest('[data-ov-control]') ? ` (${el.closest('[data-ov-control]')!.getAttribute('data-ov-control')})` : ''}`
    const plain = (r: DOMRect): Box => ({ left: r.left, top: r.top, right: r.right, bottom: r.bottom })
    const endsInDots = (el: Element): boolean => { const s = getComputedStyle(el); return s.textOverflow === 'ellipsis' || s.webkitLineClamp !== 'none' && s.webkitLineClamp !== '' }

    /** Reports text that passes an edge that hides it, or the edge of its own control. */
    const checkCut = (parent: Element, box: Box, name: string, root: Element): void => {
      for (let a: Element | null = parent; a && a !== root; a = a.parentElement) {
        if (endsInDots(a)) return
        const s = getComputedStyle(a), r = a.getBoundingClientRect(), control = a.matches(CONTROL)
        const hides = { x: s.overflowX !== 'visible', y: s.overflowY !== 'visible' }
        if ((control || hides.x) && !scrolls(a, 'x') && (box.left < r.left - SLACK || box.right > r.right + SLACK)) { faults.add(`cut off: ${name}`); return }
        if ((control || hides.y) && !scrolls(a, 'y') && (box.top < r.top - SLACK || box.bottom > r.bottom + SLACK)) { faults.add(`cut off: ${name}`); return }
        if (scrolls(a, 'x') || scrolls(a, 'y') || s.position === 'fixed') return
      }
    }
    /** The paragraph that text runs in: its sentences wrap around one another. */
    const paragraphOf = (el: Element): Element | null => {
      let a: Element | null = el
      while (a && getComputedStyle(a).display === 'inline') a = a.parentElement
      return a
    }
    /** The element that moves this one when it scrolls. */
    const scrollerOf = (el: Element, root: Element): Element | null => {
      for (let a: Element | null = el; a && a !== root; a = a.parentElement) {
        if (/sticky|fixed/.test(getComputedStyle(a).position)) return null
        if (a.parentElement && (scrolls(a.parentElement, 'x') || scrolls(a.parentElement, 'y'))) return a.parentElement
      }
      return null
    }
    /** The part of a box that its scrolling ancestors let through, or nothing. */
    const seen = (el: Element, box: Box, root: Element): Box | null => {
      let b = box
      for (let a = el.parentElement; a && a !== root; a = a.parentElement) {
        if (!scrolls(a, 'x') && !scrolls(a, 'y')) continue
        const r = a.getBoundingClientRect()
        b = { left: Math.max(b.left, r.left), top: Math.max(b.top, r.top), right: Math.min(b.right, r.right), bottom: Math.min(b.bottom, r.bottom) }
      }
      return b.right - b.left > SLACK && b.bottom - b.top > SLACK ? b : null
    }

    for (const root of document.querySelectorAll('[data-ov-theme-root]')) {
      if (root.parentElement?.closest('[data-ov-theme-root]')) continue
      const items: Item[] = []
      const add = (el: Element, box: Box, name: string) => {
        const b = seen(el, box, root)
        if (b) items.push({ el, box: b, name, layer: el.closest(LAYER), scroller: scrollerOf(el, root) })
      }
      for (const el of root.querySelectorAll(CONTROL)) if (!inHeader(el) && !unseen(el)) add(el, plain(el.getBoundingClientRect()), label(el))
      // A closed list shows only the choice made: too narrow, and two choices can look the same.
      const ruler = document.createElement('canvas').getContext('2d')!
      for (const el of root.querySelectorAll('select')) {
        if (unseen(el)) continue
        const css = getComputedStyle(el), room = el.clientWidth - parseFloat(css.paddingLeft) - parseFloat(css.paddingRight)
        ruler.font = css.font
        for (const { text } of el.options) if (ruler.measureText(text).width > room + SLACK) faults.add(`cut off: "${text}" in ${label(el)}`)
      }

      const walk = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let node = walk.nextNode(); node; node = walk.nextNode()) {
        const parent = node.parentElement!, text = (node.nodeValue ?? '').replace(/\s+/g, ' ').trim()
        if (!text || parent.closest('style, script, option') || inHeader(parent) || unseen(parent)) continue
        const range = document.createRange()
        range.selectNodeContents(node)
        const r = range.getBoundingClientRect(), size = parseFloat(getComputedStyle(parent).fontSize)
        // A font's own box is taller than its letters.
        const spare = Math.max(0, (r.height - size * 1.1) / 2)
        const box = range.getClientRects().length > 1 ? plain(r) : { left: r.left, right: r.right, top: r.top + spare, bottom: r.bottom - spare }
        checkCut(parent, box, label(parent, text), root)
        if (!parent.closest(CONTROL)) {
          let dots: Element | null = parent
          while (dots && dots !== root && !endsInDots(dots)) dots = dots.parentElement
          const cap = dots && dots !== root ? dots.getBoundingClientRect() : null
          add(parent, cap ? { ...box, left: Math.max(box.left, cap.left), right: Math.min(box.right, cap.right) } : box, label(parent, text))
        }
      }
      // An empty field's hint is not a text node.
      const pen = document.createElement('canvas').getContext('2d')!
      for (const el of root.querySelectorAll<HTMLInputElement>('input[placeholder]')) {
        if (el.value || unseen(el) || endsInDots(el)) continue
        const s = getComputedStyle(el)
        pen.font = `${s.fontWeight} ${s.fontSize} ${s.fontFamily}`
        if (pen.measureText(el.placeholder).width > el.clientWidth - parseFloat(s.paddingLeft) - parseFloat(s.paddingRight) + SLACK) faults.add(`cut off: "${el.placeholder}" (hint)`)
      }

      const edge = root.getBoundingClientRect()
      const limit: Box = { left: Math.max(0, edge.left), top: Math.max(0, edge.top), right: Math.min(innerWidth, edge.right), bottom: Math.min(innerHeight, edge.bottom) }
      for (const { box, name } of items)
        if (box.left < limit.left - SLACK || box.top < limit.top - SLACK || box.right > limit.right + SLACK || box.bottom > limit.bottom + SLACK) faults.add(`leaves the viewer: ${name}`)
      items.forEach((a, i) => {
        for (const b of items.slice(i + 1)) {
          if (!a.el.matches(CONTROL) && !b.el.matches(CONTROL) && paragraphOf(a.el) === paragraphOf(b.el)) continue
          if (a.layer !== b.layer || a.scroller !== b.scroller || a.el.contains(b.el) || b.el.contains(a.el)) continue
          const w = Math.min(a.box.right, b.box.right) - Math.max(a.box.left, b.box.left), h = Math.min(a.box.bottom, b.box.bottom) - Math.max(a.box.top, b.box.top)
          if (w > SLACK && h > SLACK) faults.add(`overlap: ${a.name} and ${b.name}`)
        }
      })
    }
    return [...faults]
  })
}

/** What a reader needs in full: the names on buttons, refusals, and the line that says nothing was found. */
const WHOLE = 'button:not([role=tab]), [role=alert], [data-testid=officeview-search-status]'
/** Text that ends in "…" because it does not fit. `whole`: it is something a reader needs in full. */
export function shortened(page: Page): Promise<{ text: string; whole: boolean }[]> {
  return page.evaluate((WHOLE) => {
    const found: { text: string; whole: boolean }[] = []
    for (const el of document.querySelectorAll<HTMLElement>('[data-ov-theme-root] *')) {
      const s = getComputedStyle(el), clamped = s.webkitLineClamp !== 'none' && s.webkitLineClamp !== ''
      if (s.textOverflow !== 'ellipsis' && !clamped || !el.checkVisibility({ opacityProperty: true, visibilityProperty: true })) continue
      const r = el.getBoundingClientRect()
      if (r.width <= 1 || r.height <= 1 || el.scrollWidth <= el.clientWidth && !(clamped && el.scrollHeight > el.clientHeight + 1)) continue
      found.push({ text: (el.textContent ?? '').replace(/\s+/g, ' ').trim(), whole: Boolean(el.closest(WHOLE)) || Boolean(el.querySelector(WHOLE)) })
    }
    return found
  }, WHOLE)
}

/** The languages a layout is tried in: English, a real long language, and a test language 40% longer than English. */
/** How the test page is asked for a language, and what it then says: a layout is measured only once those words show. */
export const language = (query: string, table: typeof english) => ({
  query, table,
  toolbar: table['paged.toolbar'], print: table['controls.print'], noMatches: table['controls.noMatches']({}, fmt('en-US')),
})
export const LANGUAGES = { English: language('', english), German: language('locale=de', de), marked: language('marked=1', marked) }
export type Language = ReturnType<typeof language>
export const SCREENS = [
  { size: '375x667', use: { viewport: { width: 375, height: 667 }, hasTouch: true, isMobile: true } },
  { size: '1280x800', use: { viewport: { width: 1280, height: 800 }, hasTouch: false, isMobile: false } },
] as const
