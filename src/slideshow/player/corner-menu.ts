/**
 * The in-show layer and the summon signal (LLM assistant spec E2), shared by the local and the streamed show.
 *
 * - The layer is a child of the show host, a sibling of the audience surface, so full screen includes it while
 *   the presenter preview (a copy of the surface's canvas), captured frames (canvas reads) and the surface's
 *   click-to-advance never see it. It ignores the pointer itself (`pointer-events: none`); what a host draws in it
 *   sets its own. A key whose target is in the layer is never show input, except Esc; content that handles Esc
 *   stops its propagation, so the start's Esc-to-exit never hears it. In full screen the browser's own Esc still
 *   leaves full screen, and that ends the show.
 * - `A` (no Ctrl, Alt or Meta, not typed into a text control, not part of an IME composition) calls the summon listeners; a held `A` repeats nothing.
 * - The corner menu exists only while a listener does: a button bottom-left that shows on pointer movement, hides
 *   after `MENU_HIDE_MS` idle or when the pointer leaves the show, stays while focused or under the pointer, and
 *   opens one "Assistant" item. The closed button keeps only Enter and Space; other keys reach the show, so a
 *   clicker still drives it. While the list is open every key in the menu is the menu's (arrows move among its items).
 * - Focus the menu hands back to the host makes the host focusable only while it holds focus: a `tabindex` it adds
 *   goes when focus moves on, or on dispose.
 */
import { setLang, showWords, type ShowWords } from '../words'
import type { CursorTimer } from './cursor'

export const MENU_HIDE_MS = 3000

export interface ShowSummon {
  /** Created on first call; null once disposed. */
  layer(): HTMLElement | null
  onSummon(listener: () => void): () => void
  /** The `A` key: true when it summoned, or swallowed a repeat (its default is then prevented); never from inside the layer. */
  key(e: KeyboardEvent): boolean
  /**
   * Whose key this is: true, the layer's or the menu's (not show input); false, the show's even from a focused
   * control (the menu button's navigation keys, Esc from the layer); undefined, the show's usual rules decide.
   */
  claims(e: KeyboardEvent): boolean | undefined
  /** Whether `target` is in the layer or the menu: wheel and touch there are not show input. */
  owns(target: EventTarget | null): boolean
  /** While Presenter View covers the audience (the single-screen swap), the layer and the menu hide and `A` does not summon. */
  covered(on: boolean): void
  dispose(): void
}

const TEXT_CONTROL = 'input, textarea, select, [contenteditable]:not([contenteditable="false"])'
const noop = () => {}
let menus = 0

export function createShowSummon(host: HTMLElement, timer: CursorTimer, ms = MENU_HIDE_MS, words = showWords()): ShowSummon {
  const doc = host.ownerDocument
  const listeners = new Set<() => void>()
  let layer: HTMLElement | undefined
  let menu: ReturnType<typeof buildMenu> | undefined
  let hidden = false
  let disposed = false
  /** The click that follows a pointerdown on the slide which dismissed the open list: it closes the list and nothing else. */
  let swallow = false
  let settle: unknown

  /** Set while the host carries a `tabindex` this module added; removing it is the cleanup. */
  let untabbable: (() => void) | undefined
  const focusHost = () => {
    if (!host.hasAttribute('tabindex')) {
      host.tabIndex = -1
      const restore = untabbable = (e?: Event) => {
        // The window losing focus (Alt-Tab, the address bar) blurs the host too, but it stays the active element:
        // it must stay focusable for focus to come back to it.
        if (e && doc.activeElement === host) return
        host.removeEventListener('blur', restore)
        if (untabbable === restore) untabbable = undefined
        if (host.getAttribute('tabindex') === '-1') host.removeAttribute('tabindex')
      }
      host.addEventListener('blur', restore)
    }
    host.focus()
  }
  const summon = () => { for (const l of [...listeners]) l() }

  const drop = () => {
    if (!menu) return
    if (menu.root.contains(doc.activeElement)) focusHost()
    menu.dispose()
    menu = undefined
  }
  const sync = () => {
    if (disposed) return
    if (listeners.size && !menu) {
      menu = buildMenu(doc, timer, ms, words, summon, focusHost)
      menu.root.hidden = hidden
      host.append(menu.root)
    } else if (!listeners.size) drop()
  }
  const moved = () => menu?.reveal()
  const left = () => menu?.conceal()
  const forget = () => {
    swallow = false
    if (settle !== undefined) timer.clear(settle)
    settle = undefined
  }
  const down = (e: Event) => {
    forget()
    const t = e.target as Node | null
    if (!menu?.open() || menu.root.contains(t)) return
    menu.close(false)
    swallow = !layer?.contains(t)
  }
  // The click a pointerup brings is dispatched before any timer runs; a pointerup with no click leaves nothing behind.
  const up = () => { if (swallow) settle = timer.set(forget, 0) }
  const clicked = (e: Event) => {
    if (!swallow || !(e as MouseEvent).detail) return
    forget()
    e.stopPropagation()
    e.preventDefault()
  }
  host.addEventListener('pointermove', moved)
  host.addEventListener('mousemove', moved)
  host.addEventListener('pointerleave', left)
  host.addEventListener('pointerdown', down, true)
  host.addEventListener('pointerup', up, true)
  host.addEventListener('pointercancel', forget, true)
  host.addEventListener('contextmenu', forget, true)
  host.addEventListener('click', clicked, true)

  return {
    layer() {
      if (disposed) return null
      if (!layer) {
        layer = doc.createElement('div')
        layer.setAttribute('data-officeview-show-layer', '')
        layer.hidden = hidden
        host.append(layer)
      }
      return layer
    },
    onSummon(listener) {
      if (disposed) return noop
      const entry = () => listener()
      listeners.add(entry)
      sync()
      return () => {
        if (!listeners.delete(entry)) return
        sync()
      }
    },
    key(e) {
      if (disposed || hidden || !listeners.size || (e.key !== 'a' && e.key !== 'A') || e.ctrlKey || e.altKey || e.metaKey || e.isComposing || e.keyCode === 229) return false
      const t = e.target as Element | null
      if (t?.closest?.(TEXT_CONTROL) || (layer && layer.contains(t))) return false
      e.preventDefault()
      if (!e.repeat) summon()
      return true
    },
    claims(e) {
      const t = e.target as Node | null
      if (!t) return undefined
      if (layer?.contains(t)) return e.key !== 'Escape' && e.key !== 'Esc'
      if (menu?.root.contains(t)) return menu.open() || e.key === 'Enter' || e.key === ' ' || e.key === 'Spacebar'
      return undefined
    },
    owns(target) {
      const el = target as Node | null
      return !!el && (!!layer?.contains(el) || !!menu?.root.contains(el))
    },
    covered(on) {
      hidden = on
      if (layer) layer.hidden = on
      if (menu) menu.root.hidden = on
    },
    dispose() {
      if (disposed) return
      disposed = true
      listeners.clear()
      host.removeEventListener('pointermove', moved)
      host.removeEventListener('mousemove', moved)
      host.removeEventListener('pointerleave', left)
      host.removeEventListener('pointerdown', down, true)
      host.removeEventListener('pointerup', up, true)
      host.removeEventListener('pointercancel', forget, true)
      host.removeEventListener('contextmenu', forget, true)
      host.removeEventListener('click', clicked, true)
      forget()
      drop()
      untabbable?.()
      layer?.remove()
      layer = undefined
    },
  }
}

function buildMenu(doc: Document, timer: CursorTimer, ms: number, { t, tag }: ShowWords, summon: () => void, focusHost: () => void) {
  const root = doc.createElement('div')
  root.setAttribute('data-officeview-show-menu', '')
  setLang(root, tag)
  const button = doc.createElement('button')
  button.type = 'button'
  button.setAttribute('aria-haspopup', 'menu')
  button.setAttribute('aria-expanded', 'false')
  button.setAttribute('aria-label', t('show.menu'))
  button.textContent = '⋯'
  const list = doc.createElement('div')
  list.id = `ov-show-menu-${++menus}`
  list.setAttribute('role', 'menu')
  list.setAttribute('aria-label', t('show.menuList'))
  list.hidden = true
  button.setAttribute('aria-controls', list.id)
  const item = doc.createElement('button')
  item.type = 'button'
  item.setAttribute('role', 'menuitem')
  item.textContent = t('show.assistant')
  list.append(item)
  root.append(list, button)

  let id: unknown
  let over = false
  const clear = () => { if (id !== undefined) timer.clear(id); id = undefined }
  const conceal = () => {
    clear()
    if (over || !list.hidden || root.contains(doc.activeElement)) return
    root.removeAttribute('data-shown')
  }
  const reveal = () => {
    root.setAttribute('data-shown', '')
    clear()
    id = timer.set(() => { id = undefined; conceal() }, ms)
  }
  const close = (refocus: boolean) => {
    list.hidden = true
    button.setAttribute('aria-expanded', 'false')
    if (refocus) button.focus()
  }

  const onButton = (e: MouseEvent) => {
    e.stopPropagation()
    if (list.hidden) {
      list.hidden = false
      button.setAttribute('aria-expanded', 'true')
      reveal()
      item.focus()
    } else close(false)
  }
  const onItem = (e: MouseEvent) => {
    e.stopPropagation()
    close(false)
    summon()
    const now = doc.activeElement
    if (!now || now === doc.body || root.contains(now)) focusHost()
  }
  const onKey = (e: KeyboardEvent) => {
    if (list.hidden) return
    if (e.key === 'Escape') {
      e.preventDefault()
      e.stopPropagation()
      close(true)
      return
    }
    // The menu pattern's arrows: with one item, every move lands on it.
    const items = Array.from(list.querySelectorAll<HTMLElement>('[role="menuitem"]'))
    const at = items.indexOf(doc.activeElement as HTMLElement)
    const to = e.key === 'ArrowDown' ? (at + 1) % items.length
      : e.key === 'ArrowUp' ? (at - 1 + items.length) % items.length
      : e.key === 'Home' ? 0
      : e.key === 'End' ? items.length - 1
      : -1
    if (to < 0) return
    e.preventDefault()
    items[to].focus()
  }
  const onFocus = () => { clear(); root.setAttribute('data-shown', '') }
  const onBlur = (e: FocusEvent) => {
    if (root.contains(e.relatedTarget as Node | null)) return
    close(false)
    reveal()
  }
  const onEnter = () => { over = true; clear(); root.setAttribute('data-shown', '') }
  const onLeave = () => { over = false; reveal() }
  button.addEventListener('click', onButton)
  item.addEventListener('click', onItem)
  root.addEventListener('keydown', onKey)
  root.addEventListener('focusin', onFocus)
  root.addEventListener('focusout', onBlur)
  root.addEventListener('pointerenter', onEnter)
  root.addEventListener('pointerleave', onLeave)

  return {
    root,
    reveal: () => { if (!over) reveal() },
    conceal,
    open: () => !list.hidden,
    close,
    dispose() {
      clear()
      button.removeEventListener('click', onButton)
      item.removeEventListener('click', onItem)
      root.removeEventListener('keydown', onKey)
      root.removeEventListener('focusin', onFocus)
      root.removeEventListener('focusout', onBlur)
      root.removeEventListener('pointerenter', onEnter)
      root.removeEventListener('pointerleave', onLeave)
      root.remove()
    },
  }
}
