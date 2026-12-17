/**
 * The in-show layer and summon (LLM assistant Stage 5, Task 2): the layer a host draws into above the slide, the
 * `A` key, and the corner menu's "Assistant" item, over a bare show host and a manual timer.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { createShowSummon, MENU_HIDE_MS } from '../src/slideshow/player/corner-menu'
import type { CursorTimer } from '../src/slideshow/player/cursor'

function manualTimer() {
  let next = 1
  const pending = new Map<number, { at: number; cb: () => void }>()
  let t = 0
  const timer: CursorTimer = {
    set: (cb, ms) => { const id = next++; pending.set(id, { at: t + ms, cb }); return id },
    clear: (id) => { pending.delete(id as number) },
  }
  return {
    timer,
    advance(ms: number) {
      t += ms
      for (const [id, p] of [...pending].sort((a, b) => a[1].at - b[1].at)) {
        if (p.at > t) continue
        pending.delete(id)
        p.cb()
      }
    },
  }
}

function setup() {
  const host = document.createElement('div')
  host.setAttribute('data-officeview-show', '')
  host.tabIndex = -1
  const surface = document.createElement('div')
  surface.setAttribute('data-officeview-show-surface', '')
  host.append(surface)
  document.body.append(host)
  const clock = manualTimer()
  const summon = createShowSummon(host, clock.timer)
  return { host, surface, clock, summon }
}

const menu = (host: HTMLElement) => host.querySelector<HTMLElement>('[data-officeview-show-menu]')
const toggle = (host: HTMLElement) => menu(host)?.querySelector<HTMLButtonElement>('button[aria-haspopup="menu"]') ?? null
const item = (host: HTMLElement) => menu(host)?.querySelector<HTMLElement>('[role="menuitem"]') ?? null
const key = (target: EventTarget, k: string, o: KeyboardEventInit = {}) => {
  const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...o })
  target.dispatchEvent(e)
  return e
}
const move = (host: HTMLElement) => host.dispatchEvent(new Event('pointermove', { bubbles: true }))

afterEach(() => { document.body.replaceChildren() })

describe('the show layer', () => {
  it('is a child of the host, outside the audience surface, the same element on later calls; dispose removes it and layer() is null', () => {
    const { host, surface, summon } = setup()
    const layer = summon.layer()!
    expect(layer.parentElement).toBe(host)
    expect(surface.contains(layer)).toBe(false)
    expect(layer.hasAttribute('data-officeview-show-layer')).toBe(true)
    expect(summon.layer()).toBe(layer)
    summon.dispose()
    expect(layer.isConnected).toBe(false)
    expect(summon.layer()).toBeNull()
  })

  it('covered (the presenter swap) hides the layer and the menu and A does not summon; uncovered shows them and A works again', () => {
    const { host, summon } = setup()
    const layer = summon.layer()!
    const l = vi.fn()
    summon.onSummon(l)
    summon.covered(true)
    expect(layer.hidden).toBe(true)
    expect(menu(host)!.hidden).toBe(true)
    const e1 = key(host, 'a')
    expect(summon.key(e1)).toBe(false)
    expect(l).not.toHaveBeenCalled()
    summon.covered(false)
    expect(layer.hidden).toBe(false)
    expect(menu(host)!.hidden).toBe(false)
    const e2 = key(host, 'a')
    expect(summon.key(e2)).toBe(true)
    expect(l).toHaveBeenCalledTimes(1)
  })

  it('owns its layer and menu (gestures there are not show input), not the surface', () => {
    const { host, surface, summon } = setup()
    summon.onSummon(() => {})
    const inner = document.createElement('span')
    summon.layer()!.append(inner)
    expect(summon.owns(inner)).toBe(true)
    expect(summon.owns(toggle(host))).toBe(true)
    expect(summon.owns(surface)).toBe(false)
    expect(summon.owns(null)).toBe(false)
  })
})

describe('the A key', () => {
  it('with a listener: A or a calls it and takes the key; with Ctrl, Alt or Meta it does not', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    for (const k of ['a', 'A']) {
      const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true })
      host.dispatchEvent(e)
      expect(summon.key(e)).toBe(true)
      expect(e.defaultPrevented).toBe(true)
    }
    expect(l).toHaveBeenCalledTimes(2)
    for (const mod of ['ctrlKey', 'altKey', 'metaKey'] as const) {
      const e = new KeyboardEvent('keydown', { key: 'a', [mod]: true, bubbles: true, cancelable: true })
      host.dispatchEvent(e)
      expect(summon.key(e)).toBe(false)
    }
    expect(l).toHaveBeenCalledTimes(2)
  })

  it('from a text control (input, textarea, select, contenteditable) it does nothing; from a button it summons', () => {
    const { summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    const layer = summon.layer()!
    const input = document.createElement('input')
    const area = document.createElement('textarea')
    const select = document.createElement('select')
    const editable = document.createElement('div')
    editable.contentEditable = 'true'
    editable.setAttribute('contenteditable', 'true')
    const button = document.createElement('button')
    layer.append(input, area, select, editable, button)
    for (const t of [input, area, select, editable]) {
      const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
      t.dispatchEvent(e)
      expect(summon.key(e)).toBe(false)
      expect(e.defaultPrevented).toBe(false)
    }
    expect(l).not.toHaveBeenCalled()
    const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    button.dispatchEvent(e)
    expect(summon.key(e)).toBe(true)
    expect(l).toHaveBeenCalledTimes(1)
  })

  it('without listeners it does nothing; after the last unsubscribe it does nothing', () => {
    const { host, summon } = setup()
    const e1 = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    host.dispatchEvent(e1)
    expect(summon.key(e1)).toBe(false)
    expect(e1.defaultPrevented).toBe(false)
    const l = vi.fn()
    const off = summon.onSummon(l)
    off()
    off()
    const e2 = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    host.dispatchEvent(e2)
    expect(summon.key(e2)).toBe(false)
    expect(l).not.toHaveBeenCalled()
  })

  it('after dispose, onSummon returns a no-op unsubscribe and A does nothing', () => {
    const { host, summon } = setup()
    summon.dispose()
    const l = vi.fn()
    const off = summon.onSummon(l)
    expect(() => off()).not.toThrow()
    const e = new KeyboardEvent('keydown', { key: 'a', bubbles: true, cancelable: true })
    host.dispatchEvent(e)
    expect(summon.key(e)).toBe(false)
    expect(menu(host)).toBeNull()
  })
})

describe('the corner menu', () => {
  it('is not rendered without a listener, even when the pointer moves', () => {
    const { host } = setup()
    move(host)
    expect(menu(host)).toBeNull()
  })

  it('with a listener it is rendered in the host (outside the surface), shown on pointer move, hidden after 3 s idle', () => {
    const { host, surface, clock, summon } = setup()
    summon.onSummon(() => {})
    const m = menu(host)!
    expect(m.parentElement).toBe(host)
    expect(surface.contains(m)).toBe(false)
    expect(m.hasAttribute('data-shown')).toBe(false)
    move(host)
    expect(m.hasAttribute('data-shown')).toBe(true)
    clock.advance(MENU_HIDE_MS - 1)
    expect(m.hasAttribute('data-shown')).toBe(true)
    move(host)
    clock.advance(MENU_HIDE_MS - 1)
    expect(m.hasAttribute('data-shown')).toBe(true)
    clock.advance(1)
    expect(m.hasAttribute('data-shown')).toBe(false)
    expect(MENU_HIDE_MS).toBe(3000)
  })

  it('hides when the pointer leaves the host', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    move(host)
    host.dispatchEvent(new Event('pointerleave'))
    expect(menu(host)!.hasAttribute('data-shown')).toBe(false)
  })

  it('opens a menu with one "Assistant" item that calls the listeners and closes the menu', () => {
    const { host, summon } = setup()
    const l = vi.fn()
    summon.onSummon(l)
    move(host)
    const b = toggle(host)!
    expect(b.getAttribute('aria-expanded')).toBe('false')
    expect(item(host)!.closest('[role="menu"]')!.hasAttribute('hidden')).toBe(true)
    b.click()
    expect(b.getAttribute('aria-expanded')).toBe('true')
    const entry = item(host)!
    expect(entry.closest('[role="menu"]')!.hasAttribute('hidden')).toBe(false)
    expect(entry.textContent).toBe('Assistant')
    expect(menu(host)!.querySelectorAll('[role="menuitem"]')).toHaveLength(1)
    expect(document.activeElement).toBe(entry)
    entry.click()
    expect(l).toHaveBeenCalledTimes(1)
    expect(b.getAttribute('aria-expanded')).toBe('false')
  })

  it('a click on the button or the item never reaches the host (no click-to-advance)', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    const onHost = vi.fn()
    host.addEventListener('click', onHost)
    toggle(host)!.click()
    item(host)!.click()
    expect(onHost).not.toHaveBeenCalled()
  })

  it('keyboard: the button is a focusable button; focus shows the menu; Esc in the open menu closes it and stops there', () => {
    const { host, summon } = setup()
    summon.onSummon(() => {})
    const b = toggle(host)!
    expect(b.tabIndex).toBe(0)
    expect(b.hidden).toBe(false)
    b.focus()
    expect(document.activeElement).toBe(b)
    expect(menu(host)!.hasAttribute('data-shown')).toBe(true)
    b.click()
    const onHost = vi.fn()
    host.addEventListener('keydown', onHost)
    const e = key(item(host)!, 'Escape')
    expect(e.defaultPrevented).toBe(true)
    expect(onHost).not.toHaveBeenCalled()
    expect(b.getAttribute('aria-expanded')).toBe('false')
    expect(document.activeElement).toBe(b)
    // A closed menu leaves Esc to the show.
    key(b, 'Escape')
    expect(onHost).toHaveBeenCalledTimes(1)
  })

  it('unsubscribing the last listener removes the menu; a new listener brings it back', () => {
    const { host, summon } = setup()
    const off1 = summon.onSummon(() => {})
    const off2 = summon.onSummon(() => {})
    off1()
    expect(menu(host)).not.toBeNull()
    off2()
    expect(menu(host)).toBeNull()
    summon.onSummon(() => {})
    expect(menu(host)).not.toBeNull()
  })

  it('dispose removes the menu and stops its timer and listeners', () => {
    const { host, clock, summon } = setup()
    summon.onSummon(() => {})
    move(host)
    summon.dispose()
    expect(menu(host)).toBeNull()
    expect(() => { clock.advance(MENU_HIDE_MS); move(host) }).not.toThrow()
  })
})
