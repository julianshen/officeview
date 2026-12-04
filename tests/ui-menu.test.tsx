/**
 * Restyle stage 2, Task 1: the lazy menu primitive. Keyboard contract of spec §6.5:
 * opens on its first item, arrows move (looping, skipping disabled), Enter/Space
 * activate, Escape and Tab close, an outside pointerdown closes.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { useRef, useState } from 'react'
import { cleanup, fireEvent, render, screen } from '@testing-library/react'
import { Menu, MenuCheckboxItem, MenuItem, MenuLabel, MenuRadioGroup, MenuSeparator, useRovingFocus } from '../src/components/ui/menu'

afterEach(() => cleanup())

function Fixture({ onA = () => undefined, onC = () => undefined, align }: { onA?: () => void; onC?: () => void; align?: 'start' | 'end' }) {
  return (
    <Menu label="Actions" align={align} trigger={props => <button type="button" {...props}>Open</button>}>
      <MenuLabel>Group</MenuLabel>
      <MenuItem onSelect={onA}>Alpha</MenuItem>
      <MenuItem onSelect={() => undefined} disabled>Beta</MenuItem>
      <MenuSeparator />
      <MenuItem onSelect={onC} description="Ctrl+C">Gamma</MenuItem>
    </Menu>
  )
}

const trigger = () => screen.getByRole('button', { name: 'Open' })
const key = (el: Element, k: string) => fireEvent.keyDown(el, { key: k })

describe('Menu', () => {
  it('opens on click, focuses the first item, arrows move, Escape closes and refocuses the trigger', () => {
    render(<Fixture />)
    expect(trigger().getAttribute('aria-haspopup')).toBe('menu')
    expect(trigger().getAttribute('aria-expanded')).toBe('false')
    expect(screen.queryByRole('menu')).toBeNull()
    fireEvent.click(trigger())
    const menu = screen.getByRole('menu', { name: 'Actions' })
    expect(trigger().getAttribute('aria-expanded')).toBe('true')
    expect(trigger().getAttribute('aria-controls')).toBe(menu.id)
    const [alpha, gamma] = [screen.getByRole('menuitem', { name: 'Alpha' }), screen.getByRole('menuitem', { name: /Gamma/ })]
    expect(document.activeElement).toBe(alpha)
    key(alpha, 'ArrowDown')
    expect(document.activeElement).toBe(gamma)
    key(gamma, 'ArrowDown')
    expect(document.activeElement).toBe(alpha)
    key(alpha, 'ArrowUp')
    expect(document.activeElement).toBe(gamma)
    key(gamma, 'Home')
    expect(document.activeElement).toBe(alpha)
    key(alpha, 'End')
    expect(document.activeElement).toBe(gamma)
    key(gamma, 'Escape')
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).toBe(trigger())
    expect(trigger().getAttribute('aria-expanded')).toBe('false')
  })

  it('Enter on a MenuItem calls onSelect, closes, and refocuses the trigger; Space does the same once', () => {
    const onA = vi.fn(), onC = vi.fn()
    render(<Fixture onA={onA} onC={onC} />)
    fireEvent.click(trigger())
    key(screen.getByRole('menuitem', { name: 'Alpha' }), 'Enter')
    expect(onA).toHaveBeenCalledTimes(1)
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).toBe(trigger())
    fireEvent.click(trigger())
    const gamma = screen.getByRole('menuitem', { name: /Gamma/ })
    key(gamma, ' ')
    fireEvent.keyUp(gamma, { key: ' ' })
    expect(onC).toHaveBeenCalledTimes(1)
    expect(screen.queryByRole('menu')).toBeNull()
  })

  it('a click on an item selects it and closes; the trigger opens from ArrowDown; Tab closes without refocusing', () => {
    const onA = vi.fn()
    render(<Fixture onA={onA} />)
    key(trigger(), 'ArrowDown')
    expect(screen.getByRole('menu')).toBeTruthy()
    fireEvent.click(screen.getByRole('menuitem', { name: 'Alpha' }))
    expect(onA).toHaveBeenCalledTimes(1)
    expect(screen.queryByRole('menu')).toBeNull()
    fireEvent.click(trigger())
    trigger().focus()
    key(screen.getByRole('menu'), 'Tab')
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).toBe(trigger())
    fireEvent.click(trigger())
    screen.getByRole('menuitem', { name: 'Alpha' }).focus()
    key(screen.getByRole('menu'), 'Tab')
    expect(document.activeElement).not.toBe(trigger())
  })

  it('MenuRadioGroup exposes menuitemradio with aria-checked and changes value on activation', () => {
    const seen: string[] = []
    function Radios() {
      const [value, setValue] = useState<'a1' | 'r1c1'>('a1')
      return (
        <Menu label="More" trigger={props => <button type="button" {...props}>Open</button>}>
          <MenuRadioGroup label="Address space" value={value} onChange={v => { seen.push(v); setValue(v) }}
            options={[{ value: 'a1', label: 'A1' }, { value: 'r1c1', label: 'R1C1' }]} />
        </Menu>
      )
    }
    render(<Radios />)
    fireEvent.click(trigger())
    expect(screen.getByRole('group', { name: 'Address space' })).toBeTruthy()
    const radios = screen.getAllByRole('menuitemradio')
    expect(radios.map(r => [r.textContent, r.getAttribute('aria-checked')])).toEqual([['A1', 'true'], ['R1C1', 'false']])
    key(radios[1]!, 'Enter')
    expect(seen).toEqual(['r1c1'])
    expect(screen.queryByRole('menu')).toBeNull()
    fireEvent.click(trigger())
    expect(screen.getAllByRole('menuitemradio').map(r => r.getAttribute('aria-checked'))).toEqual(['false', 'true'])
  })

  it('disabled items are skipped by arrow keys and do not fire', () => {
    const onSelect = vi.fn()
    render(
      <Menu label="Actions" trigger={props => <button type="button" {...props}>Open</button>}>
        <MenuItem onSelect={() => undefined}>One</MenuItem>
        <MenuItem onSelect={onSelect} disabled>Two</MenuItem>
        <MenuItem onSelect={() => undefined}>Three</MenuItem>
      </Menu>,
    )
    fireEvent.click(trigger())
    const one = screen.getByRole('menuitem', { name: 'One' })
    key(one, 'ArrowDown')
    expect(document.activeElement).toBe(screen.getByRole('menuitem', { name: 'Three' }))
    const two = screen.getByRole('menuitem', { name: 'Two' })
    key(two, 'Enter')
    fireEvent.click(two)
    expect(onSelect).not.toHaveBeenCalled()
    expect(screen.getByRole('menu')).toBeTruthy()
  })

  it('outside pointerdown closes without firing', () => {
    const onA = vi.fn()
    render(<><Fixture onA={onA} /><p>elsewhere</p></>)
    fireEvent.click(trigger())
    fireEvent.pointerDown(screen.getByRole('menu'))
    expect(screen.getByRole('menu')).toBeTruthy()
    fireEvent.pointerDown(screen.getByText('elsewhere'))
    expect(screen.queryByRole('menu')).toBeNull()
    expect(onA).not.toHaveBeenCalled()
  })

  it('aligns to the trigger edge and carries the popover panel classes', () => {
    render(<Fixture align="start" />)
    fireEvent.click(trigger())
    const cls = screen.getByRole('menu').className.split(' ')
    expect(cls).toContain('ov:left-0')
    expect(cls).not.toContain('ov:right-0')
    expect(cls).toContain('ov:shadow-popover')
    expect(cls).toContain('ov:rounded-panel')
    cleanup()
    render(<Fixture />)
    fireEvent.click(trigger())
    expect(screen.getByRole('menu').className.split(' ')).toContain('ov:right-0')
  })

  it('the panel slides left to stay inside the viewport', () => {
    render(<Fixture />)
    const proto = HTMLElement.prototype, original = proto.getBoundingClientRect
    proto.getBoundingClientRect = function (this: HTMLElement) {
      return this.getAttribute('role') === 'menu' ? new DOMRect(window.innerWidth - 40, 10, 100, 50) : original.call(this)
    }
    try {
      fireEvent.click(trigger())
      expect(screen.getByRole('menu').style.transform).toBe('translateX(-60px)')
    } finally { proto.getBoundingClientRect = original }
  })
})

describe('Menu stage 4 additions (opt-in)', () => {
  it('MenuCheckboxItem exposes menuitemcheckbox with aria-checked, draws a check when on, toggles, closes and refocuses', () => {
    const seen: boolean[] = []
    function Checks() {
      const [on, setOn] = useState(false)
      return (
        <Menu label="More" trigger={props => <button type="button" {...props}>Open</button>}>
          <MenuCheckboxItem checked={on} onCheckedChange={next => { seen.push(next); setOn(next) }}>Notes</MenuCheckboxItem>
        </Menu>
      )
    }
    render(<Checks />)
    fireEvent.click(trigger())
    let item = screen.getByRole('menuitemcheckbox', { name: 'Notes' })
    expect(item.getAttribute('aria-checked')).toBe('false')
    expect(item.querySelector('svg[data-icon="check"]')).toBeNull()
    key(item, 'Enter')
    expect(seen).toEqual([true])
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).toBe(trigger())
    fireEvent.click(trigger())
    item = screen.getByRole('menuitemcheckbox', { name: 'Notes' })
    expect(item.getAttribute('aria-checked')).toBe('true')
    const check = item.querySelector('svg[data-icon="check"]')
    expect(check).not.toBeNull()
    expect(check!.getAttribute('width')).toBe('14')
    expect((check!.closest('span') ?? check!).getAttribute('class')?.split(' ')).toContain('ov:ml-auto')
    fireEvent.click(item)
    expect(seen).toEqual([true, false])
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).toBe(trigger())
  })

  it('focusableWhenDisabled: the item is aria-disabled, arrows reach it, Enter and click do not fire and the menu stays open', () => {
    const onTwo = vi.fn(), onCheck = vi.fn()
    render(
      <Menu label="Actions" trigger={props => <button type="button" {...props}>Open</button>}>
        <MenuItem onSelect={() => undefined}>One</MenuItem>
        <MenuItem onSelect={onTwo} disabled focusableWhenDisabled>Two</MenuItem>
        <MenuCheckboxItem checked={false} onCheckedChange={onCheck} disabled focusableWhenDisabled>Three</MenuCheckboxItem>
      </Menu>,
    )
    fireEvent.click(trigger())
    const one = screen.getByRole('menuitem', { name: 'One' }), two = screen.getByRole('menuitem', { name: 'Two' })
    const three = screen.getByRole('menuitemcheckbox', { name: 'Three' })
    for (const el of [two, three]) {
      expect(el.getAttribute('aria-disabled')).toBe('true')
      expect(el.hasAttribute('disabled')).toBe(false)
    }
    key(one, 'ArrowDown')
    expect(document.activeElement).toBe(two)
    key(two, 'Enter')
    key(two, ' ')
    fireEvent.click(two)
    key(two, 'ArrowDown')
    expect(document.activeElement).toBe(three)
    key(three, 'Enter')
    fireEvent.click(three)
    expect(onTwo).not.toHaveBeenCalled()
    expect(onCheck).not.toHaveBeenCalled()
    expect(screen.getByRole('menu')).toBeTruthy()
  })

  it('keepFocus: activating closes without moving focus to the trigger', () => {
    const onSelect = vi.fn()
    render(
      <Menu label="Actions" trigger={props => <button type="button" {...props}>Open</button>}>
        <MenuItem onSelect={onSelect} keepFocus>Start</MenuItem>
      </Menu>,
    )
    fireEvent.click(trigger())
    key(screen.getByRole('menuitem', { name: 'Start' }), 'Enter')
    expect(onSelect).toHaveBeenCalledTimes(1)
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).not.toBe(trigger())
  })

  it('refocusOnOutside: an outside pointerdown closes and focuses the trigger; without it focus is not moved', () => {
    function Outside({ refocus }: { refocus?: boolean }) {
      return (
        <>
          <Menu label="Actions" refocusOnOutside={refocus} trigger={props => <button type="button" {...props}>Open</button>}>
            <MenuItem onSelect={() => undefined}>Alpha</MenuItem>
          </Menu>
          <p>elsewhere</p>
        </>
      )
    }
    render(<Outside refocus />)
    fireEvent.click(trigger())
    expect(document.activeElement).toBe(screen.getByRole('menuitem', { name: 'Alpha' }))
    fireEvent.pointerDown(screen.getByText('elsewhere'))
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).toBe(trigger())
    cleanup()
    render(<Outside />)
    fireEvent.click(trigger())
    const alpha = screen.getByRole('menuitem', { name: 'Alpha' })
    expect(document.activeElement).toBe(alpha)
    fireEvent.pointerDown(screen.getByText('elsewhere'))
    expect(screen.queryByRole('menu')).toBeNull()
    expect(document.activeElement).not.toBe(trigger())
  })

  it('touch: every row carries ov:min-h-11 and no coarse-only floor', () => {
    function Rows({ touch }: { touch?: boolean }) {
      return (
        <Menu label="Actions" touch={touch} trigger={props => <button type="button" {...props}>Open</button>}>
          <MenuItem onSelect={() => undefined}>Alpha</MenuItem>
          <MenuCheckboxItem checked onCheckedChange={() => undefined}>Beta</MenuCheckboxItem>
          <MenuRadioGroup label="Pick" value="a" onChange={() => undefined} options={[{ value: 'a', label: 'A' }]} />
        </Menu>
      )
    }
    render(<Rows touch />)
    fireEvent.click(trigger())
    const rows = [...screen.getByRole('menu').querySelectorAll<HTMLElement>('[role^=menuitem]')]
    expect(rows).toHaveLength(3)
    for (const row of rows) {
      const cls = row.className.split(' ')
      expect(cls).toContain('ov:min-h-11')
      expect(cls).not.toContain('ov:coarse:min-h-11')
      expect(cls).not.toContain('ov:coarse:min-w-11')
    }
    cleanup()
    render(<Rows />)
    fireEvent.click(trigger())
    for (const row of [...screen.getByRole('menu').querySelectorAll<HTMLElement>('[role^=menuitem]')]) {
      const cls = row.className.split(' ')
      expect(cls).not.toContain('ov:min-h-11')
      expect(cls).toContain('ov:coarse:min-h-11')
    }
  })
})

describe('Menu vertical placement (mocked rects; the viewport is window.innerHeight)', () => {
  const VIEW = window.innerHeight
  /** Opens the fixture with the trigger at [top, bottom] and a panel of the given natural height. */
  function open(top: number, bottom: number, height: number) {
    render(<Fixture />)
    const proto = HTMLElement.prototype, original = proto.getBoundingClientRect
    proto.getBoundingClientRect = function (this: HTMLElement) {
      if (this.getAttribute('role') === 'menu') return new DOMRect(10, bottom + 4, 100, height)
      return this === trigger() ? new DOMRect(10, top, 60, bottom - top) : original.call(this)
    }
    try { fireEvent.click(trigger()) } finally { proto.getBoundingClientRect = original }
    const menu = screen.getByRole('menu')
    return { menu, classes: menu.className.split(' ') }
  }

  it('opens below, unbounded, when it fits', () => {
    const { menu, classes } = open(100, 130, 200)
    expect(classes).toContain('ov:top-full')
    expect(classes).not.toContain('ov:bottom-full')
    expect(menu.style.maxHeight).toBe('')
    expect(menu.style.overflowY).toBe('')
  })

  it('flips above when it does not fit below and there is more room above', () => {
    const { menu, classes } = open(600, 630, 300)
    expect(classes).toContain('ov:bottom-full')
    expect(classes).not.toContain('ov:top-full')
    expect(menu.style.maxHeight).toBe('')
  })

  it('stays below when it does not fit but below has more room; the panel is bounded to that room and scrolls', () => {
    const { menu, classes } = open(100, 130, 900)
    expect(classes).toContain('ov:top-full')
    const room = VIEW - 130 - 8
    expect(menu.style.maxHeight).toBe(`${room}px`)
    expect(menu.style.overflowY).toBe('auto')
    expect(130 + 4 + room).toBeLessThanOrEqual(VIEW)
  })

  it('neither side fits: it takes the larger side, bounded to that room minus 8, inside the viewport', () => {
    const above = open(450, 480, 2000)
    expect(above.classes).toContain('ov:bottom-full')
    const room = 450 - 8
    expect(above.menu.style.maxHeight).toBe(`${room}px`)
    expect(above.menu.style.overflowY).toBe('auto')
    expect(450 - 4 - room).toBeGreaterThanOrEqual(0)
    cleanup()
    const below = open(300, 330, 2000)
    expect(below.classes).toContain('ov:top-full')
    expect(below.menu.style.maxHeight).toBe(`${VIEW - 330 - 8}px`)
    expect(330 + 4 + (VIEW - 330 - 8)).toBeLessThanOrEqual(VIEW)
  })
})

describe('useRovingFocus', () => {
  function Strip({ loop }: { loop?: boolean }) {
    const ref = useRef<HTMLDivElement | null>(null)
    const onKeyDown = useRovingFocus(ref, { selector: '[data-item]', orientation: 'horizontal', loop })
    return (
      <div ref={ref} onKeyDown={onKeyDown}>
        <button data-item>One</button>
        <button>Plain</button>
        <button data-item>Two</button>
        <button data-item disabled>Off</button>
        <button data-item>Three</button>
      </div>
    )
  }

  it('horizontal: ArrowRight/ArrowLeft/Home/End move focus among selector matches, looping', () => {
    render(<Strip />)
    const [one, two, three] = ['One', 'Two', 'Three'].map(name => screen.getByRole('button', { name }))
    one!.focus()
    key(one!, 'ArrowRight')
    expect(document.activeElement).toBe(two)
    key(two!, 'ArrowRight')
    expect(document.activeElement).toBe(three)
    key(three!, 'ArrowRight')
    expect(document.activeElement).toBe(one)
    key(one!, 'ArrowLeft')
    expect(document.activeElement).toBe(three)
    key(three!, 'Home')
    expect(document.activeElement).toBe(one)
    key(one!, 'End')
    expect(document.activeElement).toBe(three)
    key(three!, 'ArrowDown')
    expect(document.activeElement).toBe(three)
  })

  it('without loop it stops at the ends', () => {
    render(<Strip loop={false} />)
    const [one, three] = ['One', 'Three'].map(name => screen.getByRole('button', { name }))
    three!.focus()
    key(three!, 'ArrowRight')
    expect(document.activeElement).toBe(three)
    one!.focus()
    key(one!, 'ArrowLeft')
    expect(document.activeElement).toBe(one)
  })
})
