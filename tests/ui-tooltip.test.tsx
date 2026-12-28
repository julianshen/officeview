/**
 * Precision Paper `ov-tooltip`: a control's title as an ink card, with its
 * aria-keyshortcuts on a mono line. The card is decoration; the title stays
 * in the DOM except while the card shows.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render } from '@testing-library/react'
import { useRef } from 'react'
import { useTooltips } from '../src/components/ui/tooltip'

function Host({ mounted = true }: { mounted?: boolean }) {
  const ref = useRef<HTMLDivElement | null>(null)
  useTooltips(ref)
  return (
    <div data-ov-theme-root="">
      <div ref={ref}>
        {mounted && <button type="button" aria-label="Find" title="Find in document" aria-keyshortcuts="Control+F Meta+F">F</button>}
        <button type="button" aria-label="Print" title="Print">P</button>
        <span data-testid="bare" title="Only a title" />
      </div>
    </div>
  )
}
function Toggle({ open }: { open: boolean }) {
  const ref = useRef<HTMLButtonElement | null>(null)
  useTooltips(ref)
  const name = `${open ? 'Collapse' : 'Expand'} East`
  return <button ref={ref} type="button" aria-label={name} title={name} />
}
const card = () => document.querySelector<HTMLElement>('[data-officeview-ui=tooltip]')

beforeEach(() => vi.useFakeTimers())
afterEach(() => { cleanup(); vi.useRealTimers() })

describe('useTooltips', () => {
  it('hover shows the card after a delay, with the shortcut line; the title is set aside meanwhile and restored after', () => {
    const ui = render(<Host />)
    const find = ui.getByRole('button', { name: 'Find' })
    fireEvent.pointerOver(find, { pointerType: 'mouse' })
    expect(card()).toBeNull()
    expect(find.getAttribute('title')).toBe('Find in document')
    vi.advanceTimersByTime(400)
    const tip = card()!
    expect(tip.getAttribute('aria-hidden')).toBe('true')
    expect([...tip.children].map((c) => c.textContent)).toEqual(['Find in document', 'Ctrl + F  /  ⌘ + F'])
    expect(tip.className.split(' ')).toEqual(expect.arrayContaining(['ov:bg-text', 'ov:text-surface', 'ov:pointer-events-none', 'ov:fixed']))
    expect(tip.children[1].className).toContain('ov:font-(family-name:--ov-font-mono)')
    expect(tip.parentElement).toBe(ui.container.querySelector('[data-ov-theme-root]'))
    // no native tooltip beside the card; the name is the aria-label throughout
    expect(find.hasAttribute('title')).toBe(false)
    expect(ui.getByRole('button', { name: 'Find' })).toBe(find)
    fireEvent.pointerOut(find, { pointerType: 'mouse' })
    expect(card()).toBeNull()
    expect(find.getAttribute('title')).toBe('Find in document')
    expect(find.hasAttribute('data-ov-title')).toBe(false)
  })

  it('focus on a control whose card already shows from hover keeps the card', () => {
    const ui = render(<Host />)
    const print = ui.getByRole('button', { name: 'Print' })
    fireEvent.pointerOver(print, { pointerType: 'mouse' })
    vi.advanceTimersByTime(400)
    vi.spyOn(print, 'matches').mockReturnValue(true)
    fireEvent.focusIn(print)
    expect(card()!.textContent).toBe('Print')
    expect(print.hasAttribute('title')).toBe(false)
  })

  it('a control renamed while its card shows gets a card with the new title, which is the one restored', async () => {
    const toggle = (open: boolean) => <div data-ov-theme-root=""><Toggle open={open} /></div>
    const ui = render(toggle(true))
    const button = ui.getByRole('button')
    fireEvent.pointerOver(button, { pointerType: 'mouse' })
    vi.advanceTimersByTime(400)
    expect(card()!.textContent).toBe('Collapse East')
    ui.rerender(toggle(false))
    await Promise.resolve()
    expect([...document.querySelectorAll('[data-officeview-ui=tooltip]')].map((c) => c.textContent)).toEqual(['Expand East'])
    expect(button.hasAttribute('title')).toBe(false)
    fireEvent.pointerOut(button, { pointerType: 'mouse' })
    expect(card()).toBeNull()
    expect(button.getAttribute('title')).toBe('Expand East')
    // The card is gone: a later rename shows none.
    ui.rerender(toggle(true))
    await Promise.resolve()
    expect(card()).toBeNull()
    expect(button.getAttribute('title')).toBe('Collapse East')
  })

  it('leaving before the delay shows nothing; a press, Escape and blur hide it', () => {
    const ui = render(<Host />)
    const print = ui.getByRole('button', { name: 'Print' })
    fireEvent.pointerOver(print, { pointerType: 'mouse' })
    fireEvent.pointerOut(print, { pointerType: 'mouse' })
    vi.advanceTimersByTime(1000)
    expect(card()).toBeNull()
    for (const dismiss of [() => fireEvent.pointerDown(print), () => fireEvent.keyDown(print, { key: 'Escape' }), () => fireEvent.focusOut(print)]) {
      fireEvent.pointerOver(print, { pointerType: 'mouse' })
      vi.advanceTimersByTime(400)
      expect(card()!.textContent).toBe('Print')
      dismiss()
      expect(card()).toBeNull()
      expect(print.getAttribute('title')).toBe('Print')
      fireEvent.pointerOut(print, { pointerType: 'mouse' })
    }
  })

  it('touch shows none, and a control whose only name is its title keeps the native tooltip', () => {
    const ui = render(<Host />)
    fireEvent.pointerOver(ui.getByRole('button', { name: 'Print' }), { pointerType: 'touch' })
    vi.advanceTimersByTime(1000)
    expect(card()).toBeNull()
    const bare = ui.getByTestId('bare')
    fireEvent.pointerOver(bare, { pointerType: 'mouse' })
    vi.advanceTimersByTime(1000)
    expect(card()).toBeNull()
    expect(bare.getAttribute('title')).toBe('Only a title')
  })

  it('unmounting the viewer removes the card and restores the title', () => {
    const ui = render(<Host />)
    const print = ui.getByRole('button', { name: 'Print' })
    fireEvent.pointerOver(print, { pointerType: 'mouse' })
    vi.advanceTimersByTime(400)
    expect(card()).not.toBeNull()
    const root = ui.container.querySelector('[data-ov-theme-root]')!
    ui.unmount()
    expect(root.querySelector('[data-officeview-ui=tooltip]')).toBeNull()
    expect(print.getAttribute('title')).toBe('Print')
  })
})
