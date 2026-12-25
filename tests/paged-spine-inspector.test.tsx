/**
 * Precision Paper stage 3: the spine (page thumbnails) and the Find inspector,
 * on the kit. jsdom: structure, state, keyboard and the copy-off text rule;
 * geometry and painting are in tests/browser/paged-spine-inspector.spec.ts.
 */
import { afterEach, describe, expect, it, vi } from 'vitest'
import { cleanup, fireEvent, render, within } from '@testing-library/react'
import type { Paintable } from '../src/render/paint'
import type { SearchMatch } from '../src/core/search'
import { Spine } from '../src/components/paged/Spine'
import { FindInspector } from '../src/components/paged/FindInspector'
import { SPINE_PANE_PX, spineState } from '../src/components/paged/metrics'

afterEach(cleanup)

const pages = (n: number): Paintable[] => Array.from({ length: n }, () => ({ spec: { widthPx: 800, heightPx: 1000 } as Paintable['spec'], paint: vi.fn() }))
const match = (pageIndex: number, start = 0): SearchMatch => ({ pageIndex, lineIndex: 0, start, end: start + 3, rects: [] })

describe('spineState', () => {
  it('docks from 1280 px, shows nothing below it until asked, and never shows in a compact pane', () => {
    expect(spineState(SPINE_PANE_PX, false, null)).toEqual({ shown: true, docked: true })
    expect(spineState(SPINE_PANE_PX - 1, false, null)).toEqual({ shown: false, docked: false })
    // the reader's toggle: closed on a wide pane, an overlay on a narrow one
    expect(spineState(1600, false, false)).toEqual({ shown: false, docked: false })
    expect(spineState(900, false, true)).toEqual({ shown: true, docked: false })
    expect(spineState(1600, true, true)).toEqual({ shown: false, docked: false })
  })
})

describe('Spine', () => {
  it('is a navigation landmark of one button per page; the page in view is aria-current and a click goes to its page', () => {
    const onGo = vi.fn()
    const ui = render(<Spine pages={pages(3)} kind="document" current={2} onGo={onGo} />)
    const nav = ui.getByRole('navigation', { name: 'Pages' })
    const items = within(nav).getAllByRole('button')
    expect(items.map((b) => b.getAttribute('aria-label'))).toEqual(['Page 1', 'Page 2', 'Page 3'])
    expect(items.map((b) => b.getAttribute('aria-current'))).toEqual([null, 'page', null])
    fireEvent.click(items[2])
    expect(onGo).toHaveBeenCalledWith(2)
    // a thumbnail is a canvas at the page's aspect; the spine holds no document text
    const canvas = items[0].querySelector('canvas')!
    expect([canvas.style.width, canvas.style.height]).toEqual(['132px', '165px'])
    expect(canvas.getAttribute('aria-hidden')).toBe('true')
    expect(nav.textContent).toBe('Pages123')
  })

  it('thumbnails are painted again from another document\'s pages, and from the same pages re-made (issue #238)', async () => {
    const settle = async () => { for (let i = 0; i < 30; i++) await new Promise((r) => setTimeout(r, 20)) }
    const a = pages(2), b = pages(2)
    const ui = render(<Spine pages={a} kind="document" current={1} onGo={() => {}} />)
    await settle()
    expect(a.map((p) => (p.paint as ReturnType<typeof vi.fn>).mock.calls.length)).toEqual([1, 1])
    const canvases = [...ui.container.querySelectorAll('canvas')]
    // React keeps the canvases (same keys): they must not count as painted for the new pages
    ui.rerender(<Spine pages={b} kind="document" current={1} onGo={() => {}} />)
    await settle()
    expect([...ui.container.querySelectorAll('canvas')]).toEqual(canvases)
    expect(b.map((p) => (p.paint as ReturnType<typeof vi.fn>).mock.calls.length)).toEqual([1, 1])
    // the same pages re-rendering paint nothing more
    ui.rerender(<Spine pages={b} kind="document" current={2} onGo={() => {}} />)
    await settle()
    expect(b.map((p) => (p.paint as ReturnType<typeof vi.fn>).mock.calls.length)).toEqual([1, 1])
  })

  it('says Slides for a deck, and its arrow keys, Home and End move between thumbnails', () => {
    const ui = render(<Spine pages={pages(3)} kind="slides" current={1} onGo={() => {}} />)
    const nav = ui.getByRole('navigation', { name: 'Slides' })
    const items = within(nav).getAllByRole('button')
    expect(items[0].getAttribute('aria-label')).toBe('Slide 1')
    items[0].focus()
    fireEvent.keyDown(items[0], { key: 'ArrowDown' })
    expect(document.activeElement).toBe(items[1])
    fireEvent.keyDown(items[1], { key: 'End' })
    expect(document.activeElement).toBe(items[2])
    fireEvent.keyDown(items[2], { key: 'ArrowDown' })
    expect(document.activeElement).toBe(items[2])
    fireEvent.keyDown(items[2], { key: 'Home' })
    expect(document.activeElement).toBe(items[0])
  })

  it('an overlay spine closes on Escape; a docked one leaves Escape alone', () => {
    const onEscape = vi.fn()
    const ui = render(<Spine pages={pages(2)} kind="document" current={1} onGo={() => {}} overlay onEscape={onEscape} />)
    const nav = ui.getByRole('navigation')
    expect(nav.hasAttribute('data-overlay')).toBe(true)
    expect(nav.className.split(' ')).toEqual(expect.arrayContaining(['ov:absolute', 'ov:bg-surface', 'ov:shadow-popover']))
    fireEvent.keyDown(within(nav).getAllByRole('button')[0], { key: 'Escape' })
    expect(onEscape).toHaveBeenCalledTimes(1)
    ui.unmount()
    const docked = render(<Spine pages={pages(2)} kind="document" current={1} onGo={() => {}} />)
    expect(docked.getByRole('navigation').hasAttribute('data-overlay')).toBe(false)
    expect(fireEvent.keyDown(docked.getAllByRole('button')[0], { key: 'Escape' })).toBe(true)
  })
})

describe('FindInspector', () => {
  const base = { top: 68, kind: 'document' as const, active: 1, indexing: false, onPick() {}, onPrev() {}, onNext() {}, onClose() {} }

  it('lists the matches by page with their line of text, marks the active one, and steps with Previous and the primary Next', () => {
    const onPick = vi.fn(), onPrev = vi.fn(), onNext = vi.fn()
    const ui = render(<FindInspector {...base} matches={[match(0, 4), match(2, 0)]} snippet={(m) => (m.pageIndex === 0 ? 'The revenue grew' : 'Revenue by region')} onPick={onPick} onPrev={onPrev} onNext={onNext} />)
    const card = ui.getByRole('region', { name: 'Find results' })
    expect(card.className.split(' ')).toEqual(expect.arrayContaining(['ov:accent-rule', 'ov:w-[min(344px,calc(100%-24px))]', 'ov:absolute', 'ov:right-3']))
    expect(card.style.top).toBe('68px')
    expect(within(card).getByTestId('officeview-find-count').textContent).toBe('2 matches')
    const rows = within(card).getAllByRole('listitem').map((li) => li.querySelector('button')!)
    expect(rows.map((r) => r.textContent)).toEqual(['p.1The revenue grew', 'p.3Revenue by region'])
    expect(rows.map((r) => r.getAttribute('aria-current'))).toEqual([null, 'true'])
    fireEvent.click(rows[0])
    expect(onPick).toHaveBeenCalledWith(0)
    fireEvent.click(within(card).getByRole('button', { name: 'Previous' }))
    fireEvent.click(within(card).getByRole('button', { name: 'Next' }))
    expect([onPrev.mock.calls.length, onNext.mock.calls.length]).toEqual([1, 1])
    expect(within(card).getByRole('button', { name: 'Next' }).className.split(' ')).toContain('ov:bg-accent')
    expect(within(card).getByRole('button', { name: 'Previous' }).className.split(' ')).not.toContain('ov:bg-accent')
  })

  it('with copy off (no snippet) a match reads by page and ordinal: no document text reaches the DOM', () => {
    const ui = render(<FindInspector {...base} kind="slides" matches={[match(0), match(0), match(4)]} />)
    const rows = ui.getAllByRole('listitem').map((li) => li.textContent)
    expect(rows).toEqual(['s.1Slide 1, match 1', 's.1Slide 1, match 2', 's.5Slide 5, match 1'])
  })

  it('Escape and the close button close it; no matches and indexing say so and disable the steps', () => {
    const onClose = vi.fn()
    const ui = render(<FindInspector {...base} matches={[]} active={-1} onClose={onClose} />)
    const card = ui.getByRole('region', { name: 'Find results' })
    expect(within(card).getByTestId('officeview-find-count').textContent).toBe('No matches')
    expect(within(card).queryByRole('list')).toBeNull()
    for (const name of ['Previous', 'Next']) expect((within(card).getByRole('button', { name }) as HTMLButtonElement).disabled).toBe(true)
    fireEvent.keyDown(card, { key: 'Escape' })
    fireEvent.click(within(card).getByRole('button', { name: 'Close Find results' }))
    expect(onClose).toHaveBeenCalledTimes(2)
    ui.rerender(<FindInspector {...base} matches={[]} active={-1} indexing />)
    expect(ui.getByTestId('officeview-find-count').textContent).toBe('Indexing…')
  })

  it('a long result list renders a window around the active match', () => {
    const many = Array.from({ length: 400 }, (_, i) => match(i))
    const ui = render(<FindInspector {...base} matches={many} active={200} />)
    const rows = ui.getAllByRole('listitem')
    expect(rows).toHaveLength(50)
    expect(rows[0].textContent).toBe('p.176Page 176, match 1')
    expect(ui.getByTestId('officeview-find-count').textContent).toBe('400 matches')
    expect(ui.container.querySelector('[aria-current=true]')!.textContent).toBe('p.201Page 201, match 1')
  })
})
