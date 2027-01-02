import { describe, test, expect, vi, beforeEach } from 'vitest'
import { render, waitFor, fireEvent } from '@testing-library/react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import { buildDocx } from '../src/testdata/ooxml-builders'
import { LONG_PRESS_MS } from '../src/components/paged/touchSelect'

const writeText = vi.fn().mockResolvedValue(undefined)
beforeEach(() => {
  writeText.mockClear()
  Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true })
})

async function mount(props: { allowCopy?: boolean; showSearch?: boolean } = {}) {
  const doc = await parseDocx(await OfficePackage.load(await buildDocx([
    { runs: [{ text: 'alpha beta gamma' }] },
    { runs: [{ text: 'second line of text' }] },
  ])))
  const utils = render(<OfficeDoc document={doc} {...props} />)
  await waitFor(() => expect(utils.container.querySelectorAll('canvas').length).toBeGreaterThan(0))
  // The lazy chrome (which owns touch selection) is in once its toolbar is.
  await waitFor(() => expect(utils.container.querySelector('[role="toolbar"]')).toBeTruthy())
  // jsdom gives canvases no layout: a real box at the page's natural width makes hit testing deterministic.
  const canvas = utils.container.querySelector('canvas') as HTMLCanvasElement
  canvas.getBoundingClientRect = () =>
    ({ left: 0, top: 0, width: 816, height: 1056, right: 816, bottom: 1056, x: 0, y: 0, toJSON: () => ({}) }) as DOMRect
  return { ...utils, canvas }
}

const touch = (pointerId: number, clientX: number, clientY: number) => ({ pointerId, pointerType: 'touch', clientX, clientY, button: 0, bubbles: true, isPrimary: true })
const handles = (c: HTMLElement) => c.querySelectorAll('[data-officeview-ui="selection-handle"]')
const loupe = (c: HTMLElement) => c.querySelector('[data-officeview-ui="selection-loupe"]')
const bubble = (c: HTMLElement) => c.querySelector('[data-officeview-ui="selection-copy"]') as HTMLElement | null
const hold = () => new Promise((r) => setTimeout(r, LONG_PRESS_MS + 80))
/** Presses and holds inside "beta" (chars 6..10 of the first line). */
async function holdBeta(canvas: HTMLCanvasElement, container: HTMLElement) {
  fireEvent.pointerDown(canvas, touch(1, 160, 104))
  await hold()
  await waitFor(() => expect(loupe(container)).toBeTruthy())
}
async function copied(container: HTMLElement): Promise<string> {
  fireEvent.click(bubble(container)!)
  await waitFor(() => expect(writeText).toHaveBeenCalled())
  return writeText.mock.calls[writeText.mock.calls.length - 1][0] as string
}

describe('<OfficeDoc> text selection by touch', () => {
  test('press and hold selects the word, with the loupe; release leaves two handles and a Copy button', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    expect(loupe(container)).toBeNull()
    expect(bubble(container)?.textContent).toBe('Copy')
    expect(await copied(container)).toBe('beta')
    await waitFor(() => expect(bubble(container)?.getAttribute('data-state')).toBe('copied'))
  })

  test('dragging after the hold grows the selection from the word, forwards and backwards', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerMove(canvas, touch(1, 700, 104))
    fireEvent.pointerUp(canvas, touch(1, 700, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    expect(await copied(container)).toBe('beta gamma')

    const again = await mount()
    await holdBeta(again.canvas, again.container)
    fireEvent.pointerMove(again.canvas, touch(1, 10, 104))
    fireEvent.pointerUp(again.canvas, touch(1, 10, 104))
    await waitFor(() => expect(handles(again.container)).toHaveLength(2))
    expect(await copied(again.container)).toBe('alpha beta')
  })

  test('a held selection cancels the touchmove, so the page does not scroll under the finger; a plain swipe is left alone', async () => {
    const { container, canvas } = await mount()
    const swipe = new Event('touchmove', { bubbles: true, cancelable: true })
    fireEvent.pointerDown(canvas, touch(1, 160, 104))
    fireEvent.pointerMove(canvas, touch(1, 160, 60))
    canvas.dispatchEvent(swipe)
    expect(swipe.defaultPrevented).toBe(false)
    fireEvent.pointerCancel(canvas, touch(1, 160, 60))
    await hold()
    // The finger moved before the hold: nothing was selected.
    expect(handles(container)).toHaveLength(0)
    expect(loupe(container)).toBeNull()

    await holdBeta(canvas, container)
    const drag = new Event('touchmove', { bubbles: true, cancelable: true })
    canvas.dispatchEvent(drag)
    expect(drag.defaultPrevented).toBe(true)
  })

  test('a finger dragged across text without a hold selects nothing', async () => {
    const { container, canvas } = await mount()
    fireEvent.pointerDown(canvas, touch(1, 100, 104))
    fireEvent.pointerMove(canvas, touch(1, 260, 104))
    fireEvent.pointerUp(canvas, touch(1, 260, 104))
    await new Promise((r) => setTimeout(r, 50))
    expect(container.querySelector('[data-testid="officeview-copy-selection"]:not(:disabled)')).toBeNull()
    expect(handles(container)).toHaveLength(0)
  })

  test('a hold on blank page selects nothing', async () => {
    const { container, canvas } = await mount()
    fireEvent.pointerDown(canvas, touch(1, 400, 900))
    await hold()
    fireEvent.pointerUp(canvas, touch(1, 400, 900))
    expect(handles(container)).toHaveLength(0)
    expect(loupe(container)).toBeNull()
  })

  test('a second finger before the hold is a pinch, not a selection', async () => {
    const { container, canvas } = await mount()
    fireEvent.pointerDown(canvas, touch(1, 160, 104))
    fireEvent.pointerDown(canvas, touch(2, 300, 300))
    await hold()
    expect(handles(container)).toHaveLength(0)
    expect(loupe(container)).toBeNull()
  })

  test('dragging a handle moves that end and shows the loupe; the other end stays', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    const end = container.querySelector('[data-officeview-ui="selection-handle"][data-side="end"]') as HTMLElement
    // The knob hangs under the line: the grab keeps the caret on the line, so a move straight right stays on it.
    fireEvent.pointerDown(end, touch(3, 200, 130))
    expect(loupe(container)).toBeTruthy()
    expect(bubble(container)).toBeNull()
    fireEvent.pointerMove(end, touch(3, 700, 130))
    fireEvent.pointerUp(end, touch(3, 700, 130))
    await waitFor(() => expect(bubble(container)).toBeTruthy())
    expect(loupe(container)).toBeNull()
    expect(await copied(container)).toBe('beta gamma')

    // The start handle, dragged past the end, carries on as the end.
    const start = container.querySelector('[data-officeview-ui="selection-handle"][data-side="start"]') as HTMLElement
    fireEvent.pointerDown(start, touch(4, 160, 130))
    fireEvent.pointerMove(start, touch(4, 10, 130))
    fireEvent.pointerUp(start, touch(4, 10, 130))
    await waitFor(() => expect(bubble(container)).toBeTruthy())
    expect(await copied(container)).toBe('alpha beta gamma')
  })

  test('a tap outside the viewer puts the selection away; its own toolbar and a scroll of the page around it do not', async () => {
    const { container, canvas } = await mount()
    const scroller = container.querySelector('[data-officeview-root]') as HTMLElement
    const toolbar = container.querySelector('[role="toolbar"]') as HTMLElement
    // The toolbar belongs to the viewer: it is inside the element the selection treats as its own.
    expect(scroller.parentElement!.contains(toolbar)).toBe(true)
    const beside = document.createElement('p')
    document.body.appendChild(beside)
    try {
      await holdBeta(canvas, container)
      fireEvent.pointerUp(canvas, touch(1, 160, 104))
      await waitFor(() => expect(handles(container)).toHaveLength(2))
      // The viewer's toolbar: its Copy acts on the selection.
      fireEvent.pointerDown(toolbar, touch(2, 20, 20))
      fireEvent.pointerUp(toolbar, touch(2, 20, 20))
      // A finger that scrolls the page the viewer sits in.
      fireEvent.pointerDown(beside, touch(3, 20, 700))
      fireEvent.pointerUp(beside, touch(3, 20, 500))
      await new Promise((r) => setTimeout(r, 30))
      expect(handles(container)).toHaveLength(2)
      fireEvent.pointerDown(beside, touch(4, 20, 700))
      fireEvent.pointerUp(beside, touch(4, 22, 701))
      await waitFor(() => expect(handles(container)).toHaveLength(0))
      expect(bubble(container)).toBeNull()
    } finally { beside.remove() }
  })

  test('Escape during a handle drag clears the selection and ends the drag: a later move does not bring it back', async () => {
    const { container, canvas } = await mount()
    const region = container.querySelector('[data-officeview-root]') as HTMLElement
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    const end = container.querySelector('[data-officeview-ui="selection-handle"][data-side="end"]') as HTMLElement
    fireEvent.pointerDown(end, touch(3, 200, 130))
    fireEvent.pointerMove(end, touch(3, 300, 130))
    expect(loupe(container)).toBeTruthy()
    fireEvent.keyDown(region, { key: 'Escape' })
    await waitFor(() => expect(handles(container)).toHaveLength(0))
    expect(loupe(container)).toBeNull()
    // The drag is over: the held touchmove is no longer cancelled, so the page scrolls again.
    const swipe = new Event('touchmove', { bubbles: true, cancelable: true })
    canvas.dispatchEvent(swipe)
    expect(swipe.defaultPrevented).toBe(false)
  })

  test('a mouse pressed on a handle left by a finger starts no drag: the handles go and nothing stays held', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    const end = container.querySelector('[data-officeview-ui="selection-handle"][data-side="end"]') as HTMLElement
    fireEvent.pointerDown(end, { ...touch(6, 200, 130), pointerType: 'mouse' })
    await waitFor(() => expect(handles(container)).toHaveLength(0))
    expect(loupe(container)).toBeNull()
    const swipe = new Event('touchmove', { bubbles: true, cancelable: true })
    canvas.dispatchEvent(swipe)
    expect(swipe.defaultPrevented).toBe(false)
  })

  test('the menu by the selection: Select all takes the whole document, and Copy then copies it', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(bubble(container)).toBeTruthy())
    const menu = container.querySelector('[data-officeview-ui="selection-menu"]') as HTMLElement
    expect(menu.getAttribute('role')).toBe('toolbar')
    expect(menu.getAttribute('aria-label')).toBe('Selection')
    expect(Array.from(menu.querySelectorAll('button')).map((b) => b.textContent)).toEqual(['Copy', 'Select all', 'Find'])
    fireEvent.click(menu.querySelector('[data-officeview-ui="selection-select-all"]')!)
    await waitFor(async () => expect(await copied(container)).toBe('alpha beta gamma\nsecond line of text'))
    expect(handles(container)).toHaveLength(2)
  })

  test('Find in the menu searches for the selected text, shows Find without focusing it, and puts the selection away', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(bubble(container)).toBeTruthy())
    fireEvent.click(container.querySelector('[data-officeview-ui="selection-find"]')!)
    await waitFor(() => expect((container.querySelector('input[type="search"]') as HTMLInputElement | null)?.value).toBe('beta'))
    await waitFor(() => expect(handles(container)).toHaveLength(0))
    expect(bubble(container)).toBeNull()
    expect(document.activeElement).not.toBe(container.querySelector('input[type="search"]'))
    await waitFor(() => expect(container.querySelector('[data-testid="officeview-search-status"]')?.textContent).toMatch(/1/))
  })

  test('Share is offered only where the browser can share, and hands it the selected text', async () => {
    const share = vi.fn().mockResolvedValue(undefined)
    Object.defineProperty(navigator, 'share', { value: share, configurable: true })
    try {
      const { container, canvas } = await mount()
      await holdBeta(canvas, container)
      fireEvent.pointerUp(canvas, touch(1, 160, 104))
      await waitFor(() => expect(bubble(container)).toBeTruthy())
      fireEvent.click(container.querySelector('[data-officeview-ui="selection-share"]')!)
      await waitFor(() => expect(share).toHaveBeenCalledWith({ text: 'beta' }))
      // A closed share sheet rejects: nothing breaks, and the selection stays.
      share.mockRejectedValueOnce(new DOMException('closed', 'AbortError'))
      fireEvent.click(container.querySelector('[data-officeview-ui="selection-share"]')!)
      await waitFor(() => expect(share).toHaveBeenCalledTimes(2))
      expect(handles(container)).toHaveLength(2)
    } finally { delete (navigator as { share?: unknown }).share }
  })

  test('a viewer without Find has no Find in the menu', async () => {
    const { container, canvas } = await mount({ showSearch: false })
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(bubble(container)).toBeTruthy())
    expect(container.querySelector('[data-officeview-ui="selection-find"]')).toBeNull()
    expect(container.querySelector('[data-officeview-ui="selection-share"]')).toBeNull()
  })

  test('overlapping handles of a short word: a press takes the handle whose knob it is nearer, not the one on top', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    // The end handle's target covers the start knob. A press on the start knob's side that lands on the end
    // handle moves the start: dragged left it extends the selection backwards, and the end stays.
    const end = container.querySelector('[data-officeview-ui="selection-handle"][data-side="end"]') as HTMLElement
    fireEvent.pointerDown(end, touch(5, 90, 130))
    fireEvent.pointerMove(end, touch(5, 10, 130))
    fireEvent.pointerUp(end, touch(5, 10, 130))
    await waitFor(() => expect(bubble(container)).toBeTruthy())
    expect(await copied(container)).toBe('alpha beta')
  })

  test('zoomed in, a hold selects and its drag extends the selection instead of panning the page', async () => {
    const { container, canvas } = await mount()
    const region = container.querySelector('[data-officeview-root]') as HTMLElement
    const content = container.querySelector('[data-testid="officeview-content"]') as HTMLElement
    fireEvent.keyDown(region, { key: '+' })
    await waitFor(() => expect(region.style.overflow).toBe('hidden'))
    const zoomed = content.style.transform
    // Without a hold, a finger pans the zoomed page.
    fireEvent.pointerDown(canvas, touch(7, 300, 300))
    fireEvent.pointerMove(canvas, touch(7, 260, 260))
    fireEvent.pointerUp(canvas, touch(7, 260, 260))
    const panned = content.style.transform
    expect(panned).not.toBe(zoomed)

    await holdBeta(canvas, container)
    fireEvent.pointerMove(canvas, touch(1, 700, 104))
    fireEvent.pointerUp(canvas, touch(1, 700, 104))
    expect(content.style.transform).toBe(panned)
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    expect(await copied(container)).toBe('beta gamma')
  })

  test('a tap on the page puts the selection away', async () => {
    const { container, canvas } = await mount()
    await holdBeta(canvas, container)
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    fireEvent.pointerDown(canvas, touch(5, 400, 900))
    fireEvent.pointerUp(canvas, touch(5, 400, 900))
    await waitFor(() => expect(handles(container)).toHaveLength(0))
    expect(bubble(container)).toBeNull()
  })

  test('a double tap still selects a word, and it gets handles too', async () => {
    const { container, canvas } = await mount()
    fireEvent.pointerDown(canvas, touch(1, 160, 104))
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    fireEvent.pointerDown(canvas, touch(1, 160, 104))
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    fireEvent.doubleClick(canvas, { clientX: 160, clientY: 104, bubbles: true })
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    expect(await copied(container)).toBe('beta')
  })

  test('a mouse selection has no handles, loupe or floating Copy button', async () => {
    const { container, canvas } = await mount()
    fireEvent.pointerDown(canvas, { pointerId: 1, pointerType: 'mouse', clientX: 100, clientY: 104, button: 0, bubbles: true })
    fireEvent.pointerMove(canvas, { pointerId: 1, pointerType: 'mouse', clientX: 260, clientY: 104, bubbles: true })
    fireEvent.pointerUp(canvas, { pointerId: 1, pointerType: 'mouse', clientX: 260, clientY: 104, bubbles: true })
    await waitFor(() => expect(container.querySelector('[data-testid="officeview-copy-selection"]:not(:disabled)')).toBeTruthy())
    expect(handles(container)).toHaveLength(0)
    expect(bubble(container)).toBeNull()
    expect(loupe(container)).toBeNull()
  })

  test('with copying off there is no touch selection', async () => {
    const { container, canvas } = await mount({ allowCopy: false })
    fireEvent.pointerDown(canvas, touch(1, 160, 104))
    await hold()
    fireEvent.pointerUp(canvas, touch(1, 160, 104))
    expect(handles(container)).toHaveLength(0)
    expect(loupe(container)).toBeNull()
  })

  test('every page canvas stays a page: the loupe is outside the scroll container, the handles are not canvases', async () => {
    const { container, canvas } = await mount()
    const region = container.querySelector('[data-officeview-root]') as HTMLElement
    const pages = region.querySelectorAll('canvas').length
    await holdBeta(canvas, container)
    expect(region.querySelectorAll('canvas')).toHaveLength(pages)
    expect(region.contains(loupe(container))).toBe(false)
  })
})
