/** Touch in the streamed view: selection by a hold (RemoteTouchSelection) and zoom by two fingers (RemoteZoom). */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, cleanup, fireEvent, render, waitFor } from '@testing-library/react'
import RemoteDocView from '../../src/components/remote/RemoteDocView'
import { LONG_PRESS_MS } from '../../src/components/touchGeometry'
import { SEED_HALF_PX, before, extendFromSeed, fixedPoint, seed, selectionEnds } from '../../src/components/remote/remoteTouch'
import { MAX_REMOTE_ZOOM, SETTLE_MS, clampRemoteZoom, sharpBucket } from '../../src/components/remote/RemoteZoom'
import type { RemoteOfficeDoc, RemoteRange, RemoteSearchHit } from '../../src/stream/remote/remote-doc'

const writeText = vi.fn().mockResolvedValue(undefined)
beforeEach(() => {
  writeText.mockClear()
  Object.defineProperty(navigator, 'clipboard', { value: { writeText }, configurable: true })
})
afterEach(() => { cleanup(); vi.restoreAllMocks() })

const rect = (x: number, y: number, width = 20, height = 10) => ({ x, y, width, height })

describe('touch selection geometry', () => {
  it('reading order is by unit, then line, then along the line', () => {
    expect(before({ unit: 0, x: 90, y: 90 }, { unit: 1, x: 0, y: 0 })).toBe(true)
    expect(before({ unit: 0, x: 90, y: 10 }, { unit: 0, x: 0, y: 40 })).toBe(true)
    expect(before({ unit: 0, x: 90, y: 12 }, { unit: 0, x: 10, y: 10 })).toBe(false)
  })
  it('a hold selects a short span around the finger, inside the unit', () => {
    expect(seed({ unit: 0, x: 50, y: 20 }, 200)).toEqual({ start: { unit: 0, x: 50 - SEED_HALF_PX, y: 20 }, end: { unit: 0, x: 50 + SEED_HALF_PX, y: 20 } })
    expect(seed({ unit: 0, x: 3, y: 20 }, 200).start.x).toBe(0)
    expect(seed({ unit: 0, x: 198, y: 20 }, 200).end.x).toBe(200)
  })
  it('a drag after the hold grows the range on either side of the held span', () => {
    const held = seed({ unit: 0, x: 50, y: 20 }, 200)
    expect(extendFromSeed(held, { unit: 0, x: 150, y: 60 })).toEqual({ range: { anchor: held.start, focus: { unit: 0, x: 150, y: 60 } }, side: 'end' })
    expect(extendFromSeed(held, { unit: 0, x: 5, y: 20 })).toEqual({ range: { anchor: held.end, focus: { unit: 0, x: 5, y: 20 } }, side: 'start' })
    expect(extendFromSeed(held, { unit: 0, x: 52, y: 21 }).range).toEqual({ anchor: held.start, focus: held.end })
  })
  it('the ends are the first rect of the first unit and the last rect of the last', () => {
    expect(selectionEnds([])).toBeUndefined()
    expect(selectionEnds([{ unit: 1, rects: [] }])).toBeUndefined()
    const ends = selectionEnds([{ unit: 1, rects: [rect(0, 0), rect(0, 12, 30)] }, { unit: 0, rects: [rect(40, 80), rect(0, 90, 200)] }])!
    expect(ends.start).toEqual({ unit: 0, x: 40, top: 80, bottom: 90 })
    expect(ends.end).toEqual({ unit: 1, x: 30, top: 12, bottom: 22 })
    expect(fixedPoint(ends, 'start')).toEqual({ unit: 1, x: 29.5, y: 17 })
    expect(fixedPoint(ends, 'end')).toEqual({ unit: 0, x: 40.5, y: 85 })
  })
})

describe('touch selection ends in right-to-left text', () => {
  // Two lines of right-to-left text: the selection starts at the right of the first line and ends at the left of the second.
  const rects = [{ unit: 0, rects: [rect(20, 10, 130, 10), rect(90, 30, 90, 10)] }]
  const range = { anchor: { unit: 0, x: 150, y: 15 }, focus: { unit: 0, x: 90, y: 35 } }
  it('each handle stands on the rect edge nearest the point the selection was asked for', () => {
    const ends = selectionEnds(rects, range)!
    expect(ends.start).toMatchObject({ unit: 0, x: 150, top: 10, bottom: 20 })
    expect(ends.end).toMatchObject({ unit: 0, x: 90, top: 30, bottom: 40 })
  })
  it('a dragged handle leaves the other end at its own point, not at a rect corner', () => {
    const ends = selectionEnds(rects, range)!
    expect(fixedPoint(ends, 'start')).toEqual(range.focus)
    expect(fixedPoint(ends, 'end')).toEqual(range.anchor)
  })
  it('a span inside one rect gets a handle on each of its edges, in either order of its points', () => {
    const one = [{ unit: 0, rects: [rect(40, 10, 8, 10)] }]
    const ends = selectionEnds(one, { anchor: { unit: 0, x: 41, y: 15 }, focus: { unit: 0, x: 42, y: 15 } })!
    expect([ends.start.x, ends.end.x]).toEqual([40, 48])
    const back = selectionEnds(one, { anchor: { unit: 0, x: 42, y: 15 }, focus: { unit: 0, x: 41, y: 15 } })!
    expect([back.start.x, back.end.x]).toEqual([40, 48])
  })
  it('everything selected has no points: the first rect’s left and the last rect’s right', () => {
    const ends = selectionEnds(rects, { all: true })!
    expect(ends.start.x).toBe(20)
    expect(ends.end.x).toBe(180)
    expect(ends.start.point).toBeUndefined()
  })
})

describe('zoom math', () => {
  it('zoom stays between 1 and the most', () => {
    expect(clampRemoteZoom(0.4)).toBe(1)
    expect(clampRemoteZoom(99)).toBe(MAX_REMOTE_ZOOM)
    expect(clampRemoteZoom(NaN)).toBe(1)
  })
  it('the bucket covers the size on screen, never under the opening one, and never a picture too large', () => {
    const u = { w: 800, h: 1000 }
    expect(sharpBucket(0.5, 2, [1, 2, 3, 4], u)).toBe(2)
    expect(sharpBucket(1.4, 2, [1, 2, 3, 4], u)).toBe(3)
    expect(sharpBucket(3, 2, [1, 2, 3, 4], u)).toBe(4)
    // 800×1000 at 4 is 12.8 M px; a cap of 8 M keeps it to 3.
    expect(sharpBucket(3, 2, [1, 2, 3, 4], u, 8_000_000)).toBe(3)
    // The opening bucket is always allowed.
    expect(sharpBucket(3, 2, [2], u, 1)).toBe(2)
  })
})

function fakeDoc(copy = true) {
  const manifest = {
    name: 'a.docx', kind: 'docx', units: { count: 2, list: [{ w: 200, h: 100 }, { w: 200, h: 100 }] },
    can: { search: true, copy, print: false, textA11y: false, present: false, notes: false, links: false },
    caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } }, recorder: { scalesBuckets: [1, 2, 4] }, notices: [],
  }
  return {
    kind: 'remote', manifest,
    onManifestChange: vi.fn(() => () => {}),
    units: async () => manifest.units.list.map((u) => ({ widthPx: u.w, heightPx: u.h })),
    paint: vi.fn(async (..._a: unknown[]) => {}),
    search: vi.fn(async () => ({ total: 0, truncated: false })),
    // The server's answer: one rect from the earlier point to the later, on the anchor's unit (everything: a rect per unit).
    select: vi.fn(async (r: RemoteRange, _s?: AbortSignal) => {
      if ('all' in r) return { units: [{ unit: 0, rects: [rect(0, 0, 200, 10)] }, { unit: 1, rects: [rect(0, 80, 120, 10)] }] as RemoteSearchHit[], paragraphs: 2 }
      const a = Math.min(r.anchor.x, r.focus.x), z = Math.max(r.anchor.x, r.focus.x)
      return { units: [{ unit: r.anchor.unit, rects: [rect(a, r.anchor.y - 5, z - a, 10)] }] as RemoteSearchHit[], paragraphs: 1 }
    }),
    copy: vi.fn(async (_r: RemoteRange) => 'copied words'),
    a11y: vi.fn(),
    close: vi.fn(),
    ended: new Promise(() => {}),
  }
}
/** jsdom lays nothing out: each unit gets a box as wide as its style says, one under the other. */
function layOut(container: HTMLElement) {
  container.querySelectorAll<HTMLElement>('[data-unit-wrap]').forEach((w, i) => {
    const box = () => {
      const width = parseFloat(w.style.width) || 200, height = width / 2, top = i * 400
      return { left: 0, top, width, height, right: width, bottom: top + height, x: 0, y: top, toJSON: () => ({}) } as DOMRect
    }
    w.getBoundingClientRect = box
    w.querySelector('canvas')!.getBoundingClientRect = box
  })
}
function mount(copy = true) {
  const doc = fakeDoc(copy)
  const v = render(<div><RemoteDocView document={doc as unknown as RemoteOfficeDoc} /><p data-outside="">outside</p></div>)
  layOut(v.container)
  const scroller = v.container.querySelector('[data-officeview-root]') as HTMLElement
  const wrap = (i: number) => v.container.querySelector(`[data-unit-wrap="${i}"]`) as HTMLElement
  return { ...v, doc, scroller, wrap }
}
const touch = (pointerId: number, clientX: number, clientY: number) => ({ pointerId, pointerType: 'touch', clientX, clientY, button: 0, bubbles: true, isPrimary: true })
const handles = (c: HTMLElement) => c.querySelectorAll('[data-officeview-ui="selection-handle"]')
const loupe = (c: HTMLElement) => c.querySelector('[data-officeview-ui="selection-loupe"]')
const menu = (c: HTMLElement) => c.querySelector('[data-officeview-ui="selection-menu"]')
const hold = () => act(() => new Promise<void>((r) => setTimeout(r, LONG_PRESS_MS + 80)))
const lastRange = (doc: ReturnType<typeof fakeDoc>) => doc.select.mock.calls[doc.select.mock.calls.length - 1]![0]

describe('streamed view: selecting by touch', () => {
  it('a finger that goes down and moves selects nothing (it scrolls)', async () => {
    const { doc, wrap, container } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    fireEvent.pointerMove(wrap(0), touch(1, 50, 80))
    await hold()
    fireEvent.pointerUp(wrap(0), touch(1, 50, 80))
    expect(doc.select).not.toHaveBeenCalled()
    expect(handles(container)).toHaveLength(0)
  })

  it('press and hold selects a span around the finger, with the loupe; release leaves handles and a menu', async () => {
    const { doc, wrap, container } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    await hold()
    expect(lastRange(doc)).toEqual({ anchor: { unit: 0, x: 50 - SEED_HALF_PX, y: 20 }, focus: { unit: 0, x: 50 + SEED_HALF_PX, y: 20 } })
    expect(loupe(container)).toBeTruthy()
    fireEvent.pointerUp(wrap(0), touch(1, 50, 20))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    expect(loupe(container)).toBeNull()
    expect([...menu(container)!.querySelectorAll('button')].map((b) => b.textContent)).toEqual(['Copy', 'Select all'])
    expect(container.querySelectorAll('[data-sel]')).toHaveLength(1)
  })

  it('the menu copies through the server and says so; Select all selects everything', async () => {
    const { doc, wrap, container } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    await hold()
    fireEvent.pointerUp(wrap(0), touch(1, 50, 20))
    await waitFor(() => expect(menu(container)).toBeTruthy())
    const copy = container.querySelector('[data-officeview-ui="selection-copy"]') as HTMLElement
    fireEvent.click(copy)
    await waitFor(() => expect(writeText).toHaveBeenCalledWith('copied words'))
    expect(doc.copy).toHaveBeenCalledTimes(1)
    await waitFor(() => expect(copy.getAttribute('data-state')).toBe('copied'))
    expect(copy.textContent).toBe('Copied')
    await act(() => new Promise<void>((r) => setTimeout(r, 260)))
    fireEvent.click(container.querySelector('[data-officeview-ui="selection-select-all"]')!)
    await waitFor(() => expect(lastRange(doc)).toEqual({ all: true }))
    await waitFor(() => expect(container.querySelectorAll('[data-sel]')).toHaveLength(2))
    // The handles stand on the first unit's start and the last unit's end.
    expect(handles(container)).toHaveLength(2)
  })

  it('a drag after the hold grows the selection from the held span', async () => {
    const { doc, wrap, container } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    await hold()
    fireEvent.pointerMove(wrap(0), touch(1, 150, 20))
    fireEvent.pointerUp(wrap(0), touch(1, 150, 20))
    await waitFor(() => expect(lastRange(doc)).toEqual({ anchor: { unit: 0, x: 50 - SEED_HALF_PX, y: 20 }, focus: { unit: 0, x: 150, y: 20 } }))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
  })

  it('dragging the end handle moves that end and keeps the start', async () => {
    const { doc, wrap, container } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    await hold()
    fireEvent.pointerUp(wrap(0), touch(1, 50, 20))
    await waitFor(() => expect(handles(container)).toHaveLength(2))
    await act(() => new Promise<void>((r) => setTimeout(r, 260)))
    const end = container.querySelector('[data-officeview-ui="selection-handle"][data-side="end"]') as HTMLElement
    // The selection is x 36..64 on the line y 15..25; the end knob hangs under x 64.
    fireEvent.pointerDown(end, touch(2, 64, 32))
    fireEvent.pointerMove(end, touch(2, 164, 32))
    fireEvent.pointerUp(end, touch(2, 164, 32))
    await waitFor(() => {
      const r = lastRange(doc) as { anchor: { x: number; y: number }; focus: { x: number; y: number } }
      // The start keeps the point it was asked for.
      expect(r.anchor).toEqual({ unit: 0, x: 36, y: 20 })
      expect(r.focus.x).toBe(164)
      expect(r.focus.y).toBe(20)
    })
    // A mouse on a handle drags nothing.
    const sent = doc.select.mock.calls.length
    fireEvent.pointerDown(end, { ...touch(3, 64, 32), pointerType: 'mouse' })
    fireEvent.pointerMove(end, { ...touch(3, 10, 32), pointerType: 'mouse' })
    await act(() => new Promise<void>((r) => setTimeout(r, 260)))
    expect(doc.select.mock.calls.length).toBe(sent)
  })

  it('a tap on the page, or outside the viewer, clears the selection', async () => {
    const { wrap, container } = mount()
    const select = async () => {
      fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
      await hold()
      fireEvent.pointerUp(wrap(0), touch(1, 50, 20))
      await waitFor(() => expect(handles(container)).toHaveLength(2))
    }
    await select()
    fireEvent.pointerDown(wrap(1), touch(2, 20, 420))
    fireEvent.pointerUp(wrap(1), touch(2, 20, 420))
    await waitFor(() => expect(handles(container)).toHaveLength(0))
    expect(container.querySelectorAll('[data-sel]')).toHaveLength(0)
    await select()
    const outside = container.querySelector('[data-outside]')!
    fireEvent.pointerDown(outside, touch(3, 5, 900))
    fireEvent.pointerUp(outside, touch(3, 5, 900))
    await waitFor(() => expect(handles(container)).toHaveLength(0))
  })

  it('a second finger ends a hold that has not selected yet', async () => {
    const { doc, wrap } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    fireEvent.pointerDown(wrap(0), touch(2, 90, 20))
    await hold()
    expect(doc.select).not.toHaveBeenCalled()
  })

  it('without copy there is no touch selection; a mouse still selects nothing by a touch drag', async () => {
    const { doc, wrap, container } = mount(false)
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    await hold()
    expect(doc.select).not.toHaveBeenCalled()
    expect(handles(container)).toHaveLength(0)
  })

  it('a finger does not start the mouse drag selection', async () => {
    const { doc, wrap } = mount()
    fireEvent.pointerDown(wrap(0), touch(1, 50, 20))
    fireEvent.pointerMove(window, touch(1, 150, 60))
    fireEvent.pointerUp(window, touch(1, 150, 60))
    await act(() => new Promise<void>((r) => setTimeout(r, 260)))
    expect(doc.select).not.toHaveBeenCalled()
  })
})

const fingers = (el: HTMLElement, type: 'touchStart' | 'touchMove' | 'touchEnd', pts: Array<[number, number]>) =>
  fireEvent[type](el, { touches: pts.map(([clientX, clientY], identifier) => ({ identifier, clientX, clientY, target: el })), cancelable: true })
const frame = () => act(() => new Promise<void>((r) => requestAnimationFrame(() => r())))

describe('streamed view: zoom', () => {
  it('a sharper paint waits for the unit’s paint in flight, so the coarser answer cannot land last', async () => {
    const { scroller, doc, container } = mount()
    const order: string[] = []
    let release = () => {}
    doc.paint.mockImplementation(async (...a: unknown[]) => {
      order.push(`start ${a[0]}@${a[1]}`)
      if (a[0] === 0 && a[1] === 1) await new Promise<void>((r) => { release = r })
      order.push(`end ${a[0]}@${a[1]}`)
    })
    // A second document view, so the opening paint of unit 0 is the held one.
    cleanup()
    const again = mount()
    again.doc.paint.mockImplementation(doc.paint.getMockImplementation()!)
    await waitFor(() => expect(order).toContain('start 0@1'))
    fingers(again.scroller, 'touchStart', [[40, 50], [140, 50]])
    fingers(again.scroller, 'touchMove', [[0, 50], [300, 50]])
    await frame()
    layOut(again.container)
    fingers(again.scroller, 'touchEnd', [])
    await act(() => new Promise<void>((r) => setTimeout(r, SETTLE_MS + 60)))
    expect(order).not.toContain('start 0@4')
    await act(async () => { release() })
    await waitFor(() => expect(order).toContain('end 0@4'))
    expect(order.indexOf('end 0@1')).toBeLessThan(order.indexOf('start 0@4'))
    void scroller; void container
  })

  it('two fingers spreading make the units larger, up to the most; pinching back returns to the opening size', async () => {
    const { scroller, wrap, container } = mount()
    const canvas = container.querySelector('canvas[data-unit="0"]') as HTMLCanvasElement
    fingers(scroller, 'touchStart', [[40, 50], [140, 50]])
    fingers(scroller, 'touchMove', [[20, 50], [220, 50]])
    await frame()
    expect(wrap(0).style.width).toBe('400px')
    expect(canvas.style.width).toBe('400px')
    expect(canvas.style.maxWidth).toBe('none')
    fingers(scroller, 'touchMove', [[0, 50], [5000, 50]])
    await frame()
    expect(wrap(0).style.width).toBe(`${200 * MAX_REMOTE_ZOOM}px`)
    fingers(scroller, 'touchMove', [[80, 50], [90, 50]])
    await frame()
    fingers(scroller, 'touchEnd', [])
    expect(wrap(0).style.width).toBe('200px')
    expect(canvas.style.maxWidth).toBe('100%')
  })

  it('the pinch is the view’s own: the move is cancelled; one finger is left to scroll', async () => {
    const { scroller } = mount()
    expect(scroller.style.touchAction).toBe('pan-x pan-y')
    expect(fingers(scroller, 'touchMove', [[20, 50]])).toBe(true)
    fingers(scroller, 'touchStart', [[40, 50], [140, 50]])
    // fireEvent returns false when the event was cancelled.
    expect(fingers(scroller, 'touchMove', [[20, 50], [220, 50]])).toBe(false)
  })

  it('the point under the fingers stays under them', async () => {
    const { scroller, container } = mount()
    fingers(scroller, 'touchStart', [[40, 50], [140, 50]])
    fingers(scroller, 'touchMove', [[20, 50], [220, 50]])
    layOut(container)
    await frame()
    // The midpoint moved from x 90 to 120 and was 45% across a 200 px unit, now 400 px: 180 px in, so 60 px scroll.
    expect(scroller.scrollLeft).toBe(60)
    // It was 50 px down a 100 px unit, now 200 px: 100 px down, under a finger at 50.
    expect(scroller.scrollTop).toBe(50)
  })

  it('Ctrl and the wheel zoom too; a plain wheel does not', async () => {
    const { scroller, wrap } = mount()
    expect(fireEvent.wheel(scroller, { deltaY: -100, clientX: 10, clientY: 10 })).toBe(true)
    await frame()
    expect(wrap(0).style.width).toBe('200px')
    expect(fireEvent.wheel(scroller, { deltaY: -100, ctrlKey: true, clientX: 10, clientY: 10 })).toBe(false)
    await frame()
    expect(parseFloat(wrap(0).style.width)).toBeCloseTo(200 * Math.E, 3)
  })

  it('once the zoom rests, the units in view are asked for again at a sharper bucket, once', async () => {
    const { scroller, doc, container } = mount()
    await waitFor(() => expect(doc.paint).toHaveBeenCalledTimes(2))
    expect(doc.paint.mock.calls[0]!.slice(0, 3)).toEqual([0, 1, 1])
    fingers(scroller, 'touchStart', [[40, 50], [140, 50]])
    fingers(scroller, 'touchMove', [[0, 50], [300, 50]])
    await frame()
    layOut(container)
    fingers(scroller, 'touchEnd', [])
    expect(doc.paint).toHaveBeenCalledTimes(2)
    await act(() => new Promise<void>((r) => setTimeout(r, SETTLE_MS + 60)))
    // Three times the size: bucket 4 of [1, 2, 4].
    expect(doc.paint).toHaveBeenCalledTimes(4)
    expect(doc.paint.mock.calls[2]!.slice(0, 3)).toEqual([0, 4, 1])
    // A smaller zoom asks for nothing more: the picture here is already sharper.
    fingers(scroller, 'touchStart', [[0, 50], [300, 50]])
    fingers(scroller, 'touchMove', [[0, 50], [200, 50]])
    await frame()
    fingers(scroller, 'touchEnd', [])
    await act(() => new Promise<void>((r) => setTimeout(r, SETTLE_MS + 60)))
    expect(doc.paint).toHaveBeenCalledTimes(4)
  })
})
