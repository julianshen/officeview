/**
 * Slideshow plan S2-5: the Presenter View UI and the single-screen swap
 * (spec 5.1 single-screen mode, 5.2 Presenter View contents, 6.3 protection
 * on presenter surfaces, 9 Presenter View accessibility).
 *
 * jsdom with node-canvas. The popup is a fake window over a second document
 * (as in slideshow-presenter-window.test.tsx); the session runs through
 * `runShow` with a recording stage, a ManualClock and injected monotonic and
 * wall clocks. Builder decks are "Office-shaped synthetic". Nothing waits on
 * wall time.
 */
import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest'
import { readFileSync } from 'node:fs'
import { createRoot } from 'react-dom/client'
import { flushSync } from 'react-dom'
import { runShow } from '../src/slideshow'
import { sessionDeps, type SessionController } from '../src/slideshow/player/session'
import { ManualClock } from '../src/slideshow/clock'
import type { Stage } from '../src/slideshow/player/stage'
import { preparedPlacement, type PresentFullscreenOptions, type ShowStart } from '../src/components/present'
import { buildPptxDeck } from '../src/testdata/ooxml-builders'
import { OfficePackage } from '../src/core/zip'
import { parsePptx, pptxPackageHandle } from '../src/pptx/parse'
import type { PptxDocument } from '../src/pptx/types'
import type { WatermarkOptions } from '../src/core/watermark'
import { createElapsedTimer, formatElapsed, formatWallClock } from '../src/slideshow/presenter/timer'
import { NotesPane, NOTES_SIZES, NOTES_DEFAULT } from '../src/slideshow/presenter/notes'
import { SlideGrid, GRID_CELL, gridWindow } from '../src/slideshow/presenter/grid'
import { diagnosticKind, PANEL_KIND } from '../src/slideshow/presenter/diagnostics'
import { DIAGNOSTIC_CODES } from '../src/slideshow/diagnostics'
import { previewTimeline } from '../src/slideshow/presenter/preview'
import { buttonCls, focusRing, inputBaseCls } from '../src/components/ui/kit'

type FakePopup = Window & { closeCalls: number }
function fakePopup(): FakePopup {
  const t = new EventTarget() as unknown as FakePopup & { closed: boolean }
  Object.assign(t, {
    document: document.implementation.createHTMLDocument(''),
    closed: false,
    closeCalls: 0,
    moveTo: vi.fn(),
    resizeTo: vi.fn(),
    close() {
      t.closeCalls++
      if (t.closed) return
      t.closed = true
      t.dispatchEvent(new Event('pagehide'))
    },
  })
  return t
}

const box = { id: 2, prst: 'rect', off: ['0', '0'] as [string, string], ext: ['914400', '914400'] as [string, string] }
const SCRIPT = 'Say <script>window.__pwned = 1</script> & <b>bold</b>'
const KIOSK = '<p:presentationPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:showPr><p:kiosk/></p:showPr></p:presentationPr>'
async function deck(opts: { hidden?: number; kiosk?: boolean } = {}): Promise<PptxDocument> {
  const bytes = await buildPptxDeck({
    ...(opts.kiosk ? { presProps: KIOSK } : {}),
    slides: [
      { shapes: [box], notes: [[SCRIPT], ['Second paragraph']] },
      { shapes: [box], hidden: opts.hidden === 1 },
      { shapes: [box] },
    ],
  })
  return parsePptx(await OfficePackage.load(bytes))
}

const recordingStage = (): Stage => ({
  leave() {}, async enter() {}, slideTime: (t) => t, frame: () => undefined, stateAt: () => new Map(),
  plan: undefined, toSlide: () => undefined, runAt: () => undefined, resize() {}, level: 'full', backend: 'canvas2d', backingStore: { w: 1, h: 1, dpr: 1 }, transition: undefined, inspect: () => ({ current: undefined, slides: [], lastDraws: [] }), dispose() {},
})

let now = 0
const WALL = Date.UTC(2026, 9, 23, 14, 5, 0)
beforeEach(() => {
  now = 0
  vi.spyOn(sessionDeps, 'clock').mockImplementation(() => new ManualClock())
  vi.spyOn(sessionDeps, 'stage').mockImplementation(() => recordingStage())
  vi.spyOn(sessionDeps, 'frames').mockImplementation(() => () => {})
  vi.spyOn(sessionDeps, 'now').mockImplementation(() => now)
  vi.spyOn(sessionDeps, 'wall').mockImplementation(() => WALL + now)
})
afterEach(() => {
  vi.restoreAllMocks()
  document.body.replaceChildren()
  document.head.replaceChildren()
  preparedPlacement.delete(document)
  delete (window as { getScreenDetails?: unknown }).getScreenDetails
  try { localStorage.clear() } catch { /* none */ }
})

const flush = async () => { for (let i = 0; i < 20; i++) await new Promise((r) => setTimeout(r, 0)) }

interface ShowOpts { accent?: { key: string; custom?: string }; watermark?: WatermarkOptions; protect?: { copy?: boolean; print?: boolean }; retry?: (o?: PresentFullscreenOptions) => Promise<'entered' | 'refused'>; fullscreen?: 'entered' | 'refused' }
async function show(doc: PptxDocument, popup: Window | null | undefined, o: ShowOpts = {}) {
  // The viewer's theme root carries the protection policy (spec 6.3), the host sits beside the page region.
  const themeRoot = document.createElement('div')
  themeRoot.setAttribute('data-ov-theme-root', '')
  const region = document.createElement('div')
  region.setAttribute('data-officeview-root', '')
  if (o.protect?.copy === false) region.style.userSelect = 'none'
  if (o.protect?.print === false) themeRoot.setAttribute('data-ov-print', 'false')
  if (o.accent) { themeRoot.setAttribute('data-ov-accent', o.accent.key); if (o.accent.custom) themeRoot.style.setProperty('--ov-accent', o.accent.custom) }
  const host = document.createElement('div')
  host.tabIndex = -1
  themeRoot.append(region, host)
  document.body.append(themeRoot)
  const ac = new AbortController()
  const log: string[] = []
  const cleanup = vi.fn(() => { log.push('cleanup'); ac.abort(); popup?.close() })
  const start: ShowStart = {
    doc, handle: pptxPackageHandle(doc), host,
    token: { release() {}, released: false, owns: () => false },
    platform: { hasActivation: () => true, requestFullscreen: async () => {}, exitFullscreen: async () => {}, fullscreenElement: () => null, open: () => null },
    fullscreen: Promise.resolve(o.fullscreen ?? 'entered'),
    retryFullscreen: o.retry ?? (async () => 'entered'),
    from: 'beginning', motion: 'auto', presenterView: popup === undefined ? undefined : true, popup,
    ...(o.watermark ? { watermark: o.watermark } : {}),
    // The copy policy reaches the show as the start's allowCopy (PR #18 review 8), not the region's CSS.
    ...(o.protect?.copy === false ? { allowCopy: false } : {}),
    callbacks: {
      onStart: () => log.push('onStart'),
      onEnd: () => log.push('onEnd'),
      onDiagnostic: (d) => log.push(`diag:${d.code}`),
      currentSlide: () => 0, restoreFocus() {}, scrollToSlide() {},
    },
    signal: ac.signal, generation: 1, isCurrent: () => !ac.signal.aborted, cleanup,
  }
  const s = await runShow(start)
  await flush()
  return { s, log, cleanup, host }
}

const q = <T extends Element = HTMLElement>(root: ParentNode, sel: string) => root.querySelector<T & Element>(sel) as unknown as T
const button = (root: ParentNode, name: string) => q<HTMLButtonElement>(root, `button[aria-label="${name}"]`)
const key = (target: EventTarget, k: string, init: KeyboardEventInit = {}) => {
  const e = new KeyboardEvent('keydown', { key: k, bubbles: true, cancelable: true, ...init })
  target.dispatchEvent(e)
  return e.defaultPrevented
}
async function step(s: SessionController) { s.tick(); await flush() }

function renderInto(el: HTMLElement, node: React.ReactNode) {
  const root = createRoot(el)
  flushSync(() => root.render(node))
  return root
}

describe('Presenter View (S2-5)', () => {
  it('shows current, next, notes, elapsed, wall clock and Slide n of m', async () => {
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const pdoc = popup.document
    const view = q(pdoc, '[data-officeview-presenter-view]')
    expect(view).not.toBeNull()
    // Status: "Slide n of m".
    expect(q(pdoc, '[data-officeview-presenter-status]').textContent).toBe('Slide 1 of 3')
    // Current: the mirror pane holds a leased surface and copies the rendered audience frame.
    const audience = r.host.querySelector<HTMLCanvasElement>('[data-officeview-show-canvas]')!
    const actx = audience.getContext('2d')!
    actx.fillStyle = '#ff0000'
    actx.fillRect(0, 0, audience.width, audience.height)
    await step(r.s)
    const mirror = q<HTMLCanvasElement>(pdoc, '[data-officeview-presenter-current] canvas')
    expect(mirror.width).toBeGreaterThan(0)
    const px = [...mirror.getContext('2d')!.getImageData(Math.floor(mirror.width / 2), Math.floor(mirror.height / 2), 1, 1).data].slice(0, 3)
    expect(px).toEqual([255, 0, 0])
    // Next: the next visible slide's first checkpoint.
    const next = q(pdoc, '[data-officeview-presenter-next]')
    expect(next.getAttribute('aria-label')).toBe('Next: slide 2')
    expect(next.querySelector('canvas')).not.toBeNull()
    // Notes as text.
    expect(q(pdoc, '[data-officeview-presenter-notes]').textContent).toContain(SCRIPT)
    expect(pdoc.querySelector('script, b')).toBeNull()
    // Elapsed and wall clock on the injected clocks.
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').textContent).toBe('0:00:00')
    expect(q(pdoc, '[data-officeview-presenter-clock]').textContent).toBe(formatWallClock(WALL))
    now = 65_000
    await step(r.s)
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').textContent).toBe('0:01:05')
    expect(q(pdoc, '[data-officeview-presenter-clock]').textContent).toBe(formatWallClock(WALL + 65_000))
    // Moving on updates status and Next; the last slide's Next is the end of the show.
    r.s.next()
    await step(r.s)
    expect(q(pdoc, '[data-officeview-presenter-status]').textContent).toBe('Slide 2 of 3')
    r.s.next()
    await step(r.s)
    expect(q(pdoc, '[data-officeview-presenter-next]').getAttribute('aria-label')).toBe('Next: end of slide show')
    r.s.exit()
  })

  it('the Presenter View section, a theme root of its own, carries the viewer\'s accent (issue #238)', async () => {
    const named = fakePopup()
    await show(await deck(), named, { accent: { key: 'blue' } })
    const view = q(named.document, '[data-officeview-presenter-view]')
    // its own root, always dark: without the attribute it would reset the accent to the default
    expect([view.hasAttribute('data-ov-theme-root'), view.getAttribute('data-ov-theme'), view.getAttribute('data-ov-accent')]).toEqual([true, 'dark', 'blue'])
    expect(view.style.getPropertyValue('--ov-accent')).toBe('')
    const custom = fakePopup()
    await show(await deck(), custom, { accent: { key: 'custom', custom: '#336699' } })
    const own = q(custom.document, '[data-officeview-presenter-view]')
    expect([own.getAttribute('data-ov-theme'), own.getAttribute('data-ov-accent'), own.style.getPropertyValue('--ov-accent')]).toEqual(['dark', 'custom', '#336699'])
    // no accent on the viewer: the window's own default
    const plain = fakePopup()
    await show(await deck(), plain)
    expect(q(plain.document, '[data-officeview-presenter-view]').getAttribute('data-ov-accent')).toBe('red')
  })

  it('A+ and A- change the notes size; notes keep bullets and paragraph breaks', async () => {
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const pdoc = popup.document
    const notes = q(pdoc, '[data-officeview-presenter-notes]')
    expect(notes.style.fontSize).toBe(`${NOTES_SIZES[NOTES_DEFAULT]}px`)
    button(pdoc, 'Larger notes text').click()
    await flush()
    expect(notes.style.fontSize).toBe(`${NOTES_SIZES[NOTES_DEFAULT + 1]}px`)
    button(pdoc, 'Smaller notes text').click()
    await flush()
    button(pdoc, 'Smaller notes text').click()
    await flush()
    expect(notes.style.fontSize).toBe(`${NOTES_SIZES[NOTES_DEFAULT - 1]}px`)
    // Each paragraph is its own block holding one text node.
    const ps = notes.querySelectorAll('p')
    expect(ps).toHaveLength(2)
    for (const p of ps) expect([...p.childNodes].every((n) => n.nodeType === Node.TEXT_NODE)).toBe(true)
    // The size is clamped at both ends.
    for (let i = 0; i < NOTES_SIZES.length + 2; i++) { button(pdoc, 'Larger notes text').click(); await flush() }
    expect(notes.style.fontSize).toBe(`${NOTES_SIZES[NOTES_SIZES.length - 1]}px`)
    expect(button(pdoc, 'Larger notes text').disabled).toBe(true)
    r.s.exit()

    // Bullets and levels, rendered on their own.
    const el = document.createElement('div')
    document.body.append(el)
    const root = renderInto(el, <NotesPane notes={[{ level: 0, bullet: '•', text: 'One' }, { level: 1, bullet: '–', text: 'Two' }, { level: 0, text: 'Plain' }, { level: 0, bullet: 'arabicPeriod', text: 'Auto' }]} selectable />)
    const paras = [...el.querySelectorAll('p')]
    expect(paras.map((p) => p.textContent)).toEqual(['• One', '– Two', 'Plain', '• Auto'])
    expect(paras[1]!.style.marginInlineStart).toBe('1.5em')
    root.unmount()
  })

  it('timer pause and reset on the injected clock', async () => {
    const t = createElapsedTimer(1000)
    expect(t.elapsed(4000)).toBe(3000)
    t.pause(4000)
    expect(t.paused).toBe(true)
    expect(t.elapsed(9000)).toBe(3000)
    t.resume(10_000)
    expect(t.elapsed(12_000)).toBe(5000)
    t.reset(12_000)
    expect(t.elapsed(12_500)).toBe(500)
    t.pause(13_000)
    t.reset(14_000)
    expect(t.elapsed(20_000)).toBe(0)
    expect(formatElapsed(3_723_000)).toBe('1:02:03')
    expect(formatElapsed(-5)).toBe('0:00:00')

    // In the window: pause holds the readout, reset zeroes it, and both are announced.
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const pdoc = popup.document
    now = 5000
    await step(r.s)
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').textContent).toBe('0:00:05')
    button(pdoc, 'Pause timer').click()
    await flush()
    expect(q(pdoc, '[data-officeview-presenter-timer-status]').textContent).toBe('Timer paused')
    now = 60_000
    await step(r.s)
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').textContent).toBe('0:00:05')
    button(pdoc, 'Resume timer').click()
    await flush()
    now = 62_000
    await step(r.s)
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').textContent).toBe('0:00:07')
    button(pdoc, 'Reset timer').click()
    await flush()
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').textContent).toBe('0:00:00')
    expect(q(pdoc, '[data-officeview-presenter-timer-status]').textContent).toBe('Timer reset')
    // The show clock is not the timer: pausing the show (S) does not stop it.
    expect(r.s.state.paused).toBe(false)
    r.s.exit()
  })

  it('controls: previous, next, black, end show; grid jumps to a slide including hidden', async () => {
    const popup = fakePopup()
    const r = await show(await deck({ hidden: 1 }), popup)
    const pdoc = popup.document
    button(pdoc, 'Next slide').click()
    await flush()
    // Next skips the hidden slide.
    expect(r.s.slideIndex).toBe(2)
    button(pdoc, 'Previous slide').click()
    await flush()
    expect(r.s.slideIndex).toBe(0)
    const black = button(pdoc, 'Black screen')
    black.click()
    await step(r.s)
    expect(r.s.state.screen).toBe('black')
    expect(black.getAttribute('aria-pressed')).toBe('true')
    black.click()
    await step(r.s)
    expect(r.s.state.screen).toBe('slide')
    expect(black.getAttribute('aria-pressed')).toBe('false')

    const all = button(pdoc, 'See all slides')
    all.click()
    await flush()
    expect(all.getAttribute('aria-expanded')).toBe('true')
    const grid = q(pdoc, '[data-officeview-presenter-grid]')
    const items = [...grid.querySelectorAll<HTMLButtonElement>('button[data-slide]')]
    expect(items).toHaveLength(3)
    expect(items[1]!.getAttribute('aria-label')).toBe('Slide 2 (hidden)')
    expect(items[0]!.getAttribute('aria-current')).toBe('true')
    items[1]!.click()
    await flush()
    expect(r.s.slideIndex).toBe(1)
    expect(q(pdoc, '[data-officeview-presenter-grid]')).toBeNull()

    button(pdoc, 'End show').click()
    expect(r.log).toContain('onEnd')
    expect(popup.closed).toBe(true)
  })

  it('the grid holds at most 48 thumbnails and frees them as it scrolls', () => {
    expect(gridWindow({ top: 0, width: 0, height: 0 }, 300)).toEqual([0, 48])
    expect(gridWindow({ top: 0, width: 0, height: 0 }, 5)).toEqual([0, 5])
    const el = document.createElement('div')
    document.body.append(el)
    const held = new Set<number>()
    const thumb = vi.fn((i: number) => { held.add(i); const c = document.createElement('canvas'); c.width = 320; c.height = 180; return c })
    const release = vi.fn((i: number) => held.delete(i))
    const root = renderInto(el, <SlideGrid count={300} current={0} hidden={() => false} thumb={thumb} release={release} paint={() => {}} onJump={() => {}} />)
    expect(held.size).toBe(48)
    expect(thumb).toHaveBeenCalledTimes(48)
    const scroller = q(el, '[data-officeview-presenter-grid]')
    Object.defineProperty(scroller, 'clientWidth', { value: GRID_CELL.w * 2, configurable: true })
    Object.defineProperty(scroller, 'clientHeight', { value: GRID_CELL.h * 2, configurable: true })
    // jsdom does not scroll: the scroller's offset is defined directly.
    Object.defineProperty(scroller, 'scrollTop', { value: GRID_CELL.h * 50, configurable: true })
    flushSync(() => { scroller.dispatchEvent(new Event('scroll')) })
    expect(release).toHaveBeenCalledWith(0)
    expect(held.has(0)).toBe(false)
    expect(held.has(100)).toBe(true)
    expect(held.size).toBeLessThanOrEqual(48)
    root.unmount()
    // Unmounting frees every held thumbnail.
    expect(held.size).toBe(0)
  })

  it('diagnostics panel lists approximate, pending and refused effects once', async () => {
    expect(diagnosticKind({ code: 'transition-approximate', message: '' })).toBe('approximate')
    expect(diagnosticKind({ code: 'transition-stand-in', message: '' })).toBe('approximate')
    expect(diagnosticKind({ code: 'media-autoplay', message: '' })).toBe('pending')
    expect(diagnosticKind({ code: 'link-refused', message: '' })).toBe('refused')
    expect(diagnosticKind({ code: 'transition-unknown', message: '' })).toBe('refused')
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const sink = r.s.presenterSource.sink
    for (let i = 0; i < 3; i++) {
      sink.add({ code: 'transition-approximate', slideIndex: 0, effect: 'p14:vortex', message: 'Vortex is approximated by a fade' })
      sink.add({ code: 'media-autoplay', slideIndex: 0, effect: 'video:4', message: 'Click to play' })
      sink.add({ code: 'link-refused', slideIndex: 0, effect: 'link:5', message: 'javascript: link refused' })
    }
    await step(r.s)
    await step(r.s)
    const panel = q(popup.document, '[data-officeview-presenter-diagnostics]')
    expect(panel.localName).toBe('details')
    expect(panel.querySelector('summary')!.textContent).toContain('3')
    const text = panel.textContent ?? ''
    for (const m of ['Vortex is approximated by a fade', 'Click to play', 'javascript: link refused']) {
      expect(text.split(m)).toHaveLength(2)
    }
    const groups = [...panel.querySelectorAll('[data-kind]')].map((g) => g.getAttribute('data-kind'))
    expect(groups).toEqual(['refused', 'approximate', 'pending'])
    // Never on the audience picture.
    expect(r.host.textContent).not.toContain('Vortex')
    r.s.exit()
  })

  it('keys typed in the slide-number field stay in the field except Esc', async () => {
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const field = q<HTMLInputElement>(popup.document, 'input[aria-label="Go to slide"]')
    expect(field).not.toBeNull()
    for (const k of ['ArrowRight', 'ArrowDown', 'PageDown', 'n', 'b', 'w', ' ', '2', 'Home', 'End', 'Backspace']) {
      expect(key(field, k)).toBe(false)
    }
    await flush()
    expect(r.s.slideIndex).toBe(0)
    expect(r.s.state.screen).toBe('slide')
    expect(r.s.state.buffer).toBe('')
    // The field's own Enter goes to the typed slide.
    field.value = '3'
    key(field, 'Enter')
    await flush()
    expect(r.s.slideIndex).toBe(2)
    // Esc still exits.
    key(field, 'Escape')
    expect(r.log).toContain('onEnd')
  })

  it('Alt+F5 and the toggle swap the full-screen surface between audience and presenter', async () => {
    // Not wanted at start ('none'): the audience shows; Alt+F5 swaps the same surface to Presenter View.
    const r = await show(await deck(), undefined)
    const surface = q(r.host, '[data-officeview-show-surface]')
    expect(r.s.presenter).toBe('none')
    expect(q(r.host, '[data-officeview-presenter-view]')).toBeNull()
    expect(key(r.host, 'F5', { altKey: true })).toBe(true)
    await flush()
    expect(r.s.presenter).toBe('swap')
    const view = q(r.host, '[data-officeview-presenter-view]')
    expect(view).not.toBeNull()
    expect(view.getAttribute('data-host')).toBe('swap')
    expect(surface.hidden).toBe(true)
    // Presenter keys work on the swapped surface; the notes keep theirs.
    key(r.host, 'ArrowRight')
    await flush()
    expect(r.s.slideIndex).toBe(1)
    key(q(r.host, '[data-officeview-presenter-notes]'), 'ArrowRight')
    await flush()
    expect(r.s.slideIndex).toBe(1)
    // Wheel and swipe over the swapped-in view scroll it; they are not show input.
    const wheel = new WheelEvent('wheel', { deltaY: 120, bubbles: true, cancelable: true })
    q(r.host, '[data-officeview-presenter-notes]').dispatchEvent(wheel)
    await flush()
    expect(wheel.defaultPrevented).toBe(false)
    expect(r.s.slideIndex).toBe(1)
    // A focused presenter button keeps only Enter and Space, as in the popup.
    expect(key(button(r.host, 'Black screen'), ' ')).toBe(false)
    key(button(r.host, 'Black screen'), 'ArrowRight')
    await flush()
    expect(r.s.slideIndex).toBe(2)
    // The toggle swaps back to the audience; Alt+F5 forth again, from a focused presenter button too.
    button(r.host, 'Show audience view').click()
    await flush()
    expect(q(r.host, '[data-officeview-presenter-view]')).toBeNull()
    expect(surface.hidden).toBe(false)
    key(r.host, 'F5', { altKey: true })
    await flush()
    key(button(r.host, 'Next slide'), 'F5', { altKey: true })
    await flush()
    expect(q(r.host, '[data-officeview-presenter-view]')).toBeNull()
    // Ctrl+Alt+F5 is not the toggle.
    key(r.host, 'F5', { altKey: true, ctrlKey: true })
    await flush()
    expect(q(r.host, '[data-officeview-presenter-view]')).toBeNull()
    r.s.exit()
    expect(r.host.childElementCount).toBe(0)

    // Blocked popup: Presenter View was asked for, so the single screen starts on it.
    const b = await show(await deck(), null)
    expect(b.s.presenter).toBe('swap')
    expect(q(b.host, '[data-officeview-presenter-view]')).not.toBeNull()
    key(b.host, 'F5', { altKey: true })
    await flush()
    expect(q(b.host, '[data-officeview-presenter-view]')).toBeNull()
    // Esc exits from either view.
    key(b.host, 'Escape')
    b.s.exit()

    // With the popup adopted, Alt+F5 changes nothing.
    const popup = fakePopup()
    const w = await show(await deck(), popup)
    key(popup.document.body, 'F5', { altKey: true })
    await flush()
    expect(w.s.presenter).toBe('window')
    expect(q(w.host, '[data-officeview-presenter-view]')).toBeNull()
    w.s.exit()
  })

  it('labels and focus management inside the popup document', async () => {
    // jsdom focuses only in a document with a window (the fake popup's has none, and an iframe's is another
    // realm jsdom refuses listeners from), so the focus calls themselves are recorded.
    const focused: Element[] = []
    const real = HTMLElement.prototype.focus
    vi.spyOn(HTMLElement.prototype, 'focus').mockImplementation(function (this: HTMLElement, o?: FocusOptions) { focused.push(this); real.call(this, o) })
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const pdoc = popup.document
    const view = q(pdoc, '[data-officeview-presenter-view]')
    expect(view.getAttribute('aria-label')).toBe('Presenter View')
    // Focus moved into the popup's own document.
    expect(view.contains(focused.at(-1)!)).toBe(true)
    // Every control has a name; the panes and toolbar are labelled.
    for (const b of view.querySelectorAll('button')) expect((b.getAttribute('aria-label') ?? b.textContent ?? '').trim()).not.toBe('')
    expect(q(pdoc, '[data-officeview-presenter-notes]').getAttribute('aria-label')).toBe('Speaker notes')
    expect(q(pdoc, '[role="toolbar"]').getAttribute('aria-label')).toBe('Slide controls')
    expect(q(pdoc, '[data-officeview-presenter-current]').getAttribute('aria-label')).toBe('Current slide')
    // Live regions: slide changes and the timer's state; the running readout is a timer, not a live region.
    expect(q(pdoc, '[data-officeview-presenter-status]').getAttribute('aria-live')).toBe('polite')
    expect(q(pdoc, '[data-officeview-presenter-timer-status]').getAttribute('aria-live')).toBe('polite')
    expect(q(pdoc, '[data-officeview-presenter-elapsed]').getAttribute('role')).toBe('timer')
    // The grid takes focus to the current slide and gives it back to its opener.
    const all = button(pdoc, 'See all slides')
    all.click()
    await flush()
    expect(focused.at(-1)!.getAttribute('aria-current')).toBe('true')
    expect(q(pdoc, '[data-officeview-presenter-grid]').contains(focused.at(-1)!)).toBe(true)
    q<HTMLButtonElement>(pdoc, '[data-officeview-presenter-grid] button[data-slide="2"]').click()
    await flush()
    expect(r.s.slideIndex).toBe(2)
    expect(focused.at(-1)).toBe(all)
    // The grid covers the controls: its own close button closes it and focus goes back the same way.
    all.click()
    await flush()
    button(pdoc, 'Close all slides').click()
    await flush()
    expect(q(pdoc, '[data-officeview-presenter-grid]')).toBeNull()
    expect(focused.at(-1)).toBe(all)
    // Every focus Presenter View moved stayed in the popup's document; none was taken from the opener.
    const mine = focused.slice(focused.indexOf(view))
    expect(mine.every((el) => el.ownerDocument === pdoc)).toBe(true)
    r.s.exit()
  })

  it('allowCopy=false makes notes unselectable; allowPrint=false hides the presenter popup in print; grid thumbnails carry the watermark', async () => {
    const watermark: WatermarkOptions = { text: 'OV-STEP', color: '#ff00ff', opacity: 1, fontSizePt: 320, placement: 'center' }
    const popup = fakePopup()
    const r = await show(await deck(), popup, { watermark, protect: { copy: false, print: false } })
    const pdoc = popup.document
    const notes = q(pdoc, '[data-officeview-presenter-notes]')
    expect(notes.style.userSelect).toBe('none')
    const root = q(pdoc, '[data-officeview-presenter]')
    expect(root.getAttribute('data-ov-print')).toBe('false')
    const css = readFileSync('src/styles/officeview.css', 'utf8')
    expect(css).toMatch(/@media print[\s\S]*\[data-ov-theme-root\]\[data-officeview-presenter\]\[data-ov-print="false"\][\s\S]*display: none !important/)
    button(pdoc, 'See all slides').click()
    await flush()
    const thumb = q<HTMLCanvasElement>(pdoc, '[data-officeview-presenter-grid] button[data-slide="1"] canvas')
    expect(thumb.width).toBe(320)
    const data = thumb.getContext('2d')!.getImageData(0, 0, thumb.width, thumb.height).data
    let magenta = false
    for (let i = 0; i < data.length; i += 4) if (data[i]! > 180 && data[i + 2]! > 180 && data[i + 1]! < 120) { magenta = true; break }
    expect(magenta).toBe(true)
    r.s.exit()

    // Unprotected: notes are selectable and the popup prints.
    const p2 = fakePopup()
    const u = await show(await deck(), p2)
    expect(q(p2.document, '[data-officeview-presenter-notes]').style.userSelect).toBe('')
    expect(q(p2.document, '[data-officeview-presenter]').getAttribute('data-ov-print')).toBeNull()
    u.s.exit()
  })

  it('Swap displays, Use both screens and the drag hint; a refusal in the popup is retried from the opener', async () => {
    const presenterScreen = { availLeft: 0, availTop: 0, availWidth: 1440, availHeight: 900, isPrimary: true, label: 'laptop' }
    const audienceScreen = { availLeft: 1440, availTop: 0, availWidth: 1920, availHeight: 1080, label: 'projector' }
    preparedPlacement.set(document, { popupFeatures: 'popup=yes,left=0,top=0,width=1440,height=900', audienceScreen, presenterScreen })
    const asked: Array<string | undefined> = []
    let answer: 'entered' | 'refused' = 'refused'
    const popup = fakePopup()
    const r = await show(await deck(), popup, { retry: async (o) => { asked.push(o?.screen?.label); return answer } })
    const pdoc = popup.document
    expect(button(pdoc, 'Use both screens')).toBeNull()
    expect(pdoc.querySelector('[data-officeview-drag-hint]')).toBeNull()
    // The click in the popup gives the opener no activation: the request is refused, the opener offers the retry.
    button(pdoc, 'Swap displays').click()
    await flush()
    expect(asked).toEqual(['laptop'])
    const notice = () => r.host.querySelector<HTMLElement>('[data-officeview-show-notice][data-placement]')
    expect(notice()).not.toBeNull()
    expect(popup.moveTo).not.toHaveBeenCalled()
    answer = 'entered'
    q<HTMLButtonElement>(notice()!, 'button').click()
    await flush()
    expect(asked).toEqual(['laptop', 'laptop'])
    expect(notice()).toBeNull()
    expect(popup.moveTo).toHaveBeenCalledWith(1440, 0)
    // Swapped: a second swap goes back.
    button(pdoc, 'Swap displays').click()
    await flush()
    expect(asked.at(-1)).toBe('projector')
    r.s.exit()

    // Not yet granted, but the API exists: "Use both screens" asks on that click.
    preparedPlacement.delete(document)
    const details = { screens: [presenterScreen, audienceScreen] }
    const get = vi.fn(() => Promise.resolve(details))
    ;(window as { getScreenDetails?: unknown }).getScreenDetails = get
    const p2 = fakePopup()
    const u = await show(await deck(), p2, { retry: async () => 'entered' })
    expect(button(p2.document, 'Swap displays')).toBeNull()
    button(p2.document, 'Use both screens').click()
    expect(get).toHaveBeenCalledTimes(1)
    await flush()
    expect(p2.moveTo).toHaveBeenCalledWith(0, 0)
    expect(button(p2.document, 'Swap displays')).not.toBeNull()
    u.s.exit()

    // No Window Management API (and nothing prepared): the one-time drag hint, in the popup.
    delete (window as { getScreenDetails?: unknown }).getScreenDetails
    preparedPlacement.delete(document)
    const p3 = fakePopup()
    const h = await show(await deck(), p3)
    expect(p3.document.querySelector('[data-officeview-drag-hint]')).not.toBeNull()
    expect(button(p3.document, 'Use both screens')).toBeNull()
    h.s.exit()
  })

  describe('fix round 1', () => {
    it('I1: in kiosk, presenter input reaches the show; audience input stays blocked', async () => {
      const popup = fakePopup()
      const r = await show(await deck({ kiosk: true }), popup)
      expect(r.s.state.kiosk).toBe(true)
      const pdoc = popup.document
      // Audience keys on the host do nothing in kiosk.
      key(r.host, 'ArrowRight')
      key(r.host, 'b')
      await flush()
      expect(r.s.slideIndex).toBe(0)
      expect(r.s.state.screen).toBe('slide')
      // The presenter's Black screen button and keys work.
      button(pdoc, 'Black screen').click()
      await step(r.s)
      expect(r.s.state.screen).toBe('black')
      key(pdoc.body, 'w')
      await flush()
      expect(r.s.state.screen).toBe('slide')
      key(pdoc.body, 'w')
      await flush()
      expect(r.s.state.screen).toBe('white')
      key(pdoc.body, 'ArrowRight')
      await flush()
      expect(r.s.state.screen).toBe('slide')
      key(pdoc.body, 'ArrowRight')
      await flush()
      expect(r.s.slideIndex).toBe(1)
      r.s.exit()

      // The swapped-in view is presenter input too.
      const b = await show(await deck({ kiosk: true }), null)
      key(q(b.host, '[data-officeview-presenter-view]'), 'ArrowRight')
      await flush()
      expect(b.s.slideIndex).toBe(1)
      b.s.exit()
    })

    it('I2: allowPrint=false keeps the single-screen swap view (and its notes) out of print', async () => {
      const r = await show(await deck(), null, { protect: { print: false } })
      const box = q(r.host, '[data-officeview-presenter-swap]')
      expect(box.getAttribute('data-ov-print')).toBe('false')
      expect(box.querySelector('[data-officeview-presenter-notes]')).not.toBeNull()
      const css = readFileSync('src/styles/officeview.css', 'utf8')
      expect(css).toMatch(/@media print[\s\S]*\[data-ov-theme-root\] \[data-officeview-presenter-swap\]\[data-ov-print="false"\][\s\S]*display: none !important/)
      r.s.exit()
      const u = await show(await deck(), null)
      expect(q(u.host, '[data-officeview-presenter-swap]').getAttribute('data-ov-print')).toBeNull()
      u.s.exit()
    })

    it('M1: the preview hands its holds back when the show reaches its end', async () => {
      const popup = fakePopup()
      const r = await show(await deck(), popup)
      const model = r.s.presenterSource.model!
      r.s.goTo(2)
      await step(r.s)
      await flush()
      expect(previewTimeline(model, 2)).toBeDefined()
      r.s.next()
      await step(r.s)
      await flush()
      expect(r.s.state.slide).toBe('end')
      expect(previewTimeline(model, 2)).toBeUndefined()
      r.s.exit()
    })

    it('M2: Next repaints when the stage decodes its pictures after the first paint', async () => {
      const images: Array<CanvasImageSource | undefined> = []
      const calls: number[] = []
      vi.mocked(sessionDeps.stage).mockImplementation((deps) => ({
        ...recordingStage(),
        previewOf: (i: number) => { calls.push(i); return { slide: deps.doc.slides[i]!, state: new Map(), images, resolveFont: (f: string) => f, builds: [] } },
      }))
      const popup = fakePopup()
      const r = await show(await deck(), popup)
      await step(r.s)
      const before = calls.filter((i) => i === 1).length
      expect(before).toBeGreaterThan(0)
      await step(r.s)
      expect(calls.filter((i) => i === 1).length).toBe(before)
      // A picture arrives: the next frame repaints Next once.
      images[0] = document.createElement('canvas')
      await step(r.s)
      await step(r.s)
      expect(calls.filter((i) => i === 1).length).toBe(before + 1)
      r.s.exit()
    })

    it('M3: a window with more visible cells than the cap leases the visible ones first and marks the rest', () => {
      // 12 columns x 6 visible rows = 72 visible cells: the window starts at the first visible cell.
      expect(gridWindow({ top: GRID_CELL.h * 10, width: GRID_CELL.w * 12, height: GRID_CELL.h * 6 }, 300)).toEqual([120, 168])
      // A small box still keeps a row of margin either side.
      expect(gridWindow({ top: GRID_CELL.h * 10, width: GRID_CELL.w * 2, height: GRID_CELL.h * 2 }, 300)).toEqual([18, 26])
      const el = document.createElement('div')
      document.body.append(el)
      const root = renderInto(el, <SlideGrid count={60} current={0} hidden={() => false} thumb={() => { const c = document.createElement('canvas'); c.width = 320; c.height = 180; return c }} release={() => true} paint={() => {}} onJump={() => {}} />)
      const cells = [...el.querySelectorAll('[data-officeview-presenter-thumb]')]
      expect(cells.filter((c) => c.querySelector('canvas')).length).toBe(48)
      expect(cells[50]!.hasAttribute('data-unheld')).toBe(true)
      expect(cells[10]!.hasAttribute('data-unheld')).toBe(false)
      root.unmount()
    })

    it('M4: the presenter codes are classified explicitly', () => {
      expect(diagnosticKind({ code: 'presenter-paint', message: '' })).toBe('refused')
      expect(diagnosticKind({ code: 'presenter-thumbnail-approximate', message: '' })).toBe('approximate')
      expect(diagnosticKind({ code: 'presenter-styles-blocked', message: '' })).toBe('refused')
      expect(diagnosticKind({ code: 'placement-fullscreen-refused', message: '' })).toBe('refused')
    })

    it('S2-9: the panel groups agree with the diagnostic catalogue classes', () => {
      const BY_CLASS = { refused: 'refused', approximate: 'approximate', 'stand-in': 'approximate', info: 'other' } as const
      for (const [code, kind] of Object.entries(PANEL_KIND)) {
        // Every explicit entry is a catalogued code; only a resource code may be placed by presentation.
        expect(DIAGNOSTIC_CODES, code).toHaveProperty([code])
        const cls = DIAGNOSTIC_CODES[code]
        if (cls !== 'resource') expect(kind, code).toBe(BY_CLASS[cls])
      }
      // Every other catalogued code follows its class, whatever its wording.
      for (const [code, cls] of Object.entries(DIAGNOSTIC_CODES)) {
        if (cls === 'resource' || code in PANEL_KIND) continue
        expect(diagnosticKind({ code, message: '' }), code).toBe(BY_CLASS[cls])
      }
      // Wording that once misplaced a code: kiosk-restart is a refusal, not pending; timing-requires is a note.
      expect(diagnosticKind({ code: 'kiosk-restart', message: '' })).toBe('refused')
      expect(diagnosticKind({ code: 'timing-requires', message: '' })).toBe('other')
      expect(diagnosticKind({ code: 'media-codec', message: '' })).toBe('refused')
      expect(diagnosticKind({ code: 'constructor', message: '' })).toBe('other')
    })

    it('M5: swapping back hands focus to a focusable host', async () => {
      const r = await show(await deck(), undefined)
      r.host.removeAttribute('tabindex')
      key(r.host, 'F5', { altKey: true })
      await flush()
      key(r.host, 'F5', { altKey: true })
      await flush()
      expect(r.host.getAttribute('tabindex')).toBe('-1')
      expect(document.activeElement).toBe(r.host)
      r.s.exit()
    })
  })
})

describe('PR #19 review 2', () => {
  it('the stage\'s mediaFrameBox is mediaBox as a fraction of the frame (the real stage, letterboxed)', async () => {
    vi.restoreAllMocks()
    const { installShowSeams, loadDeck, startShow } = await import('./helpers/slideshow-show-rig')
    // 4:3 slide on a 16:9 window: pillarboxed, so the CSS box and the frame fraction differ by the letterbox.
    const seams = installShowSeams({ width: 1280, height: 720 })
    try {
      const shape = { id: 2, prst: 'rect', off: ['914400', '457200'] as [string, string], ext: ['2743200', '1371600'] as [string, string] }
      const doc = await loadDeck(await buildPptxDeck({ slides: [{ shapes: [shape] }] }))
      const r = await startShow(doc, { seams, size: { width: 1280, height: 720 } })
      const st = r.s.stage!
      const css = st.mediaBox!('2')!
      const f = st.mediaFrameBox!('2')!
      // 9144000 × 6858000 EMU: the shape sits at (1/10, 1/15) of the slide, 3/10 × 1/5 of it.
      const k = Math.min(1280 / 4, 720 / 3) // CSS px per slide quarter-width unit
      const sw = 4 * k, sh = 3 * k, ox = (1280 - sw) / 2, oy = (720 - sh) / 2
      expect(css.left).toBeCloseTo(ox + 0.1 * sw, 3)
      expect(css.top).toBeCloseTo(oy + sh / 15, 3)
      // The frame is the slide's backing: the fraction of the frame that the CSS box covers inside the letterbox.
      const frame = r.frameCanvas()!
      const fk = Math.min(1280 / frame.width, 720 / frame.height)
      const fx = (1280 - frame.width * fk) / 2, fy = (720 - frame.height * fk) / 2
      expect(f.x).toBeCloseTo((css.left - fx) / (frame.width * fk), 4)
      expect(f.y).toBeCloseTo((css.top - fy) / (frame.height * fk), 4)
      expect(f.w).toBeCloseTo(css.width / (frame.width * fk), 4)
      expect(f.h).toBeCloseTo(css.height / (frame.height * fk), 4)
      // And back: a kept frame box maps to the overlay's CSS box (what a resize re-places a carried video with).
      const back = st.frameBoxToCss!(f)!
      expect(back.left).toBeCloseTo(css.left, 4)
      expect(back.top).toBeCloseTo(css.top, 4)
      expect(back.width).toBeCloseTo(css.width, 4)
      expect(back.height).toBeCloseTo(css.height, 4)
      r.exit()
    } finally {
      seams.restore()
    }
  })

  it('the presenter mirror composites the playing video frame over the audience frame', async () => {
    // A video on shape 2 that starts with the slide; the stage places it in the middle quarter of the frame.
    const video = '<p:video><p:cMediaNode><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:video>'
    const bytes = await buildPptxDeck({ slides: [{ shapes: [box], media: [{ shapeId: 2, kind: 'video', ext: 'mp4', data: new Uint8Array(64).fill(7) }], timingXml: `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${video}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>` }, { shapes: [box] }] })
    const doc = await parsePptx(await OfficePackage.load(bytes))
    vi.spyOn(sessionDeps, 'stage').mockImplementation(() => ({ ...recordingStage(), mediaBox: () => ({ left: 10, top: 10, width: 20, height: 20 }), mediaFrameBox: () => ({ x: 0.25, y: 0.25, w: 0.5, h: 0.5 }) }))
    // A browser that decodes the clip (jsdom decodes nothing): the bytes still come through the lease as a Blob URL.
    const proto = HTMLMediaElement.prototype as unknown as Record<string, unknown>
    const saved = { canPlayType: proto.canPlayType, play: proto.play, pause: proto.pause, load: proto.load }
    const U = URL as unknown as Record<string, unknown>
    const savedUrl = { createObjectURL: U.createObjectURL, revokeObjectURL: U.revokeObjectURL }
    Object.assign(proto, { canPlayType: () => 'maybe', play: () => Promise.resolve(), pause() {}, load() {} })
    Object.assign(U, { createObjectURL: () => 'blob:mirror-video', revokeObjectURL() {} })
    try {
      const popup = fakePopup()
      const r = await show(doc, popup)
      await step(r.s)
      await step(r.s)
      const el = r.host.querySelector<HTMLVideoElement>('video[data-officeview-show-media]')
      expect(el?.getAttribute('src')).toBe('blob:mirror-video')
      const mirror = q<HTMLCanvasElement>(popup.document, '[data-officeview-presenter-current] canvas')
      const audience = r.host.querySelector<HTMLCanvasElement>('[data-officeview-show-canvas]')!
      const ctx = mirror.getContext('2d')!
      const draws = vi.spyOn(ctx, 'drawImage')
      await step(r.s)
      const frames = draws.mock.calls.filter((c) => c[0] === el)
      expect(frames.length).toBeGreaterThan(0)
      // The video's box in the audience frame, mapped through the mirror's fit.
      const s = Math.min(mirror.width / audience.width, mirror.height / audience.height)
      const dx = (mirror.width - audience.width * s) / 2, dy = (mirror.height - audience.height * s) / 2
      const [, x, y, w, h] = frames[0] as unknown as [unknown, number, number, number, number]
      expect(x).toBeCloseTo(dx + 0.25 * audience.width * s, 6)
      expect(y).toBeCloseTo(dy + 0.25 * audience.height * s, 6)
      expect(w).toBeCloseTo(0.5 * audience.width * s, 6)
      expect(h).toBeCloseTo(0.5 * audience.height * s, 6)
      r.s.exit()
    } finally {
      Object.assign(proto, saved)
      Object.assign(U, savedUrl)
    }
  })
})

describe('PR #19 review 4', () => {
  it('a stale prime callback cannot forget the hold of a newer request for the same slide', async () => {
    const { syncPrimeHolds } = await import('../src/slideshow/presenter/PresenterView')
    const held = new Map<number, object>()
    const pending: Array<(ok: boolean) => void> = []
    const log: string[] = []
    const io = {
      release: (i: number) => log.push(`release:${i}`),
      prime: (i: number) => { log.push(`prime:${i}`); return new Promise<boolean>((res) => pending.push(res)) },
      primed: () => log.push('primed'),
      forgotten: () => log.push('forgotten'),
    }
    syncPrimeHolds(held, new Set([3]), io)
    // The preview leaves slide 3 while it primes, then comes back: a second request for it.
    syncPrimeHolds(held, new Set([4]), io)
    syncPrimeHolds(held, new Set([3]), io)
    expect(log).toEqual(['prime:3', 'release:3', 'prime:4', 'release:4', 'prime:3'])
    const newer = held.get(3)
    // The first prime settles late (the release cancelled it: false): it must not touch the newer hold.
    pending[0]!(false)
    await Promise.resolve(); await Promise.resolve()
    expect(held.get(3)).toBe(newer)
    expect(log).not.toContain('forgotten')
    // Nor may a stale success count as the newer request's.
    pending[1]!(true)
    await Promise.resolve(); await Promise.resolve()
    expect(log).not.toContain('primed')
    // The newer request's own outcome still lands.
    pending[2]!(false)
    await Promise.resolve(); await Promise.resolve()
    expect(held.has(3)).toBe(false)
    expect(log.filter((l) => l === 'forgotten')).toHaveLength(1)
  })
})

describe('PR #19 review 4 (carried video)', () => {
  it('a video carried to the next slide (numSld) keeps the geometry its overlay shows in the mirror', async () => {
    // Slide 1's video on shape 2 plays across two slides; slide 2 has its own, unrelated shape 2 elsewhere.
    const video = '<p:video><p:cMediaNode numSld="2"><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cMediaNode></p:video>'
    const bytes = await buildPptxDeck({ slides: [
      { shapes: [box], media: [{ shapeId: 2, kind: 'video', ext: 'mp4', data: new Uint8Array(64).fill(7) }], timingXml: `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${video}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>` },
      { shapes: [box] },
    ] })
    const doc = await parsePptx(await OfficePackage.load(bytes))
    let shown = 0
    const boxes = [{ x: 0.25, y: 0.25, w: 0.5, h: 0.5 }, { x: 0, y: 0.75, w: 0.1, h: 0.1 }]
    vi.spyOn(sessionDeps, 'stage').mockImplementation(() => ({
      ...recordingStage(),
      async enter(m) { shown = m.index },
      mediaBox: () => ({ left: 10, top: 10, width: 20, height: 20 }),
      mediaFrameBox: () => boxes[shown],
    }))
    const proto = HTMLMediaElement.prototype as unknown as Record<string, unknown>
    const saved = { canPlayType: proto.canPlayType, play: proto.play, pause: proto.pause, load: proto.load }
    const U = URL as unknown as Record<string, unknown>
    const savedUrl = { createObjectURL: U.createObjectURL, revokeObjectURL: U.revokeObjectURL }
    Object.assign(proto, { canPlayType: () => 'maybe', play: () => Promise.resolve(), pause() {}, load() {} })
    Object.assign(U, { createObjectURL: () => 'blob:carried-video', revokeObjectURL() {} })
    try {
      const popup = fakePopup()
      const r = await show(doc, popup)
      await step(r.s)
      await step(r.s)
      const el = r.host.querySelector<HTMLVideoElement>('video[data-officeview-show-media]')!
      expect(el.getAttribute('src')).toBe('blob:carried-video')
      // Slide 2: the clip plays on, where the audience still sees it (its overlay was not moved).
      r.s.next()
      await step(r.s)
      expect(shown).toBe(1)
      expect(el.isConnected).toBe(true)
      const mirror = q<HTMLCanvasElement>(popup.document, '[data-officeview-presenter-current] canvas')
      const audience = r.host.querySelector<HTMLCanvasElement>('[data-officeview-show-canvas]')!
      const draws = vi.spyOn(mirror.getContext('2d')!, 'drawImage')
      await step(r.s)
      const frames = draws.mock.calls.filter((c) => c[0] === el)
      expect(frames.length).toBeGreaterThan(0)
      const s = Math.min(mirror.width / audience.width, mirror.height / audience.height)
      const dx = (mirror.width - audience.width * s) / 2, dy = (mirror.height - audience.height * s) / 2
      const [, x, y, w, h] = frames[0] as unknown as [unknown, number, number, number, number]
      expect(x).toBeCloseTo(dx + 0.25 * audience.width * s, 6)
      expect(y).toBeCloseTo(dy + 0.25 * audience.height * s, 6)
      expect(w).toBeCloseTo(0.5 * audience.width * s, 6)
      expect(h).toBeCloseTo(0.5 * audience.height * s, 6)
      r.s.exit()
    } finally {
      Object.assign(proto, saved)
      Object.assign(U, savedUrl)
    }
  })
})

describe('PR #19 review 9', () => {
  it('full screen entered through a placement retry updates the surface and removes the refused notice', async () => {
    const presenterScreen = { availLeft: 0, availTop: 0, availWidth: 1440, availHeight: 900, isPrimary: true, label: 'laptop' }
    const audienceScreen = { availLeft: 1440, availTop: 0, availWidth: 1920, availHeight: 1080, label: 'projector' }
    ;(window as { getScreenDetails?: unknown }).getScreenDetails = vi.fn(() => Promise.resolve({ screens: [presenterScreen, audienceScreen] }))
    const popup = fakePopup()
    // The first request was refused: the show runs in the window, with the notice.
    const r = await show(await deck(), popup, { fullscreen: 'refused', retry: async () => 'entered' })
    const refused = () => r.host.querySelector('[data-officeview-show-notice]:not([data-placement])')
    expect(r.s.surface).toBe('in-window')
    expect(refused()).not.toBeNull()
    // "Use both screens" in the presenter window enters full screen on the audience screen.
    button(popup.document, 'Use both screens').click()
    await flush()
    expect(r.s.surface).toBe('fullscreen')
    expect(refused()).toBeNull()
    r.s.exit()
  })
})

describe('Presenter View on the kit (restyle stage 4, S4-R7, S4-R8)', () => {
  const COLOUR = /^ov:text-(text|muted|icon|accent|on-accent|inherit)$/
  const BACKGROUND = /^ov:bg-/
  const BORDER = /^ov:border(-0)?$/
  const missing = (els: Element[]) => els.flatMap((el) => {
    const classes = [...el.classList]
    const label = el.getAttribute('aria-label') ?? el.textContent ?? el.tagName
    // padding on both axes: a lone ov:px-* lets a host rule set the block padding
    const padded = classes.some((c) => /^ov:p-/.test(c)) || (classes.some((c) => /^ov:px-/.test(c)) && classes.some((c) => /^ov:py-/.test(c)))
    return [
      ...(padded ? [] : [`${label}: padding`]),
      ...([['colour', COLOUR], ['background', BACKGROUND], ['border', BORDER]] as const).filter(([, re]) => !classes.some((c) => re.test(c))).map(([w]) => `${label}: ${w}`),
    ]
  })
  const hasAll = (el: Element | null, cls: string) => {
    expect(el).not.toBeNull()
    const missingCls = cls.split(/\s+/).filter((c) => c && !el!.classList.contains(c))
    expect(missingCls).toEqual([])
  }
  const controls = (root: ParentNode) => [...root.querySelectorAll('[data-officeview-presenter-view] :is(button, input, select, textarea)')]

  it('the presenter view is a dark theme root', async () => {
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const view = q(popup.document, 'section[data-officeview-presenter-view]')
    expect(view.hasAttribute('data-ov-theme-root')).toBe(true)
    expect(view.getAttribute('data-ov-theme')).toBe('dark')
    r.s.exit()
    // The single-screen swap view is forced dark too, inside the host's own theme root.
    const b = await show(await deck(), null)
    const swap = q(b.host, 'section[data-officeview-presenter-view]')
    expect(swap.hasAttribute('data-ov-theme-root')).toBe(true)
    expect(swap.getAttribute('data-ov-theme')).toBe('dark')
    b.s.exit()
  })

  it('every presenter control carries kit classes and the §6.8 colour, background, padding and border utilities', async () => {
    // Window host with the Window Management API (Use both screens), grid open.
    const presenterScreen = { availLeft: 0, availTop: 0, availWidth: 1440, availHeight: 900, isPrimary: true, label: 'laptop' }
    const audienceScreen = { availLeft: 1440, availTop: 0, availWidth: 1920, availHeight: 1080, label: 'projector' }
    ;(window as { getScreenDetails?: unknown }).getScreenDetails = vi.fn(() => Promise.resolve({ screens: [presenterScreen, audienceScreen] }))
    const popup = fakePopup()
    const r = await show(await deck({ hidden: 1 }), popup, { retry: async () => 'entered' })
    const pdoc = popup.document
    button(pdoc, 'See all slides').click()
    await flush()
    const win = controls(pdoc)
    const labels = win.map((el) => el.getAttribute('aria-label'))
    expect(labels).toEqual(expect.arrayContaining(['Pause timer', 'Reset timer', 'Smaller notes text', 'Larger notes text', 'Previous slide', 'Next slide', 'Black screen', 'See all slides', 'Go to slide', 'Use both screens', 'End show', 'Close all slides', 'Slide 1', 'Slide 2 (hidden)', 'Slide 3']))
    expect(missing(win)).toEqual([])
    // After placement: Swap displays.
    button(pdoc, 'Use both screens').click()
    await flush()
    expect(button(pdoc, 'Swap displays')).not.toBeNull()
    expect(missing(controls(pdoc))).toEqual([])
    hasAll(button(pdoc, 'Swap displays'), buttonCls('outline'))
    r.s.exit()

    // Swap host: Audience view.
    delete (window as { getScreenDetails?: unknown }).getScreenDetails
    const b = await show(await deck(), null)
    expect(button(b.host, 'Show audience view')).not.toBeNull()
    expect(missing(controls(b.host))).toEqual([])
    hasAll(button(b.host, 'Show audience view'), buttonCls('outline'))
    b.s.exit()

    // No API: the drag hint's Dismiss, in the hint slot inside the view.
    preparedPlacement.delete(document)
    const p3 = fakePopup()
    const h = await show(await deck(), p3)
    const dismiss = q<HTMLButtonElement>(p3.document, '[data-officeview-presenter-view] [data-officeview-drag-hint] button')
    expect(dismiss).not.toBeNull()
    expect(missing([dismiss])).toEqual([])
    h.s.exit()
  })

  it('Next is the primary button, Pause and Reset are ghost, Black screen shows its pressed state through aria-pressed utilities', async () => {
    const popup = fakePopup()
    const r = await show(await deck(), popup)
    const pdoc = popup.document
    hasAll(button(pdoc, 'Next slide'), buttonCls('default'))
    for (const name of ['Previous slide', 'See all slides', 'End show']) hasAll(button(pdoc, name), buttonCls('outline'))
    hasAll(button(pdoc, 'Black screen'), `${buttonCls('outline')} ov:aria-pressed:bg-accent ov:aria-pressed:text-on-accent`)
    for (const name of ['Pause timer', 'Reset timer', 'Smaller notes text', 'Larger notes text']) hasAll(button(pdoc, name), buttonCls('ghost', 'sm'))
    hasAll(q(pdoc, 'input[aria-label="Go to slide"]'), `${inputBaseCls} ov:w-20`)
    button(pdoc, 'See all slides').click()
    await flush()
    hasAll(button(pdoc, 'Close all slides'), buttonCls('outline', 'sm'))
    hasAll(q(pdoc, '[data-officeview-presenter-grid] button[data-slide="0"]'), `ov:border ov:border-border ov:bg-surface ov:text-text ov:p-1 ov:rounded-control ov:cursor-pointer ov:hover:bg-hover ${focusRing}`)
    // Visible text stays.
    expect(button(pdoc, 'Next slide').textContent).toBe('Next')
    expect(button(pdoc, 'Pause timer').textContent).toBe('Pause')
    r.s.exit()
  })

  it('the presenter stylesheet has no Fluent greys and no generic control rule', () => {
    const css = readFileSync('src/styles/officeview.css', 'utf8')
    const start = css.indexOf('/* Presenter View (slideshow S2-5)')
    const end = css.indexOf('@import "tailwindcss/utilities.css"')
    expect(start).toBeGreaterThan(0)
    expect(end).toBeGreaterThan(start)
    const block = css.slice(start, end)
    for (const grey of ['#201f1e', '#2b2a29', '#3b3a39', '#605e5c', '#c8c6c4', '#a19f9d']) expect(block).not.toContain(grey)
    expect(block).not.toContain('[data-officeview-presenter-view] button,')
    expect(block).not.toMatch(/\[data-officeview-presenter-view\] button(\[aria-pressed="true"\]|:disabled)?\s*\{/)
    // The view's chrome reads the (forced dark) tokens.
    expect(block).toMatch(/\[data-officeview-presenter-view\] \{[^}]*background: var\(--ov-color-chrome\);[^}]*color: var\(--ov-color-text\);[^}]*font: 14px\/1\.4 var\(--ov-font-family\);/)
    // The focus rule only covers what has no kit focus ring.
    expect(block).toContain('[data-ov-theme-root] [data-officeview-presenter-view] [tabindex]:not(button):focus-visible {\n  outline: 2px solid var(--ov-color-ring);\n  outline-offset: 2px;\n}')
    // The view fills the popup window: its own ring is inset, or the window edge clips it.
    expect(block).toContain('[data-ov-theme-root] [data-officeview-presenter-view]:focus-visible {\n  outline: 2px solid var(--ov-color-ring);\n  outline-offset: -2px;\n}')
    // The grid's thumbnail rule keeps only geometry.
    const thumb = /\[data-officeview-presenter-grid\] li button \{([^}]*)\}/.exec(block)![1]!
    expect(thumb).not.toMatch(/padding|background|color|border/)
  })
})

// Restyle stage 5 (S5-P6, deliberate change f): on a phone-width window the presenter is one column.
describe('Presenter View on a phone (restyle stage 5)', () => {
  it('the presenter stylesheet stacks the panes under 640 px', () => {
    const css = readFileSync('src/styles/officeview.css', 'utf8')
    const at = css.indexOf('@media (max-width: 640px)')
    expect(at).toBeGreaterThan(0)
    // The block runs to its closing brace at the start of a line.
    const block = css.slice(at, css.indexOf('\n}', at) + 2)
    expect(block).not.toContain('orientation')
    expect(block).toMatch(/\[data-ov-theme-root\] \[data-officeview-presenter-panes\] \{[^}]*grid-template-columns: minmax\(0, 1fr\);[^}]*grid-template-rows: auto auto minmax\(0, 1fr\);?[^}]*\}/)
    expect(block).toMatch(/\[data-ov-theme-root\] \[data-officeview-presenter-current\] \{[^}]*grid-row: auto;?[^}]*\}/)
    expect(block).toMatch(/\[data-ov-theme-root\] \[data-officeview-presenter-next\] \{[^}]*max-width: 50%;?[^}]*\}/)
    // The print rules stay.
    expect(css).toMatch(/@media print[\s\S]*\[data-ov-theme-root\]\[data-officeview-presenter\]\[data-ov-print="false"\]/)
  })
})
