// @vitest-environment jsdom
/** The slideshow and Presenter View in another language. The streamed show's own states are in stream/remote-show.test.tsx. */
import { cleanup, render } from '@testing-library/react'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { preparedPlacement, type ShowStart } from '../src/components/present'
import { OfficePackage } from '../src/core/zip'
import { marked } from '../src/debug/marked'
import { show as words } from '../src/i18n/en/show'
import { fmt } from '../src/i18n/fmt'
import de from '../src/i18n/locales/de'
import { EN } from '../src/i18n/say'
import type { TextSource } from '../src/i18n/types'
import { parsePptx, pptxPackageHandle } from '../src/pptx/parse'
import { runShow } from '../src/slideshow'
import { ManualClock } from '../src/slideshow/clock'
import { createDiagnosticSink, DIAGNOSTIC_CODES } from '../src/slideshow/diagnostics'
import { sessionDeps } from '../src/slideshow/player/session'
import type { Stage } from '../src/slideshow/player/stage'
import { described, DiagnosticsPanel } from '../src/slideshow/presenter/diagnostics'
import { NotesPane } from '../src/slideshow/presenter/notes'
import { diagnosePlacement } from '../src/slideshow/presenter/screens'
import { formatWallClock } from '../src/slideshow/presenter/timer'
import type { SlideShowDiagnostic } from '../src/slideshow/types'
import { showWords } from '../src/slideshow/words'
import { buildPptxDeck } from '../src/testdata/ooxml-builders'
import { unmarked } from './helpers/unmarked'

const MARKED: TextSource = { tag: 'qps', table: marked, f: fmt('en-US') }
const DE: TextSource = { tag: 'de', table: de, f: fmt('de') }
const WALL = new Date(2026, 9, 23, 14, 5).getTime()
/** The time is written by the browser's own tables, which have no marks. */
const CLOCK = '[data-officeview-presenter-clock]'

const stage = (): Stage => ({
  leave() {}, async enter() {}, slideTime: (t: number) => t, frame: () => undefined, stateAt: () => new Map(),
  plan: undefined, toSlide: () => undefined, runAt: () => undefined, resize() {}, level: 'full', backend: 'canvas2d', backingStore: { w: 1, h: 1, dpr: 1 }, transition: undefined, inspect: () => ({ current: undefined, slides: [], lastDraws: [] }), dispose() {},
} as unknown as Stage)
beforeEach(() => {
  vi.spyOn(sessionDeps, 'clock').mockImplementation(() => new ManualClock())
  vi.spyOn(sessionDeps, 'stage').mockImplementation(stage)
  vi.spyOn(sessionDeps, 'frames').mockImplementation(() => () => {})
  vi.spyOn(sessionDeps, 'now').mockImplementation(() => 0)
  vi.spyOn(sessionDeps, 'wall').mockImplementation(() => WALL)
})
afterEach(() => { cleanup(); vi.restoreAllMocks(); document.body.replaceChildren(); preparedPlacement.delete(document); localStorage.clear(); delete (window as { getScreenDetails?: unknown }).getScreenDetails })
const flush = async () => { for (let i = 0; i < 20; i++) await new Promise((r) => setTimeout(r, 0)) }

function fakePopup(): Window {
  const t = new EventTarget() as unknown as Window & { closed: boolean }
  Object.assign(t, { document: document.implementation.createHTMLDocument(''), closed: false, moveTo: vi.fn(), resizeTo: vi.fn(), close() { if (t.closed) return; t.closed = true; t.dispatchEvent(new Event('pagehide')) } })
  return t
}
/** The titles and the notes are of the file: digits, which the marks do not catch. */
async function start(text: TextSource | undefined, o: Partial<ShowStart> = {}) {
  const shape = { id: 2, prst: 'rect', off: ['0', '0'] as [string, string], ext: ['914400', '914400'] as [string, string] }
  const doc = await parsePptx(await OfficePackage.load(await buildPptxDeck({ slides: [{ shapes: [shape], notes: [['2026']] }, { shapes: [shape], hidden: true }, { shapes: [shape] }] })))
  const host = document.createElement('div')
  host.tabIndex = -1
  document.body.append(host)
  const ac = new AbortController()
  const s = await runShow({
    doc, handle: pptxPackageHandle(doc), host, token: { release() {}, released: false, owns: () => false },
    platform: { hasActivation: () => true, requestFullscreen: async () => {}, exitFullscreen: async () => {}, fullscreenElement: () => null, open: () => null },
    fullscreen: Promise.resolve('refused'), retryFullscreen: async () => 'refused', from: 'beginning', motion: 'auto', text,
    callbacks: { currentSlide: () => 0, restoreFocus() {}, scrollToSlide() {} }, signal: ac.signal, generation: 1, cleanup: () => ac.abort(), ...o,
  } as ShowStart)
  await flush()
  return { s, host }
}
const click = async (root: ParentNode, name: string) => {
  const b = [...root.querySelectorAll('button')].find((el) => (el.getAttribute('aria-label') ?? el.textContent) === name)
  expect(b, name).toBeTruthy()
  b!.click()
  await flush()
}

describe('a show in another language', () => {
  it('says only its messages: the surface, the notice, the menu and the swapped-in Presenter View', async () => {
    const { s, host } = await start(MARKED, { popup: null })
    const off = s.onSummon(() => {}), clean = (state: string) => expect(unmarked(host, CLOCK), state).toEqual([])
    expect(host.querySelector('[data-officeview-show-notice]')!.textContent).toContain(marked['show.noFullscreen'])
    clean('at the start')
    for (const name of ['show.timerPause', 'show.timerResume', 'show.timerReset', 'show.seeAll'] as const) { await click(host, marked[name]); clean(name) }
    expect(host.querySelector('[data-slide="1"]')!.getAttribute('aria-label')).toBe(marked['show.slideHidden']({ n: 2 }, MARKED.f))
    await click(host, marked['show.closeAll'])
    await click(host, marked['show.showAudience'])
    clean('the audience view')
    s.next()
    s.next()
    await flush()
    expect(host.querySelector('[data-officeview-show-live]')!.textContent).toBe(marked['show.endClick'])
    clean('the end')
    for (const canvas of host.querySelectorAll('canvas')) expect(canvas.closest('[lang]')).toBeNull()
    off()
    s.exit()
  })
  it('says only its messages in the presenter window, with its title and hints', async () => {
    const popup = fakePopup(), pdoc = popup.document
    const { s } = await start(MARKED, { popup, presenterView: true })
    expect(pdoc.title).toBe(marked['show.presenterView'])
    expect(pdoc.querySelector('[data-officeview-drag-hint]')!.textContent).toContain(marked['show.dragHint'])
    expect(unmarked(pdoc.body, CLOCK)).toEqual([])
    for (const canvas of pdoc.querySelectorAll('canvas')) expect(canvas.closest('[lang]')).toBeNull()
    s.exit()
  })
  it('asks in its language for the click that moves the show', async () => {
    const screen = { availWidth: 800, availHeight: 600, availLeft: 0, availTop: 0 }
    preparedPlacement.set(document, { popupFeatures: 'popup', audienceScreen: screen, presenterScreen: { ...screen, availLeft: 800 } })
    const popup = fakePopup()
    const { s, host } = await start(MARKED, { popup, presenterView: true, fullscreen: Promise.resolve('entered') })
    await click(popup.document, marked['show.swap'])
    expect(host.querySelector('[data-placement]')!.textContent).toContain(marked['show.moveNeedsClick'])
    expect(unmarked(host, CLOCK)).toEqual([])
    expect(unmarked(popup.document.body, CLOCK)).toEqual([])
    s.exit()
  })
  it('is in English without a language, with nothing marked by one', async () => {
    const { s, host } = await start(undefined, { popup: null })
    expect(host.querySelector('[data-officeview-presenter-status]')!.textContent).toBe('Slide 1 of 3')
    expect(host.querySelector('[lang]')).toBeNull()
    s.exit()
  })
  it('takes the host\'s own words', async () => {
    const { s, host } = await start({ ...EN, over: { 'show.endShow': 'Stop' } }, { popup: null })
    expect(host.querySelector('button[aria-label=Stop]')!.textContent).toBe('Stop')
    s.exit()
  })
})

describe('Presenter View', () => {
  it('writes the time of day as the language does, and as the browser does without one', () => {
    expect(formatWallClock(WALL, showWords(DE).f)).toBe('14:05')
    expect(formatWallClock(WALL, showWords(EN).f)).toBe(new Date(WALL).toLocaleTimeString(undefined, { hour: 'numeric', minute: '2-digit' }))
  })
  const text = (key: 'show.noteMemory' | 'show.noteTransition') => (de[key] as () => string)()
  const items = (list: SlideShowDiagnostic[], source: TextSource) => {
    const ui = render(<DiagnosticsPanel list={list} words={showWords(source)} />)
    const found = [...ui.container.querySelectorAll('li')].map((li) => [li.textContent, li.closest('[lang]')?.getAttribute('lang') ?? null])
    cleanup()
    return found
  }
  it('tells every note in the language, and in English as the show wrote it', () => {
    const effect = { code: 'text-build-whole', slideIndex: 1, message: 'Text by letter plays whole' }
    const media = { code: 'media-codec', message: 'The browser cannot decode this audio (audio/x-foo); the poster stays' }
    const refused = { code: 'fullscreen-refused', message: words['show.fullscreenRefused'] }
    expect(items([refused], DE)).toEqual([[de['show.fullscreenRefused'], 'de']])
    expect(items([media], DE)[0]![0]).toMatch(/^Der Browser kann .* nicht abspielen\.$/)
    expect(items([effect], DE)).toEqual([[`Folie 2: ${text('show.noteMemory')}`, 'de']])
    expect(items([{ code: 'transition-unknown', message: 'x' }, { code: 'transition-inherited', message: 'y' }], DE)).toEqual([[text('show.noteTransition'), 'de'], [text('show.noteTransition'), 'de']])
    expect(items([{ code: 'transition-unknown', message: 'x' }, { code: 'transition-extension', message: 'y' }], DE)).toHaveLength(1)
    expect(items([{ code: 'transition-unknown', message: 'x' }, { code: 'transition-extension', message: 'y' }], EN)).toHaveLength(2)
    expect(items([refused, media, effect], EN)).toEqual([[refused.message, null], [media.message, null], [`Slide 2: ${effect.message}`, null]])
  })
  it('knows every outcome of placing the windows', () => {
    for (const reason of ['permission-denied', 'api-missing', 'single-screen', 'failed', 'fullscreen-refused'] as const) {
      const said = items([diagnosePlacement(reason, createDiagnosticSink())!], MARKED)
      expect(said[0]![0], reason).toMatch(/^⟦.*⟧$/)
    }
  })
  it('names the notes, whose text keeps no language', () => {
    for (const notes of [[], [{ level: 0, text: '2026' }], ...(['loading', 'ready', 'error'] as const).map((state) => ({ kind: 'image' as const, state, paint() {} }))]) {
      const ui = render(<NotesPane notes={notes as never} selectable words={showWords(MARKED)} />)
      expect(unmarked(ui.container)).toEqual([])
      cleanup()
    }
    const ui = render(<NotesPane notes={[{ level: 0, text: '2026' }] as never} selectable words={showWords(DE)} />)
    expect(ui.getByText('2026').closest('[lang]')).toBeNull()
  })
})

it('has a sentence for every note the show can make', () => {
  const words = showWords(DE)
  for (const code of Object.keys(DIAGNOSTIC_CODES)) expect(described({ code, message: 'RAW' }, words), code).not.toContain('RAW')
  // The windows' own sentences are known by their text; a wrong slide number comes from the host.
  expect(Object.keys(DIAGNOSTIC_CODES).filter((code) => described({ code, message: 'RAW' }, words) === (de['show.noteOther'] as () => string)()).sort())
    .toEqual(['fullscreen-refused', 'invalid-slide', 'placement-api-missing', 'placement-failed', 'placement-fullscreen-refused', 'placement-permission-denied', 'placement-single-screen', 'popup-blocked'])
})
