/**
 * The seven tools against the real viewer: <OfficeDoc> in jsdom with built docx, xlsx and pptx files and the real
 * painter, controller and show. Runs from the root vitest config (jsdom); the package's own config runs only *.test.ts.
 */
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest'
import { act, cleanup, render, waitFor } from '@testing-library/react'
import { createRef } from 'react'
import { OfficeDoc } from '../../../src/components/OfficeDoc'
import type { OfficeViewerHandle, PresentPlatform } from '../../../src/components/present'
import { sessionDeps } from '../../../src/slideshow/player/session'
import { ManualClock } from '../../../src/slideshow/clock'
import type { Stage } from '../../../src/slideshow/player/stage'
import { OfficePackage } from '../../../src/core/zip'
import { parseDocx } from '../../../src/docx/parse'
import { parsePptx } from '../../../src/pptx/parse'
import { parseXlsx } from '../../../src/xlsx/parse'
import type { DocxDocument } from '../../../src/docx/types'
import { buildDocx, buildPptxDeck, buildXlsx } from '../../../src/testdata/ooxml-builders'
import { mockViewerLayout } from '../../../tests/helpers/paged-viewer'
import { afterTrackingFrame, withTrackingFrames } from '../../../tests/helpers/tracking-frames'
import { FIRST_PAINT_TEST, FIRST_PAINT_WAIT } from '../../../tests/helpers/viewer-timing'
import { createDocumentTools } from '../src/index'
import { CONTROLS } from '../src/ui/clearance'
import type { DocumentToolsOptions } from '../src/index'

const FILLER = 'Filler line to push the text onto a second page of the document.'

/** "Introduction" (heading 1), a fox sentence, "Details" (heading 2), a second fox, then filler past one page. */
async function foxDoc(title = 'Introduction'): Promise<DocxDocument> {
  const paragraphs = [title, 'The quick brown fox jumps over the lazy dog.', 'Details', 'A fox again.', ...Array.from({ length: 80 }, () => FILLER)]
  const doc = await parseDocx(await OfficePackage.load(await buildDocx(paragraphs.map((text) => ({ runs: [{ text }] })))))
  const blocks = doc.sections[0].blocks as unknown as Array<{ paragraph?: { outlineLevel?: number } }>
  blocks[0].paragraph!.outlineLevel = 0
  blocks[2].paragraph!.outlineLevel = 1
  return doc
}

async function book() {
  return parseXlsx(await OfficePackage.load(await buildXlsx([
    {
      name: 'Data',
      rows: [
        { r: 1, cells: [{ ref: 'A1', v: 0, t: 's' }, { ref: 'B1', v: 1, t: 's' }] },
        { r: 2, cells: [{ ref: 'A2', v: 2, t: 's' }, { ref: 'B2', v: 42 }] },
      ],
    },
    { name: 'Notes', rows: [{ r: 1, cells: [{ ref: 'A1', v: 3, t: 's' }] }] },
  ], ['Name', 'Amount', 'Rent', 'note'])))
}

async function deck() {
  return parsePptx(await OfficePackage.load(await buildPptxDeck({ slides: [0, 1, 2].map(() => ({ shapes: [] })) })))
}

let restoreLayout: () => void
beforeEach(() => { restoreLayout = mockViewerLayout({ width: 1000, height: 800 }) })
afterEach(() => { cleanup(); restoreLayout(); vi.restoreAllMocks() })

async function mountDoc(props: Record<string, unknown>, ready: (container: HTMLElement) => void) {
  const ref = createRef<OfficeViewerHandle>()
  const ui = render(<OfficeDoc ref={ref} {...(props as { document: DocxDocument })} />)
  await waitFor(() => ready(ui.container), FIRST_PAINT_WAIT)
  await waitFor(() => expect(ref.current).toBeTruthy())
  return { ui, ref }
}

const pagesPainted = (min: number) => (container: HTMLElement) => expect(container.querySelectorAll('canvas').length).toBeGreaterThanOrEqual(min)

describe('the controls the floating button stays clear of', () => {
  const marked = (container: HTMLElement) => [...container.querySelectorAll(CONTROLS)]
  const inside = (container: HTMLElement, name: string) => marked(container).some((el) => el.matches(`[aria-label="${name}"]`) || el.querySelector(`[aria-label="${name}"]`))

  test('a page viewer marks its dock and its zoom controls', FIRST_PAINT_TEST, async () => {
    const { ui } = await mountDoc({ document: await foxDoc() }, pagesPainted(2))
    await waitFor(() => expect(inside(ui.container, 'Next page')).toBe(true), FIRST_PAINT_WAIT)
    expect(inside(ui.container, 'Zoom in')).toBe(true)
  })

  test('an interactive sheet marks its worksheet tabs and its zoom controls', FIRST_PAINT_TEST, async () => {
    const { ui } = await mountDoc({ document: await book(), interactiveSheets: true }, (container) => expect(container.querySelector('[role=tab]')).toBeTruthy())
    expect(marked(ui.container)).toContain(ui.container.querySelector('[role=tab]'))
    expect(inside(ui.container, 'Zoom in')).toBe(true)
  })
})

describe('a docx', () => {
  test('get_outline, get_text, search, show_match and go_to answer from the real controller', FIRST_PAINT_TEST, async () => {
    const { ui, ref } = await mountDoc({ document: await foxDoc() }, pagesPainted(2))
    const tools = createDocumentTools(ref)

    const outline = await tools.run('get_outline', {}) as Record<string, unknown>
    expect(outline).toMatchObject({ kind: 'document', copy_allowed: true, truncated: false })
    expect(outline.count).toBeGreaterThanOrEqual(2)
    expect((outline.headings as Array<{ text: string }>).map((h) => h.text)).toEqual(['Introduction', 'Details'])

    const c = await ref.current!.controller()
    const full = await c.text({ page: 0 })
    if ('error' in full) throw new Error(full.message)
    const text = await tools.run('get_text', { page: 1 })
    expect(text).toEqual({ page: 1, text: full.text, truncated: false })
    expect(full.text).toContain('The quick brown fox')

    const found = await tools.run('search', { query: 'fox' }) as { total: number; truncated: boolean; matches: Array<Record<string, unknown>> }
    expect(found).toMatchObject({ query: 'fox', total: 2, truncated: false })
    expect(found.matches.map((m) => [m.match, m.page])).toEqual([[1, 1], [2, 1]])
    expect(found.matches[0].snippet).toContain('fox')

    await withTrackingFrames(ui, async () => {
      expect(await afterTrackingFrame(tools.run('show_match', { match: 2 }))).toEqual({ match: 2, page: 1 })
      expect(await afterTrackingFrame(tools.run('go_to', { page: 2 }))).toEqual({ kind: 'document', page: 2, count: outline.count, presenting: false })
    })
    expect(c.where().page).toBe(1)
    expect(await tools.run('go_to', { page: 99 })).toMatchObject({ error: 'no-such-page' })
    expect(await tools.run('show_match', { match: 3 })).toMatchObject({ error: 'no-such-match' })
  })

  test('go_to past the end: the no-such-page message speaks the 1-based numbers the model used', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDoc({ document: await foxDoc() }, pagesPainted(2))
    const tools = createDocumentTools(ref)
    const answer = await tools.run('go_to', { page: 99 }) as { error: string; message: string }
    expect(answer.error).toBe('no-such-page')
    expect(answer.message).toContain('page 99')
    expect(answer.message).not.toMatch(/\b0 to\b|\b98\b/)
    const text = await tools.run('get_text', { page: 99 }) as { error: string; message: string }
    expect(text.error).toBe('no-such-page')
    expect(text.message).toContain('page 99')
    expect(text.message).not.toMatch(/\b0 to\b|\b98\b/)
  })

  test('show_match beyond the total: the message names the match the model sent and the numbers that exist', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDoc({ document: await foxDoc() }, pagesPainted(2))
    const tools = createDocumentTools(ref)
    await tools.run('search', { query: 'fox' })
    const answer = await tools.run('show_match', { match: 7 }) as { error: string; message: string }
    expect(answer.error).toBe('no-such-match')
    expect(answer.message).toContain('match 7')
    expect(answer.message).toContain('matches 1 to 2')
    expect(answer.message).not.toMatch(/\b0 to\b|\b6\b/)
  })

  test('get_text with a small textChars walks a page to its end by next_offset, and the pieces rejoin to the full text', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDoc({ document: await foxDoc() }, pagesPainted(2))
    const c = await ref.current!.controller()
    const full = await c.text({ page: 0 })
    if ('error' in full) throw new Error(full.message)
    const textChars = 97
    const tools = createDocumentTools(ref, { limits: { textChars } })
    const pieces: string[] = []
    let offset = 0
    for (let call = 0; call < 1000; call++) {
      const piece = await tools.run('get_text', { page: 1, offset }) as { text: string; truncated: boolean; next_offset?: number; total_chars?: number }
      expect(piece.text.length).toBeLessThanOrEqual(textChars)
      pieces.push(piece.text)
      if (!piece.truncated) {
        expect(piece.next_offset).toBeUndefined()
        break
      }
      expect(piece.total_chars).toBe(full.text.length)
      expect(piece.next_offset).toBe(offset + piece.text.length)
      offset = piece.next_offset!
    }
    expect(pieces.length).toBeGreaterThan(2)
    expect(pieces.join('')).toBe(full.text)
  })

  test('with allowCopy={false}: get_text answers text-unavailable, search has no snippets, get_outline carries no text', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDoc({ document: await foxDoc(), allowCopy: false }, pagesPainted(2))
    const tools = createDocumentTools(ref)
    expect(await tools.run('get_text', { page: 1 })).toMatchObject({ error: 'text-unavailable' })
    const found = await tools.run('search', { query: 'fox' }) as { total: number; matches: Array<Record<string, unknown>> }
    expect(found.total).toBe(2)
    for (const m of found.matches) expect(m).not.toHaveProperty('snippet')
    const outline = await tools.run('get_outline', {})
    expect(outline).toMatchObject({ kind: 'document', copy_allowed: false })
    expect(JSON.stringify(outline)).not.toMatch(/Introduction|Details/)
  })

  test('after the host swaps the document, the next call reads the new one', FIRST_PAINT_TEST, async () => {
    const { ui, ref } = await mountDoc({ document: await foxDoc('First title') }, pagesPainted(2))
    const tools = createDocumentTools(ref)
    expect(await tools.run('go_to', { page: 2 })).toMatchObject({ kind: 'document', page: 2 })
    const next = await foxDoc('Second title')
    ui.rerender(<OfficeDoc ref={ref} document={next} />)
    await waitFor(async () => {
      const outline = await tools.run('get_outline', {}) as { headings?: Array<{ text: string }> }
      expect(outline.headings?.map((h) => h.text)).toEqual(['Second title', 'Details'])
    }, FIRST_PAINT_WAIT)
  })
})

describe('an xlsx', () => {
  test('get_cells by name and by number, and go_to a sheet', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDoc({ document: await book(), interactiveSheets: true }, (container) => expect(container.querySelectorAll('[role="gridcell"]').length).toBeGreaterThan(0))
    const tools = createDocumentTools(ref)
    expect(await tools.run('get_outline', {})).toMatchObject({ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'] })
    expect(await tools.run('get_cells', { sheet: 'Data', range: 'A1:B2' })).toEqual({
      sheet: 'Data',
      range: 'A1:B2',
      cells: [{ ref: 'A1', text: 'Name' }, { ref: 'B1', text: 'Amount' }, { ref: 'A2', text: 'Rent' }, { ref: 'B2', text: '42' }],
      truncated: false,
    })
    expect(await tools.run('get_cells', { sheet_number: 2, range: 'A1' })).toMatchObject({ sheet: 'Notes', cells: [{ ref: 'A1', text: 'note' }] })
    expect(await tools.run('get_cells', { sheet: 'Data', range: 'A1:B2' })).not.toHaveProperty('unavailable')
    const capped = createDocumentTools(ref, { limits: { cells: 3 } })
    expect(await capped.run('get_cells', { sheet: 'Data', range: 'A1:B2' })).toMatchObject({ truncated: true, cells: [{ ref: 'A1' }, { ref: 'B1' }, { ref: 'A2' }] })
    expect(await tools.run('go_to', { sheet: 'Notes' })).toMatchObject({ kind: 'sheets', sheet: 'Notes', sheet_number: 2, count: 2, presenting: false })
    expect(await tools.run('get_cells', { sheet: 'Nope', range: 'A1' })).toMatchObject({ error: 'no-such-sheet' })
  })
})

describe('a pptx', () => {
  const showPlatform = (): PresentPlatform => ({
    hasActivation: () => true, requestFullscreen: async () => {}, exitFullscreen: async () => {}, fullscreenElement: () => null, open: () => null,
  })
  const stage = (): Stage => ({
    leave() {}, async enter() {}, slideTime: (t) => t, frame: () => undefined, stateAt: () => new Map(),
    plan: undefined, toSlide: () => undefined, runAt: () => undefined, resize() {}, level: 'full', backend: 'canvas2d', backingStore: { w: 1, h: 1, dpr: 1 }, transition: undefined, inspect: () => ({ current: undefined, slides: [], lastDraws: [] }), dispose() {},
  })
  const settle = () => act(async () => { for (let i = 0; i < 20; i++) await new Promise((r) => setTimeout(r, 0)) })
  beforeEach(() => {
    vi.spyOn(sessionDeps, 'clock').mockImplementation(() => new ManualClock())
    vi.spyOn(sessionDeps, 'stage').mockImplementation(() => stage())
    vi.spyOn(sessionDeps, 'frames').mockImplementation(() => () => {})
  })

  const mountDeck = async () => mountDoc({ document: await deck(), __presentPlatform: showPlatform() }, pagesPainted(3))

  test('without a show: next answers not-presenting; a docx answers not-a-presentation', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDeck()
    const tools = createDocumentTools(ref)
    expect(await tools.run('slideshow', { action: 'next' })).toMatchObject({ error: 'not-presenting' })
    expect(await tools.run('slideshow', { action: 'exit' })).toMatchObject({ error: 'not-presenting' })
    expect(await tools.run('slideshow', { action: 'start' })).toMatchObject({ error: 'needs-user' })
    cleanup()
    const doc = await mountDoc({ document: await foxDoc() }, pagesPainted(2))
    expect(await createDocumentTools(doc.ref).run('slideshow', { action: 'next' })).toMatchObject({ error: 'not-a-presentation' })
  })

  test('a show started through present(): next answers the next slide, go_to moves, exit ends it', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDeck()
    const tools = createDocumentTools(ref)
    await act(async () => { await ref.current!.present() })
    await settle()
    expect(await tools.run('slideshow', { action: 'start' })).toEqual({ slide: 1, presenting: true, already: true })
    let next: unknown
    await act(async () => { next = await tools.run('slideshow', { action: 'next' }) })
    expect(next).toEqual({ slide: 2, presenting: true })
    let moved: unknown
    await act(async () => { moved = await tools.run('slideshow', { action: 'go_to', slide: 3 }) })
    expect(moved).toEqual({ slide: 3, presenting: true })
    let exited: unknown
    await act(async () => { exited = await tools.run('slideshow', { action: 'exit' }) })
    expect(exited).toEqual({ presenting: false })
    await settle()
    expect((await ref.current!.controller()).slideshow()).toBeNull()
    expect(await tools.run('slideshow', { action: 'next' })).toMatchObject({ error: 'not-presenting' })
  })

  test('slideshow go_to beyond the deck: the message names the slide the model sent', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDeck()
    const tools = createDocumentTools(ref)
    await act(async () => { await ref.current!.present() })
    await settle()
    let answer: unknown
    await act(async () => { answer = await tools.run('slideshow', { action: 'go_to', slide: 99 }) })
    const { error, message } = answer as { error: string; message: string }
    expect(error).toBe('no-such-page')
    expect(message).toContain('slide 99')
    expect(message).toContain('3 slides')
    expect(message).not.toMatch(/\bpage 98\b/)
    await act(async () => { await tools.run('slideshow', { action: 'exit' }) })
  })

  test('start with a requestSlideshow hook that calls present() answers the slide and presenting: true', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDeck()
    const asked: Array<{ from?: number }> = []
    const requestSlideshow: DocumentToolsOptions['requestSlideshow'] = async (opts) => {
      asked.push(opts)
      await act(async () => { await ref.current!.present({ from: opts.from }) })
      return 'started'
    }
    const tools = createDocumentTools(ref, { requestSlideshow })
    let started: unknown
    await act(async () => { started = await tools.run('slideshow', { action: 'start', slide: 2 }) })
    expect(asked).toEqual([{ from: 1, signal: expect.any(AbortSignal) }])
    expect(started).toEqual({ slide: 2, presenting: true })
    await act(async () => { await tools.run('slideshow', { action: 'exit' }) })
    await settle()
  })

  test('a call queued behind a waiting start stays with the deck: after the host opens a docx both answer document-changed', FIRST_PAINT_TEST, async () => {
    const { ui, ref } = await mountDeck()
    let signal: AbortSignal | undefined
    const tools = createDocumentTools(ref, {
      requestSlideshow: (opts) => {
        signal = opts.signal
        return new Promise(() => undefined)
      },
    })
    const start = tools.run('slideshow', { action: 'start' })
    const read = tools.run('get_text', { slide: 1, reveal: true })
    await settle()
    const doc = await foxDoc()
    ui.rerender(<OfficeDoc ref={ref} document={doc} />)
    await waitFor(() => expect(ui.container.querySelectorAll('canvas').length).toBeGreaterThanOrEqual(2), FIRST_PAINT_WAIT)
    expect(await start).toMatchObject({ error: 'document-changed' })
    expect(await read).toMatchObject({ error: 'document-changed' })
    expect(signal?.aborted).toBe(true)
    expect(await tools.run('get_outline', {})).toMatchObject({ kind: 'document' })
  })

  test('start with a hook the person dismisses answers needs-user', FIRST_PAINT_TEST, async () => {
    const { ref } = await mountDeck()
    const tools = createDocumentTools(ref, { requestSlideshow: async () => 'dismissed' })
    expect(await tools.run('slideshow', { action: 'start' })).toMatchObject({ error: 'needs-user' })
    expect((await ref.current!.controller()).slideshow()).toBeNull()
  })
})
