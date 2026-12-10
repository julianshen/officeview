/**
 * Equations in the slideshow: before anything plans a slide, each equation's saved picture gives way to the shapes
 * of its equation Choice, whose text is bound to the math context, so layers, bounds and animation see real shapes.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas } from 'canvas'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { ShowStart } from '../src/components/present'
import { OfficePackage } from '../src/core/zip'
import { loadMathFont, mathContextFor } from '../src/docx/math-font'
import { drawnEquationShapes, hasMathAlternates } from '../src/drawing/math-alternates'
import { createTextBodyMeasurer, paintTextBody } from '../src/drawing/text-paint'
import { layoutTextBody } from '../src/drawing/text-layout'
import { parsePptx, pptxPackageHandle } from '../src/pptx/parse'
import type { PptxDocument, PptxShape } from '../src/pptx/types'
import { runShow } from '../src/slideshow'
import { ManualClock } from '../src/slideshow/clock'
import { sessionDeps } from '../src/slideshow/player/session'
import type { Stage, StageDeps } from '../src/slideshow/player/stage'
import { textItems } from '../src/slideshow/render/text-split'
import { textRangeBox } from '../src/slideshow/render/scene'
import JSZip from 'jszip'
import { SlideShowError } from '../src/components/present'
import { buildChartDocument } from '../src/testdata/chart-gallery'

const PNG = new Uint8Array(createCanvas(1, 1).toBuffer('image/png'))
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const offline = async (): Promise<Uint8Array> => { throw new Error('offline') }
const deck = async (): Promise<PptxDocument> => parsePptx(await OfficePackage.load(await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml', fallback: PNG }])))
const mathContext = async () => mathContextFor(await loadMathFont(fontBytes))
const holdsMathRun = (shapes: readonly PptxShape[]): boolean => shapes.some(shape =>
  shape.textBody?.paragraphs.some(paragraph => paragraph.runs.some(run => run.math)) || holdsMathRun(shape.children ?? []))
const SLOW = 120_000

describe('drawnEquationShapes', () => {
  it('puts the equation Choice in place of its saved picture', async () => {
    const doc = await deck(), math = await mathContext()
    const before = doc.slides[0].shapes
    expect(hasMathAlternates(before)).toBe(true)
    const after = drawnEquationShapes(before, math)
    expect(after).not.toBe(before)
    expect(hasMathAlternates(after)).toBe(false)
    expect(holdsMathRun(after)).toBe(true)
    // the slide's other shapes stay, in order; the picture and its fallback siblings are gone
    const alternate = before.find(shape => shape.mathAlternate)!
    expect(after.length).toBe(before.length - alternate.mathAlternate!.fallbackCount + alternate.mathAlternate!.choice.length)
    expect(after).not.toContain(alternate)
    // the original slide is untouched
    expect(hasMathAlternates(before)).toBe(true)
  }, SLOW)

  it('returns the same array when nothing changes', async () => {
    const doc = await deck()
    expect(drawnEquationShapes(doc.slides[0].shapes, undefined)).toBe(doc.slides[0].shapes)
    const plain = (await parsePptx(await OfficePackage.load(await buildChartDocument('pptx', [])))).slides[0].shapes
    expect(drawnEquationShapes(plain, await mathContext())).toBe(plain)
  }, SLOW)

  it('binds the math context to the Choice text: layout and paint draw the equation without being handed it', async () => {
    const doc = await deck(), math = await mathContext()
    const shape = drawnEquationShapes(doc.slides[0].shapes, math).find(s => holdsMathRun([s]))!
    const body = shape.textBody!
    const w = shape.widthEmu / 9525, h = shape.heightEmu / 9525
    const canvas = createCanvas(Math.ceil(w), Math.ceil(h)), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    const layout = layoutTextBody(body, w, h, createTextBodyMeasurer(ctx, f => f))
    const segments = layout.lines.flatMap(line => line.segments)
    expect(segments.some(segment => segment.math)).toBe(true)
    // painted from that layout, the equation is drawn as paths: no fillText call carries its linear text
    const texts: string[] = []
    const fillText = ctx.fillText.bind(ctx)
    ctx.fillText = (text: string, ...rest: [number, number]) => { texts.push(text); fillText(text, ...rest) }
    paintTextBody(body, ctx, 0, 0, w, h, f => f, undefined, { layout })
    expect(texts.join('')).not.toMatch(/mc/)
    const pixels = ctx.getImageData(0, 0, canvas.width, canvas.height).data
    let ink = 0
    for (let i = 3; i < pixels.length; i += 4) if (pixels[i] > 0) ink++
    expect(ink).toBeGreaterThan(50)
  }, SLOW)
})

describe('drawnEquationShapes on other shapes of the tree', () => {
  it('swaps an equation inside a group, on a copy of the group', async () => {
    const doc = await deck(), math = await mathContext()
    const alternate = doc.slides[0].shapes.find(shape => shape.mathAlternate)!
    const group = { ...alternate, mathAlternate: undefined, textBody: undefined, children: [alternate] } as PptxShape
    const after = drawnEquationShapes([group], math)
    expect(after[0]).not.toBe(group)
    expect(group.children).toEqual([alternate])
    expect(hasMathAlternates(after)).toBe(false)
    expect(holdsMathRun(after)).toBe(true)
  }, SLOW)

  it('drops every shape the Fallback produced', async () => {
    const doc = await deck(), math = await mathContext()
    const alternate = doc.slides[0].shapes.find(shape => shape.mathAlternate)!
    const two = { ...alternate, mathAlternate: { ...alternate.mathAlternate!, fallbackCount: 2 } } as PptxShape
    const second = { ...alternate, mathAlternate: undefined } as PptxShape, kept = { ...alternate, mathAlternate: undefined } as PptxShape
    const after = drawnEquationShapes([two, second, kept], math)
    expect(after).not.toContain(two)
    expect(after).not.toContain(second)
    expect(after[after.length - 1]).toBe(kept)
  }, SLOW)

  it('keeps the picture of a Choice that cannot be drawn', async () => {
    const doc = await deck(), math = await mathContext()
    const alternate = doc.slides[0].shapes.find(shape => shape.mathAlternate)!
    const unread = { ...alternate, mathAlternate: { ...alternate.mathAlternate!, equations: 2 } } as PptxShape
    const shapes = [unread]
    expect(drawnEquationShapes(shapes, math)).toBe(shapes)
  }, SLOW)
})

describe('text builds on an equation', () => {
  it('by word or by letter are refused: the effect plays on the whole shape', async () => {
    const doc = await deck(), math = await mathContext()
    const shape = drawnEquationShapes(doc.slides[0].shapes, math).find(s => holdsMathRun([s]))!
    const codes: string[] = []
    const sink = { add: (d: { code: string }) => { codes.push(d.code) }, list: () => [] }
    expect(textItems(shape, 'wd', { sink: sink as never })).toEqual([])
    expect(textItems(shape, 'lt', { sink: sink as never })).toEqual([])
    expect(codes).toEqual(['text-build-refused', 'text-build-refused'])
  }, SLOW)
})

describe('the show draws equations', () => {
  let seen: StageDeps | undefined
  const stage = (): Stage => ({
    leave() {}, async enter() {}, slideTime: (t: number) => t, frame: () => undefined, stateAt: () => new Map(),
    plan: undefined, toSlide: () => undefined, runAt: () => undefined, resize() {}, level: 'full', backend: 'canvas2d', backingStore: { w: 1, h: 1, dpr: 1 }, transition: undefined,
    inspect: () => ({}), dispose() {},
  }) as unknown as Stage
  beforeEach(() => {
    seen = undefined
    vi.spyOn(sessionDeps, 'clock').mockImplementation(() => new ManualClock())
    vi.spyOn(sessionDeps, 'stage').mockImplementation((deps) => { seen = deps; return stage() })
    vi.spyOn(sessionDeps, 'frames').mockImplementation(() => () => {})
  })
  afterEach(() => { vi.restoreAllMocks(); document.body.replaceChildren() })

  async function shown(doc: PptxDocument, over: Partial<ShowStart>): Promise<{ slides: readonly { shapes: PptxShape[] }[]; diagnostics: string[] }> {
    const host = document.createElement('div')
    host.tabIndex = -1
    document.body.append(host)
    const ac = new AbortController()
    const diagnostics: string[] = []
    const session = await runShow({
      doc, handle: pptxPackageHandle(doc), host,
      token: { release() {}, released: false, owns: () => false },
      platform: { hasActivation: () => true, requestFullscreen: async () => {}, exitFullscreen: async () => {}, fullscreenElement: () => null, open: () => null },
      fullscreen: Promise.resolve('entered'), retryFullscreen: async () => 'entered',
      from: 'beginning', motion: 'auto',
      callbacks: { onStart() {}, onEnd() {}, onSlideChange() {}, onDiagnostic: d => diagnostics.push(d.code), currentSlide: () => 0, restoreFocus() {}, scrollToSlide() {} },
      signal: ac.signal, generation: 1, isCurrent: () => !ac.signal.aborted, cleanup: () => ac.abort(),
      ...over,
    } as ShowStart)
    for (let i = 0; i < 20; i++) await new Promise(r => setTimeout(r, 0))
    const slides = seen!.doc.slides as unknown as { shapes: PptxShape[] }[]
    session.exit()
    return { slides, diagnostics }
  }

  it('with officeMath, the stage gets the equation shapes, and the viewer\'s document is untouched', async () => {
    const doc = await deck()
    const { slides } = await shown(doc, { officeMath: true, mathFont: fontBytes })
    expect(hasMathAlternates(slides[0].shapes)).toBe(false)
    expect(holdsMathRun(slides[0].shapes)).toBe(true)
    expect(hasMathAlternates(doc.slides[0].shapes)).toBe(true)
  }, SLOW)

  it('without officeMath, the stage gets the document as it is', async () => {
    const doc = await deck()
    const { slides } = await shown(doc, { mathFont: fontBytes })
    expect(slides[0].shapes).toBe(doc.slides[0].shapes)
  }, SLOW)

  it('the fonts are leased for the viewer\'s own document, so its registered faces are reused', async () => {
    const doc = await deck()
    await shown(doc, { officeMath: true, mathFont: fontBytes })
    expect(seen!.fontSource).toBe(doc)
  }, SLOW)

  it('a Choice that cannot be drawn keeps its picture and is diagnosed once', async () => {
    const doc = await deck()
    const alternate = doc.slides[0].shapes.find(shape => shape.mathAlternate)!
    alternate.mathAlternate = { ...alternate.mathAlternate!, equations: 2 }
    const { slides, diagnostics } = await shown(doc, { officeMath: true, mathFont: fontBytes })
    expect(slides[0].shapes).toBe(doc.slides[0].shapes)
    expect(diagnostics.filter(code => code === 'math-picture')).toHaveLength(1)
  }, SLOW)

  it('a show ended while the math font is still loading does not wait for it', async () => {
    const doc = await deck()
    const ac = new AbortController()
    const never = () => new Promise<Uint8Array>(() => {})
    const starting = shown(doc, { officeMath: true, mathFont: never, signal: ac.signal, isCurrent: () => !ac.signal.aborted })
    setTimeout(() => ac.abort(), 20)
    await expect(starting).rejects.toBeInstanceOf(SlideShowError)
  }, SLOW)

  it('a math font that cannot load keeps the pictures and is diagnosed once', async () => {
    const doc = await deck()
    const { slides, diagnostics } = await shown(doc, { officeMath: true, mathFont: offline })
    expect(slides[0].shapes).toBe(doc.slides[0].shapes)
    expect(diagnostics.filter(code => code === 'math-unavailable')).toHaveLength(1)
  }, SLOW)
})

describe('a paragraph mask on an equation', () => {
  const TALL = '<m:oMathPara><m:oMath><m:f><m:num><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:num><m:den><m:f><m:num><m:r><m:t>c</m:t></m:r></m:num><m:den><m:r><m:t>d</m:t></m:r></m:den></m:f></m:den></m:f></m:oMath></m:oMathPara>'
  /** The equation shape of the test deck, optionally with its equation replaced, and the slide it is on. */
  async function equationShape(omml?: string) {
    let bytes = await buildChartDocument('pptx', [{ name: 'eq', choice: 'omml', fallback: PNG }])
    if (omml) {
      const zip = await JSZip.loadAsync(bytes)
      const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
      zip.file('ppt/slides/slide1.xml', xml.replace(/<m:oMathPara>[\s\S]*?<\/m:oMathPara>/, omml))
      bytes = await zip.generateAsync({ type: 'uint8array' })
    }
    const doc = await parsePptx(await OfficePackage.load(bytes))
    const shape = drawnEquationShapes(doc.slides[0].shapes, await mathContext()).find(s => holdsMathRun([s]))!
    return { shape, slide: doc.slides[0] }
  }
  const measure = () => createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D

  it('an equation taller than its text line is not masked by the line\'s box: the painted bounds stand', async () => {
    const { shape, slide } = await equationShape(TALL)
    expect(textRangeBox([shape], slide, f => f, measure())).toBeUndefined()
  }, SLOW)

  it('an equation inside its text line keeps the line\'s box', async () => {
    const { shape, slide } = await equationShape()
    expect(textRangeBox([shape], slide, f => f, measure())).toBeDefined()
  }, SLOW)
})
