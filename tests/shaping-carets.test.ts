// @vitest-environment node
// Stage 5 of text shaping: search and selection place carets where the shaper set each cluster.
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { loadShaper } from '../src/core/shaping'
import { createRecordingContext, rectsForRange, spansToLines, type TextSpan } from '../src/core/search'
import { hitTest } from '../src/core/selection'
import { RECORD_TEXT, spanOffsetAt, spanRangeStretches, type TextRecordingContext } from '../src/core/text-recording'
import { withAttachedShaper } from '../src/core/shaping/attach'
import { paintTextBody } from '../src/drawing/text-paint'
import type { DrawingTextBody } from '../src/drawing/text'
import { parseDocx } from '../src/docx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { getPaintables } from '../src/render/paint'
import { buildXlsx } from '../src/testdata/ooxml-builders'
import { MAX_COLS, MAX_ROWS } from '../src/xlsx/view/coordinates'
import { initialIdentity } from '../src/worker/viewerProtocol'
import { createSheetMetrics } from '../src/xlsx/view/projection'
import { createAxisMetrics } from '../src/xlsx/view/axes'
import { LayoutCache, type CellLayoutHost } from '../src/xlsx/view/textLayout'
import { createCellLayoutHost } from '../src/xlsx/view/renderViewport'
import { SharedMeasureContext } from '../src/components/xlsx/measureContext'
import { WorkbookFind, hitGeometry } from '../src/xlsx/view/find'
import { drain, findInputOf, workbookOf } from './helpers/xlsx-find'

const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
const carlito = { fonts: [{ family: 'Carlito', data: font('Carlito-Regular.ttf') }], aliases: { Calibri: 'Carlito' } }
const sans = { fonts: [{ family: 'Sans', data: font('LiberationSans-Regular.ttf') }] }
const style = (fontFamily: string, extra: object = {}) => ({ fontFamily, fontSizePt: 30, bold: false, italic: false, ...extra })
const context = (w = 800, h = 600) => createCanvas(w, h).getContext('2d') as unknown as CanvasRenderingContext2D
// Narrow letters then wide ones: an even split of the width puts the middle caret far from where it is drawn.
const TEXT = 'iiiiWWWW'

describe('shaper carets', () => {
  it('gives each unit the edges of its cluster', async () => {
    const { shaper } = await loadShaper(carlito)
    const shaped = shaper!.shape(TEXT, style('Carlito'))!
    const edges = shaper!.carets!(shaped)!
    expect(edges.length).toBe(TEXT.length * 2)
    expect(edges[0]).toBe(0)
    expect(edges[edges.length - 1]).toBeCloseTo(shaped.width, 3)
    for (let i = 0; i + 1 < TEXT.length; i++) expect(edges[i * 2 + 1]).toBeCloseTo(edges[(i + 1) * 2], 4)
    const narrow = edges[1] - edges[0], wide = edges[15] - edges[14]
    expect(wide).toBeGreaterThan(narrow * 3)
    // The caret between the two halves is where the fourth `i` ends, well left of the middle.
    expect(edges[8]).toBeCloseTo(narrow * 4, 3)
    expect(edges[8]).toBeLessThan(shaped.width * .3)
  })

  it('splits a ligature between its letters and gives letter spacing to the cluster before it', async () => {
    const { shaper } = await loadShaper(carlito)
    const ligated = shaper!.shape('afib', style('Carlito', { features: 'liga=1' }))!
    const edges = shaper!.carets!(ligated)!
    // `fi` is one glyph: the caret inside it stands halfway.
    expect(edges[2 * 2] - edges[1 * 2]).toBeCloseTo(edges[3 * 2] - edges[2 * 2], 4)
    expect(edges[7]).toBeCloseTo(ligated.width, 3)
    const plain = shaper!.carets!(shaper!.shape('ab', style('Carlito'))!)!
    const spacedShape = shaper!.shape('ab', style('Carlito', { letterSpacingPt: 6 }))!
    const spaced = shaper!.carets!(spacedShape)!
    expect(spaced[1] - plain[1]).toBeCloseTo(8, 3)
    expect(spaced[2]).toBeCloseTo(spaced[1], 4)
    expect(spaced[3]).toBeCloseTo(spacedShape.width, 3)
  })

  it('leads a right-to-left unit on its right, and gives the units of one grapheme the same edges', async () => {
    const { shaper } = await loadShaper(sans)
    const hebrew = '\u05d0\u05d1\u05d2'
    const shaped = shaper!.shape(hebrew, style('Sans'), 'rtl')!
    const edges = shaper!.carets!(shaped)!
    expect(edges[0]).toBeCloseTo(shaped.width, 3)
    expect(edges[5]).toBeCloseTo(0, 3)
    for (let i = 0; i < 3; i++) expect(edges[i * 2]).toBeGreaterThan(edges[i * 2 + 1])
    // Mixed: Latin stays left to right after the Hebrew on its left... in a left-to-right line the Latin comes first.
    const mixed = shaper!.carets!(shaper!.shape(`ab${hebrew}`, style('Sans'))!)!
    expect(mixed[0]).toBe(0)
    expect(mixed[2 * 2]).toBeGreaterThan(mixed[4 * 2])
    // A letter and its combining accent are one grapheme of two units: both stand on the same edges.
    const accented = shaper!.carets!(shaper!.shape('ae\u0301b', style('Sans'))!)!
    expect(accented[4]).toBe(accented[2])
    expect(accented[5]).toBe(accented[3])
    expect(accented[3]).toBeGreaterThan(accented[2])
    expect(accented[6]).toBeCloseTo(accented[3], 4)
    // A point past such a grapheme lands after all of it, never between its units.
    expect(spanOffsetAt({ width: 100, edges: [0, 10, 10, 30, 10, 30, 30, 50] }, 4, 28)).toBe(3)
  })

  it('places the units of a very long text in time that grows with its length', async () => {
    const { shaper } = await loadShaper(carlito)
    const long = 'iW'.repeat(16000)
    const shaped = shaper!.shape(long, style('Carlito'))!
    const started = performance.now()
    const edges = shaper!.carets!(shaped)!
    const took = performance.now() - started
    expect(edges.length).toBe(long.length * 2)
    expect(edges[edges.length - 1]).toBeCloseTo(shaped.width, 0)
    // Shaping it the first time is the yardstick: a per-cluster scan of the cluster list took many times longer.
    const again = performance.now()
    shaper!.shape(`${long}i`, style('Carlito'))
    expect(took).toBeLessThan((performance.now() - again) * 4 + 50)
  })

  it('answers nothing once disposed', async () => {
    const { shaper } = await loadShaper(carlito)
    const shaped = shaper!.shape(TEXT, style('Carlito'))!
    shaper!.dispose()
    expect(shaper!.carets!(shaped)).toBeUndefined()
  })
})

describe('carets in the search index', () => {
  const record = async (withEdges: boolean) => {
    const { shaper } = await loadShaper(carlito)
    const shaped = shaper!.shape(TEXT, style('Carlito'))!
    const spans: TextSpan[] = []
    const ctx = createRecordingContext(context(), spans) as TextRecordingContext
    ctx.font = '40px sans-serif'
    ctx[RECORD_TEXT]!(TEXT, 100, 200, shaped.width, undefined, undefined, withEdges ? shaper!.carets!(shaped) : undefined)
    return { spans, shaped, edges: shaper!.carets!(shaped)! }
  }

  it('highlights a range where its letters were set', async () => {
    const { spans, shaped, edges } = await record(true)
    const [line] = spansToLines(spans)
    const [narrow] = rectsForRange(line, 0, 4), [wide] = rectsForRange(line, 4, 8)
    expect(narrow.x).toBeCloseTo(100, 3)
    expect(narrow.width).toBeCloseTo(edges[8], 3)
    expect(wide.x).toBeCloseTo(100 + edges[8], 3)
    expect(wide.x + wide.width).toBeCloseTo(100 + shaped.width, 3)
    // Without edges the same range is half the width.
    const plain = await record(false)
    const [half] = rectsForRange(spansToLines(plain.spans)[0], 0, 4)
    expect(half.width).toBeCloseTo(shaped.width / 2, 3)
  })

  it('puts a click at the nearest drawn caret', async () => {
    const { spans, shaped, edges } = await record(true)
    const index = { pages: [{ index: 0, lines: spansToLines(spans) }] }
    const at = (x: number) => hitTest(index, 0, x, 195)!.charIndex
    expect(at(100 + edges[8] + 1)).toBe(4)
    // The middle of the width is inside the wide letters: the caret nearest it, not the even split's 4.
    const carets = [...Array.from({ length: TEXT.length }, (_, i) => edges[i * 2]), shaped.width]
    const nearest = carets.reduce((best, caret, i) => Math.abs(caret - shaped.width / 2) < Math.abs(carets[best] - shaped.width / 2) ? i : best, 0)
    expect(nearest).toBeGreaterThan(4)
    expect(at(100 + shaped.width / 2)).toBe(nearest)
    expect(at(100 + edges[2] * .9)).toBe(1)
    expect(at(100 + shaped.width - 1)).toBe(8)
    const plain = await record(false)
    const even = { pages: [{ index: 0, lines: spansToLines(plain.spans) }] }
    expect(hitTest(even, 0, 100 + shaped.width / 2, 195)!.charIndex).toBe(4)
  })

  it('gives a point beyond either end of a right-to-left span the caret at that end', async () => {
    const { shaper } = await loadShaper(sans)
    const hebrew = '\u05d0\u05d1\u05d2\u05d3'
    const shaped = shaper!.shape(hebrew, style('Sans'), 'rtl')!
    const spans: TextSpan[] = []
    const ctx = createRecordingContext(context(), spans) as TextRecordingContext
    ctx.font = '40px sans-serif'
    ctx[RECORD_TEXT]!(hebrew, 100, 200, shaped.width, undefined, undefined, shaper!.carets!(shaped))
    const index = { pages: [{ index: 0, lines: spansToLines(spans) }] }
    const at = (x: number) => hitTest(index, 0, x, 195)!.charIndex
    // Reading starts on the right: just inside and just outside each end agree.
    expect(at(100 + shaped.width - 1)).toBe(0)
    expect(at(100 + shaped.width + 30)).toBe(0)
    expect(at(101)).toBe(4)
    expect(at(60)).toBe(4)
  })

  it('drops edges that do not fit the text or its width', async () => {
    const spans: TextSpan[] = []
    const ctx = createRecordingContext(context(), spans) as TextRecordingContext
    ctx.font = '40px sans-serif'
    ctx[RECORD_TEXT]!('abc', 10, 50, 60, undefined, undefined, [0, 20, 20, 40])
    ctx[RECORD_TEXT]!('abc', 10, 90, 60, undefined, undefined, [0, 20, 20, 40, 40, 400])
    ctx[RECORD_TEXT]!('abc', 10, 130, 60, undefined, undefined, [0, 20, 20, 40, 40, 60])
    expect(spans.map(span => !!span.placement!.edges)).toEqual([false, false, true])
  })

  it('gives a range that crosses a change of direction one stretch per run', () => {
    // Units 0-1 left to right, then 2-3 right to left: [1, 3) is the end of the first run and the start of the second.
    const stretches = spanRangeStretches({ width: 100, edges: [0, 20, 20, 40, 100, 70, 70, 40] }, 4, 1, 3)
    expect(stretches).toEqual([[.2, .4], [.7, 1]])
    expect(spanRangeStretches({ width: 100 }, 4, 1, 3)).toEqual([[.25, .75]])
  })
})

describe('carets on painted pages', () => {
  const recorded = (page: { paint(ctx: CanvasRenderingContext2D): void; spec: { widthPx: number; heightPx: number } }) => {
    const spans: TextSpan[] = []
    page.paint(createRecordingContext(context(page.spec.widthPx, page.spec.heightPx), spans))
    return spans
  }
  const leftShare = (span: TextSpan) => {
    const [rect] = rectsForRange(spansToLines([span])[0], 0, 4)
    return rect.width / span.width
  }

  it('records a shaped cell with its edges', async () => {
    const doc = await parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'One', rows: [{ r: 1, cells: [{ ref: 'A1', v: TEXT, t: 'str' }] }] }])))
    const registerFont = async () => {}
    const pages = await getPaintables(doc, { registerFont, shaping: carlito }), unshaped = await getPaintables(doc, { registerFont })
    const span = recorded(pages[0]).find(s => s.text === TEXT)!
    expect(span.placement!.edges).toBeDefined()
    expect(leftShare(span)).toBeLessThan(.3)
    const plain = recorded(unshaped[0]).find(s => s.text === TEXT)!
    expect(plain.placement!.edges).toBeUndefined()
    expect(leftShare(plain)).toBeCloseTo(.5, 5)
    pages.dispose?.(); unshaped.dispose?.()
  })

  it('records a shaped Word run with its edges', async () => {
    const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    const zip = new JSZip()
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
    zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
    zip.file('word/document.xml', `<w:document ${W}><w:body><w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="48"/></w:rPr><w:t>${TEXT}</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`)
    const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    const registerFont = async () => {}
    const pages = await getPaintables(doc, { registerFont, shaping: carlito })
    const span = recorded(pages[0]).find(s => s.text === TEXT)!
    expect(span.placement!.edges).toBeDefined()
    expect(leftShare(span)).toBeLessThan(.3)
    pages.dispose?.()
  })
})

describe('carets in shape text', () => {
  it('records a shaped run of a text body with its edges, and a canvas run without', async () => {
    const { shaper } = await loadShaper(carlito)
    const body: DrawingTextBody = {
      paragraphs: [{ runs: [{ text: TEXT, fontFamily: 'Calibri', fontSizePt: 24, color: '#000000' }], align: 'left', level: 0 }],
      anchor: 't', wrap: true, insetLeftEmu: 0, insetRightEmu: 0, insetTopEmu: 0, insetBottomEmu: 0,
    }
    const record = (resolve: (family: string) => string) => {
      const spans: TextSpan[] = []
      paintTextBody(body, createRecordingContext(context(), spans), 0, 0, 600, 200, resolve)
      return spans.find(span => span.text === TEXT)!
    }
    const shaped = record(withAttachedShaper((family: string) => family, shaper))
    expect(shaped.placement!.edges).toBeDefined()
    const [rect] = rectsForRange(spansToLines([shaped])[0], 0, 4)
    expect(rect.width / shaped.width).toBeLessThan(.3)
    expect(record(family => family).placement!.edges).toBeUndefined()
  })
})

describe('carets in the interactive viewer\'s find highlight', () => {
  it('places a plain cell\'s match where the shaper set it', async () => {
    const { shaper } = await loadShaper(carlito)
    const d = workbookOf([{ sheetId: 'A', cells: [{ row: 5, col: 3, value: TEXT }] }])
    const [hit] = await drain(new WorkbookFind(findInputOf(d).input, { text: 'iiii', caseSensitive: false }))
    const metrics = createSheetMetrics({
      rows: createAxisMetrics({ logicalCount: MAX_ROWS, defaultSizeCss: 20 }),
      cols: createAxisMetrics({ logicalCount: MAX_COLS, defaultSizeCss: 200 }),
    })
    const cell = { ref: '', row: 5, col: 3, value: TEXT, styleIndex: 0 }
    const width = (host: CellLayoutHost) => {
      const geometry = hitGeometry(hit, cell, metrics, initialIdentity('doc', 'A'), host, new LayoutCache())!
      const body = geometry.record!.body.text!
      expect(body.kind).toBe('plain')
      return { rects: geometry.rects, body: body as { width: number } }
    }
    const shaped = width(createCellLayoutHost(context(), {}, shaper))
    expect(shaped.rects).toHaveLength(1)
    expect(shaped.rects[0].width / shaped.body.width).toBeLessThan(.3)
    const plain = width(createCellLayoutHost(context(), {}))
    expect(plain.rects[0].width / plain.body.width).toBeCloseTo(.5, 5)
    // The viewer's own host: the shared measure context, which holds the committed shaper.
    const admission = { admit: () => true, release: () => {} }
    const measure = new SharedMeasureContext(() => admission as never)
    const scope = globalThis as { document?: unknown }, saved = scope.document
    scope.document = { createElement: () => createCanvas(1, 1), documentElement: null }
    try {
      expect(width(measure.host({})).rects[0].width / plain.body.width).toBeCloseTo(.5, 1)
      measure.setShaper(shaper)
      const shared = width(measure.host({}))
      expect(shared.rects[0].width / shared.body.width).toBeLessThan(.3)
    } finally { scope.document = saved }
    // Carets need no measurement context: a refused admission (after a trim, say) must not surface through them.
    const refused = new SharedMeasureContext(() => ({ admit: () => false, release: () => {} }) as never)
    expect(refused.host({}).carets!('16px "Sans"', 'iiiiWWWW', 100)).toBeUndefined()
    refused.setShaper(shaper)
    expect(() => refused.host({}).carets!('16px "Sans"', 'iiiiWWWW', 100)).not.toThrow()
  })
})
