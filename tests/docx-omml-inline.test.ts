// @vitest-environment node
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it, vi } from 'vitest'
import { parse, type MathFont } from '@officeview/omml'
import { buildTextIndex, createRecordingContext, findMatches, type TextSpan } from '../src/core/search'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type LineBox, type PageLayout, type Segment } from '../src/docx/layout'
import { lineMetrics } from '../src/docx/line-metrics'
import { loadMathFont, mathContextOf, type OmmlMathContext } from '../src/docx/math-font'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import type { DocxDocument, DocxParagraph } from '../src/docx/types'

// The package's parser, counted: parseEquation's memo must call it once per element however often layout runs.
vi.mock('@officeview/omml', async (original) => {
  const actual = await original<typeof import('@officeview/omml')>()
  return { ...actual, parse: vi.fn(actual.parse) }
})

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** πr², linear text `πr^2`. */
const AREA = `<m:oMath>${mr('π')}<m:sSup><m:e>${mr('r')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup></m:oMath>`
const FRACTION = `<m:oMath><m:f><m:num>${mr('a+b')}</m:num><m:den>${mr('c')}</m:den></m:f></m:oMath>`
/**
 * A matrix one row past the package's limit (100 rows): the parser refuses it. (Nesting past its depth limit of 64
 * cannot reach it through officeview's XML reader, which stops at 100 nested tags.)
 */
const HOSTILE = `<m:oMath><m:m>${`<m:mr><m:e>${mr('x')}</m:e></m:mr>`.repeat(101)}</m:m></m:oMath>`

async function load(body: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${NS}>${body}</w:p>`))
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const allSegs = (lines: LineBox[]): Segment[] => lines.flatMap(line => line.segs)
const mathSegs = (lines: LineBox[]): Segment[] => allSegs(lines).filter(seg => seg.math !== undefined)
const mathRunOf = (doc: DocxDocument) => doc.sections[0].blocks!.flatMap(b => (b.kind === 'p' ? b.paragraph.runs : [])).find(run => run.math)!

let font: MathFont
const context = (doc: DocxDocument): OmmlMathContext => mathContextOf(doc, font)
beforeAll(async () => { font = await loadMathFont(async () => fontBytes()) })

type Call = { name: string; args: unknown[]; fillStyle: unknown }
/** A real canvas context that logs every method call (with the fill style current at the call). */
function loggingContext(): { ctx: CanvasRenderingContext2D; calls: Call[] } {
  const base = createCanvas(816, 1056).getContext('2d') as unknown as CanvasRenderingContext2D
  const calls: Call[] = []
  const ctx = new Proxy(base as unknown as object, {
    get(target, prop) {
      const value = (target as Record<string | symbol, unknown>)[prop]
      if (typeof value !== 'function') return value
      return (...args: unknown[]) => {
        calls.push({ name: String(prop), args, fillStyle: (target as CanvasRenderingContext2D).fillStyle })
        return (value as (...a: unknown[]) => unknown).apply(target, args)
      }
    },
    set(target, prop, value) { (target as Record<string | symbol, unknown>)[prop] = value; return true },
  }) as unknown as CanvasRenderingContext2D
  return { ctx, calls }
}

describe('an inline equation in a Word line', () => {
  it('becomes one segment as wide as its box; without the math context the layout is stage 0', async () => {
    const doc = await load(`<w:p>${wr('Area ')}${AREA}${wr(' m')}</w:p>`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const segs = mathSegs(pages[0].lines)
    expect(segs.length).toBe(1)
    expect(segs[0].text).toBe('πr^2')
    expect(segs[0].widthPx).toBe(segs[0].math!.width)
    expect(segs[0].math!.width).toBeGreaterThan(0)
    expect(pages[0].diagnostics).toBeUndefined()

    const plain = layoutDocx(doc, m)
    expect(mathSegs(plain[0].lines)).toEqual([])
    const texts = allSegs(plain[0].lines).map(seg => [seg.text, seg.widthPx])
    expect(texts).toEqual([['Area', m('Area', allSegs(plain[0].lines)[0].style)], [' ', expect.any(Number)], ['πr^2', m('πr^2', allSegs(plain[0].lines)[2].style)], [' ', expect.any(Number)], ['m', expect.any(Number)]])
    // docs/superpowers/plans/2026-12-09-docx-line-metrics.md: every line records its baseline; without math it is the text's own
    const textTop = Math.max(...plain[0].lines[0].segs.map(seg => { const m = lineMetrics(seg.style); return m.gap + m.ascent }))
    expect(plain[0].lines[0].baselinePx).toBeCloseTo(plain[0].lines[0].yPx + textTop, 6)
  })

  it('a line holding a built-up fraction is taller, and its text shares the line baseline with the equation', async () => {
    const doc = await load(`<w:p>${wr('Ratio ')}${FRACTION}</w:p>`)
    const m = measure()
    const math = context(doc)
    const withMath = layoutDocx(doc, m, { math })
    const textOnly = layoutDocx(doc, m)
    const line = withMath[0].lines[0]
    expect(line.heightPx).toBeGreaterThan(textOnly[0].lines[0].heightPx)
    const box = mathSegs([line])[0].math!
    expect(box.descent).toBeGreaterThan(0)
    // The line keeps room below the shared baseline for the equation's descent and for the text's own descent.
    const textDescent = line.segs[0].style.fontSizePt * 1.35 * (96 / 72 - 0.8)
    expect(line.yPx + line.heightPx - line.baselinePx!).toBeGreaterThanOrEqual(Math.max(box.descent, textDescent))
    expect(line.heightPx).toBeGreaterThanOrEqual(box.ascent + box.descent)

    const { ctx, calls } = loggingContext()
    const drawSpy = vi.fn(math.draw)
    renderPages(layoutDocx(doc, m, { math: { ...math, draw: drawSpy } }), ctx)
    const text = calls.find(call => call.name === 'fillText' && call.args[0] === 'Ratio')!
    expect(text.args[2]).toBe(line.baselinePx)
    expect(drawSpy).toHaveBeenCalledTimes(1)
    expect(drawSpy.mock.calls[0][3]).toBe(line.baselinePx)
  })

  it('a line whose only content is an equation is kept', async () => {
    const doc = await load(`<w:p>${FRACTION}</w:p>`)
    const pages = layoutDocx(doc, measure(), { math: context(doc) })
    expect(pages[0].lines.length).toBe(1)
    expect(mathSegs(pages[0].lines).length).toBe(1)
    expect(pages[0].lines[0].segs.length).toBe(1)
  })

  it('paints as paths while search and copy see the linear text, once, on the line with its neighbours', async () => {
    const doc = await load(`<w:p>${wr('Area ')}${AREA}${wr(' m')}</w:p>`)
    const pages = layoutDocx(doc, measure(), { math: context(doc) })
    const { ctx, calls } = loggingContext()
    const spans: TextSpan[] = []
    renderPages(pages, createRecordingContext(ctx, spans))
    expect(spans.filter(span => span.text === 'πr^2').length).toBe(1)
    const seg = mathSegs(pages[0].lines)[0]
    const recorded = spans.find(span => span.text === 'πr^2')!
    expect(recorded.width).toBeCloseTo(seg.widthPx, 6)
    expect(calls.some(call => call.name === 'bezierCurveTo' || call.name === 'lineTo')).toBe(true)
    expect(calls.some(call => call.name === 'fillText' && call.args[0] === 'πr^2')).toBe(false)

    const index = await buildTextIndex([{ spec: { widthPx: pages[0].widthPx, heightPx: pages[0].heightPx }, paint: c => renderPages(pages, c) }])
    expect(index.pages[0].lines.map(line => line.text)).toEqual(['Area πr^2 m'])
    expect(findMatches(index, 'πr^2').length).toBe(1)
    expect(findMatches(index, 'Area πr^2 m').length).toBe(1)
  })

  it('a real canvas draws the equation and no linear text for it', async () => {
    const doc = await load(`<w:p>${wr('Area ')}${AREA}${wr(' m')}</w:p>`)
    const { ctx, calls } = loggingContext()
    renderPages(layoutDocx(doc, measure(), { math: context(doc) }), ctx)
    expect(calls.filter(call => call.name === 'fillText').map(call => call.args[0])).toEqual(['Area', ' ', ' ', 'm'])
    expect(calls.some(call => call.name === 'fill')).toBe(true)
  })

  it('a hostile equation keeps its linear text and marks its page', async () => {
    const doc = await load(`<w:p>${wr('Deep ')}${HOSTILE}</w:p><w:p>${wr('Fine ')}${AREA}</w:p>`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const plain = layoutDocx(doc, m)
    expect(pages[0].diagnostics).toEqual(['math-linear-fallback'])
    // The hostile run lays out exactly as stage 0; the good one still draws.
    expect(pages[0].lines[0]).toEqual(plain[0].lines[0])
    expect(mathSegs(pages[0].lines).map(seg => seg.text)).toEqual(['πr^2'])
  })
})

describe('equations everywhere layoutParagraph runs', () => {
  it('in a table cell', async () => {
    const doc = await load(`<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>${wr('Cell ')}${AREA}</w:p></w:tc></w:tr></w:tbl>`)
    const pages = layoutDocx(doc, measure(), { math: context(doc) })
    expect(mathSegs(pages[0].lines).map(seg => seg.text)).toEqual(['πr^2'])
  })

  it('in a footnote', async () => {
    const doc = await load(`<w:p>${wr('Body')}<w:r><w:footnoteReference w:id="1"/></w:r></w:p>`)
    const note = para(`${wr('Note ')}${AREA}`)
    doc.footnotes = [{ id: 1, paragraphs: [note], blocks: [{ kind: 'p', paragraph: note }] }]
    const pages = layoutDocx(doc, measure(), { math: context(doc) })
    expect(mathSegs(pages[0].footnotes!.lines).map(seg => seg.text)).toEqual(['πr^2'])
  })

  it('in a header, laid out again at paint time, drawn above the body', async () => {
    const doc = await load(`<w:p>${wr('Body text')}</w:p>`)
    doc.sections[0].headerBlocks = [{ kind: 'p', paragraph: para(`${wr('Head ')}${AREA}`) }]
    const math = context(doc)
    const drawSpy = vi.fn(math.draw)
    const pages = layoutDocx(doc, measure(), { math: { ...math, draw: drawSpy } })
    const { ctx } = loggingContext()
    renderPages(pages, ctx)
    expect(drawSpy).toHaveBeenCalledTimes(1)
    expect(drawSpy.mock.calls[0][3] as number).toBeLessThan(pages[0].lines[0].yPx)
  })

  it('a refused equation in a header marks the page', async () => {
    const doc = await load(`<w:p>${wr('Body text')}</w:p>`)
    doc.sections[0].headerBlocks = [{ kind: 'p', paragraph: para(`${wr('Head ')}${HOSTILE}`) }]
    const pages = layoutDocx(doc, measure(), { math: context(doc) })
    expect(pages[0].diagnostics).toEqual(['math-linear-fallback'])
  })
})

describe('repeated layout parses each element once', () => {
  it('two layoutDocx calls, a header on every page: one parse per element', async () => {
    const filler = Array.from({ length: 80 }, (_, i) => `<w:p>${wr(`Line ${i}`)}</w:p>`).join('')
    const doc = await load(`<w:p>${wr('Body ')}${AREA}</w:p>${filler}`)
    doc.sections[0].headerBlocks = [{ kind: 'p', paragraph: para(`${wr('Head ')}${FRACTION}`) }]
    const parseSpy = vi.mocked(parse)
    parseSpy.mockClear()
    // A fresh context per call, as the paint path builds one per getPaintables.
    const first = layoutDocx(doc, measure(), { math: context(doc) })
    layoutDocx(doc, measure(), { math: context(doc) })
    expect(first.length).toBeGreaterThan(1)
    const { ctx } = loggingContext()
    renderPages(first, ctx)
    // One for the body equation, one for the header's (math settings are parsed separately, not by `parse`).
    expect(parseSpy).toHaveBeenCalledTimes(2)
  })
})

describe('run properties reach the equation', () => {
  it('a red run paints the equation red', async () => {
    const doc = await load(`<w:p>${wr('Area ')}${AREA}</w:p>`)
    mathRunOf(doc).color = 'FF0000'
    const { ctx, calls } = loggingContext()
    renderPages(layoutDocx(doc, measure(), { math: context(doc) }), ctx)
    const fills = calls.filter(call => call.name === 'fill')
    expect(fills.length).toBeGreaterThan(0)
    expect(fills.every(call => call.fillStyle === '#ff0000')).toBe(true)
  })

  it('a superscripted run draws its equation at 0.7 of the size', async () => {
    const doc = await load(`<w:p>${wr('Area ')}${AREA}</w:p>`)
    const m = measure()
    const normal = mathSegs(layoutDocx(doc, m, { math: context(doc) })[0].lines)[0].math!
    mathRunOf(doc).vertAlign = 'superscript'
    const raised = mathSegs(layoutDocx(doc, m, { math: context(doc) })[0].lines)[0].math!
    expect(raised.width / normal.width).toBeCloseTo(0.7, 6)
    expect(raised.ascent / normal.ascent).toBeCloseTo(0.7, 6)
  })
})

describe('documents without equations', () => {
  it('lay out the same with and without the math context, header and table included', async () => {
    const doc = await load(`<w:p>${wr('Plain text')}</w:p><w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p>${wr('Cell')}</w:p></w:tc></w:tr></w:tbl>`)
    doc.sections[0].headerBlocks = [{ kind: 'p', paragraph: para(wr('Head')) }]
    const m = measure()
    const withMath: PageLayout[] = layoutDocx(doc, m, { math: context(doc) })
    expect(withMath).toEqual(layoutDocx(doc, m))
  })
})
