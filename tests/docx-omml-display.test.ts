// @vitest-environment node
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it, vi } from 'vitest'
import type { MathBox, MathFont } from '@officeview/omml'
import { buildTextIndex, createRecordingContext, type TextSpan } from '../src/core/search'
import { RECORD_TEXT } from '../src/core/text-recording'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type LineBox, type Segment } from '../src/docx/layout'
import { loadMathFont, mathContextOf, type OmmlMathContext } from '../src/docx/math-font'
import type { DocxMathBox } from '../src/docx/math-types'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const jcPr = (jc: string) => `<m:oMathParaPr><m:jc m:val="${jc}"/></m:oMathParaPr>`
/** A 1-inch-margin page `contentTwips` wide inside the margins (1440 twips = 96 px). */
const section = (contentTwips: number) => `<w:sectPr><w:pgSz w:w="${contentTwips + 2880}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>`
const CONTENT_X = 96
/** a+b+c+…: 26 terms joined by +, one long row with a break opportunity at every operator. */
const LONG = 'abcdefghijklmnopqrstuvwxyz'.split('').join('+')
/** A matrix one row past the package's limit (100 rows): the parser refuses it. */
const HOSTILE = `<m:oMath><m:m>${`<m:mr><m:e>${mr('x')}</m:e></m:mr>`.repeat(101)}</m:m></m:oMath>`

async function load(body: string, settingsXml?: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  if (settingsXml) zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}>${settingsXml}</w:settings>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const mathSegs = (lines: LineBox[]): Segment[] => lines.flatMap(line => line.segs).filter(seg => seg.math !== undefined)
/** Layout types a segment's box by what it reads; the box is the package's own (items, breaks), drawn as it is. */
const isPackageBox = (box: DocxMathBox): box is MathBox => 'items' in box && 'font' in box
function packageBox(box: DocxMathBox | undefined): MathBox {
  if (!box || !isPackageBox(box)) throw new Error('the segment carries no package box')
  return box
}

let font: MathFont
const context = (doc: DocxDocument): OmmlMathContext => mathContextOf(doc, font)
beforeAll(async () => { font = await loadMathFont(async () => fontBytes()) })

/** Paints the pages with a counted `draw`, returning the x each equation line was drawn at. */
function paintedXs(doc: DocxDocument, m: ReturnType<typeof measure>): { xs: number[]; boxes: MathBox[] } {
  const math = context(doc)
  const draw = vi.fn(math.draw)
  renderPages(layoutDocx(doc, m, { math: { ...math, draw } }), createCanvas(2000, 1200).getContext('2d') as unknown as CanvasRenderingContext2D)
  return { xs: draw.mock.calls.map(call => call[2]), boxes: draw.mock.calls.map(call => call[1]) }
}
const glyphs = (box: MathBox): number[] => box.items.flatMap(item => (item.kind === 'glyph' ? [item.glyphId] : []))

describe('a display equation', () => {
  it('centred: its segment centre sits at the content area centre, in layout and in paint', async () => {
    const contentTwips = 9360 // 624 px
    const doc = await load(`<w:p><m:oMathPara>${jcPr('center')}<m:oMath>${mr('x+y=z')}</m:oMath></m:oMathPara></w:p>${section(contentTwips)}`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const lines = pages[0].lines
    expect(lines.length).toBe(1)
    const seg = mathSegs(lines)[0]
    expect(seg.text).toBe('x+y=z')
    const centre = CONTENT_X + contentTwips / 15 / 2
    expect(lines[0].xPx + seg.penOffset! + seg.math!.width / 2).toBeCloseTo(centre, 6)
    expect(pages[0].diagnostics).toBeUndefined()

    const { xs, boxes } = paintedXs(doc, m)
    expect(xs.length).toBe(1)
    expect(Math.abs(xs[0] + boxes[0].width / 2 - centre)).toBeLessThanOrEqual(1e-6)
  })

  it('centerGroup: two equations of different widths start at the same x, one per line, no blank lines', async () => {
    const doc = await load(`<w:p><m:oMathPara>${jcPr('centerGroup')}<m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b+c+d+e=2')}</m:oMath></m:oMathPara></w:p>${section(9360)}`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const lines = pages[0].lines
    expect(lines.length).toBe(2)
    const segs = mathSegs(lines)
    expect(segs.map(seg => seg.text)).toEqual(['a=1', 'b+c+d+e=2'])
    expect(segs[0].math!.width).toBeLessThan(segs[1].math!.width)
    expect(lines[0].xPx + segs[0].penOffset!).toBeCloseTo(lines[1].xPx + segs[1].penOffset!, 6)

    const { xs, boxes } = paintedXs(doc, m)
    expect(xs.length).toBe(2)
    expect(xs[0]).toBeCloseTo(xs[1], 6)
    // The group (its widest line) is centred.
    expect(xs[1] + boxes[1].width / 2).toBeCloseTo(CONTENT_X + 624 / 2, 6)
  })

  // The package places lines within the paragraph's usable width, which no first-line indent narrows: a first-line or
  // hanging indent must not shift the first line of a placed display equation.
  for (const [name, ind] of [['first-line', '<w:ind w:firstLine="720"/>'], ['hanging', '<w:ind w:left="720" w:hanging="720"/>']] as const) {
    const indentLeft = name === 'hanging' ? 48 : 0
    it(`a ${name} indent does not shift centerGroup lines apart`, async () => {
      const doc = await load(`<w:p><w:pPr>${ind}</w:pPr><m:oMathPara>${jcPr('centerGroup')}<m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b+c+d+e=2')}</m:oMath></m:oMathPara></w:p>${section(9360)}`)
      const m = measure()
      const lines = layoutDocx(doc, m, { math: context(doc) })[0].lines
      const segs = mathSegs(lines)
      expect(segs.length).toBe(2)
      expect(lines[0].xPx + segs[0].penOffset!).toBeCloseTo(lines[1].xPx + segs[1].penOffset!, 6)
      const { xs, boxes } = paintedXs(doc, m)
      expect(xs[0]).toBeCloseTo(xs[1], 6)
      expect(xs[1] + boxes[1].width / 2).toBeCloseTo(CONTENT_X + indentLeft + (624 - indentLeft) / 2, 6)
    })
    it(`a ${name} indent leaves a centred equation centred`, async () => {
      const doc = await load(`<w:p><w:pPr>${ind}</w:pPr><m:oMathPara>${jcPr('center')}<m:oMath>${mr('x+y=z')}</m:oMath></m:oMathPara></w:p>${section(9360)}`)
      const m = measure()
      const { xs, boxes } = paintedXs(doc, m)
      expect(xs.length).toBe(1)
      expect(Math.abs(xs[0] + boxes[0].width / 2 - (CONTENT_X + indentLeft + (624 - indentLeft) / 2))).toBeLessThanOrEqual(1e-6)
    })
  }

  // A paragraph's own w:jc must not move a placed display equation: the package's jc placement wins.
  for (const wjc of ['center', 'right', 'both'] as const) {
    it(`w:jc=${wjc} on the paragraph leaves centred and centerGroup equations where they are without it`, async () => {
      const m = measure()
      const painted = async (pPr: string, oMathPara: string) => paintedXs(await load(`<w:p>${pPr}${oMathPara}</w:p>${section(9360)}`), m).xs
      const centred = `<m:oMathPara>${jcPr('center')}<m:oMath>${mr('x+y=z')}</m:oMath></m:oMathPara>`
      const group = `<m:oMathPara>${jcPr('centerGroup')}<m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b+c+d+e=2')}</m:oMath></m:oMathPara>`
      const withJc = `<w:pPr><w:jc w:val="${wjc}"/></w:pPr>`
      // Without m:jc the paragraph's w:jc reaches the stage 0 alignment (the package still places by defJc centerGroup).
      const defaulted = `<m:oMathPara><m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b+c+d+e=2')}</m:oMath></m:oMathPara>`
      const stage0 = layoutDocx(await load(`<w:p>${withJc}${defaulted}</w:p>${section(9360)}`), m)[0].lines
      expect(stage0[0].align).toBe(wjc === 'both' ? 'justify' : wjc)
      for (const oMathPara of [centred, group, defaulted]) {
        const expected = await painted('', oMathPara)
        const actual = await painted(withJc, oMathPara)
        expect(actual.length).toBe(expected.length)
        actual.forEach((x, i) => expect(Math.abs(x - expected[i])).toBeLessThanOrEqual(1e-6))
      }
    })
  }

  it('breaks a long equation into lines that fit the content width, recording its linear text once', async () => {
    const contentTwips = 4500 // 300 px
    const contentWidth = contentTwips / 15
    const doc = await load(`<w:p><m:oMathPara><m:oMath>${mr(LONG)}</m:oMath></m:oMathPara></w:p>${section(contentTwips)}`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const lines = pages[0].lines
    const segs = mathSegs(lines)
    expect(segs.length).toBeGreaterThanOrEqual(2)
    expect(lines.length).toBe(segs.length)
    // At least one line has break opportunities, so the fit check below is not vacuous.
    expect(segs.filter(seg => packageBox(seg.math).breaks!.length > 0).length).toBeGreaterThan(0)
    for (const [i, seg] of segs.entries()) {
      expect(lines[i].segs).toEqual([seg])
      const box = packageBox(seg.math)
      // A line with no break opportunity holds a single atom, which may overflow.
      if (box.breaks!.length > 0) expect(box.x! + box.width).toBeLessThanOrEqual(contentWidth + 1e-6)
      expect(lines[i].xPx + seg.penOffset!).toBeCloseTo(CONTENT_X + box.x!, 6)
    }
    // The continuation is indented by wrapIndent (1440 twips = 96 px by default).
    expect(segs[1].math!.x).toBeCloseTo(segs[0].math!.x! + 96, 6)
    expect(segs[0].text).toBe(LONG)
    expect(segs.slice(1).every(seg => seg.text === '')).toBe(true)

    const { xs, boxes } = paintedXs(doc, m)
    expect(xs.length).toBe(segs.length)
    xs.forEach((x, i) => expect(x).toBeCloseTo(CONTENT_X + boxes[i].x!, 6))

    // The painter records the linear text once, on the first line, whatever recorder is listening.
    const recordText = vi.fn()
    const recording = Object.assign(createCanvas(600, 1200).getContext('2d') as unknown as CanvasRenderingContext2D, { [RECORD_TEXT]: recordText })
    renderPages(pages, recording)
    expect(recordText.mock.calls.map(call => call[0])).toEqual([LONG])

    const spans: TextSpan[] = []
    renderPages(pages, createRecordingContext(createCanvas(600, 1200).getContext('2d') as unknown as CanvasRenderingContext2D, spans))
    // The page holds only the equation: its linear text, once, and nothing for the continuation lines.
    expect(spans.map(span => span.text)).toEqual([LONG])
    const index = await buildTextIndex([{ spec: { widthPx: pages[0].widthPx, heightPx: pages[0].heightPx }, paint: c => renderPages(pages, c) }])
    expect(index.pages[0].lines.map(line => line.text).join('')).toBe(LONG)
  })

  it('applies m:mathPr from settings.xml: brkBin after ends the line with the operator', async () => {
    const plus = font.glyphForCodePoint(0x2b)
    const body = `<w:p><m:oMathPara><m:oMath>${mr(LONG)}</m:oMath></m:oMathPara></w:p>${section(4500)}`
    const before = await load(body)
    const after = await load(body, `<m:mathPr><m:brkBin m:val="after"/></m:mathPr>`)
    expect(before.mathPr).toBeUndefined()
    expect(after.mathPr).toBeDefined()
    const m = measure()
    const boxesOf = (doc: DocxDocument) => mathSegs(layoutDocx(doc, m, { math: context(doc) })[0].lines).map(seg => packageBox(seg.math))
    const b = boxesOf(before), a = boxesOf(after)
    expect(b.length).toBeGreaterThanOrEqual(2)
    expect(a.length).toBeGreaterThanOrEqual(2)
    // before (the default): the operator starts the continuation; after: it ends the first line.
    expect(glyphs(b[1])[0]).toBe(plus)
    expect(glyphs(b[0]).at(-1)).not.toBe(plus)
    expect(glyphs(a[0]).at(-1)).toBe(plus)
    expect(glyphs(a[1])[0]).not.toBe(plus)
  })

  it('with m:dispDef off and no m:jc the package leaves placement to the paragraph, which stays centred', async () => {
    const doc = await load(`<w:p><m:oMathPara><m:oMath>${mr('x+y=z')}</m:oMath></m:oMathPara></w:p>${section(9360)}`, `<m:mathPr><m:dispDef m:val="0"/></m:mathPr>`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const line = pages[0].lines[0]
    const seg = mathSegs([line])[0]
    expect(seg.text).toBe('x+y=z')
    expect(line.align).toBe('center')
    const { xs, boxes } = paintedXs(doc, m)
    expect(xs.length).toBe(1)
    expect(xs[0] + boxes[0].width / 2).toBeCloseTo(CONTENT_X + 624 / 2, 6)
  })

  it('a refused oMathPara keeps stage 0: linear text, centred, and the page says so', async () => {
    const doc = await load(`<w:p><m:oMathPara>${HOSTILE}</m:oMathPara></w:p>${section(9360)}`)
    const m = measure()
    const pages = layoutDocx(doc, m, { math: context(doc) })
    const plain = layoutDocx(doc, m)
    expect(mathSegs(pages[0].lines)).toEqual([])
    expect(pages[0].lines).toEqual(plain[0].lines)
    expect(pages[0].lines.every(line => line.align === 'center')).toBe(true)
    expect(pages[0].diagnostics).toContain('math-linear-fallback')
    expect(plain[0].diagnostics).toBeUndefined()
  })

  it('without the math context a display paragraph lays out as stage 0', async () => {
    const doc = await load(`<w:p><m:oMathPara><m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b=2')}</m:oMath></m:oMathPara></w:p>${section(9360)}`)
    const pages = layoutDocx(doc, measure())
    expect(mathSegs(pages[0].lines)).toEqual([])
    expect(pages[0].lines.map(line => [line.align, line.segs.map(seg => seg.text).join('')])).toEqual([['center', 'a=1'], ['center', 'b=2']])
  })
})
