// @vitest-environment node
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import { parseXmlOrdered } from '../src/core/xml'
import { PAINT_MATH, RECORD_TEXT, type PaintMathLine } from '../src/core/text-recording'
import type { MathContextLike } from '../src/core/math-types'
import { loadMathFont, mathContextFor } from '../src/docx/math-font'
import { parseTextBody } from '../src/drawing/text-parse'
import { layoutTextBody, mathRefusal, type PlacedTextSegment, type TextLayout } from '../src/drawing/text-layout'
import { createTextBodyMeasurer, paintTextBody } from '../src/drawing/text-paint'
import type { DrawingTextBody } from '../src/drawing/text'
import { OfficePackage } from '../src/core/zip'
import { parsePptx } from '../src/pptx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { resolveMathAlternate } from '../src/drawing/math-alternates'

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const run = (text: string) => `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r>`
/** A fraction 1/2: taller than the text around it, so line growth is visible. */
const FRACTION = '<m:oMath><m:f><m:num><m:r><a:rPr sz="1800"/><m:t>1</m:t></m:r></m:num><m:den><m:r><a:rPr sz="1800"/><m:t>2</m:t></m:r></m:den></m:f></m:oMath>'
const equation = (omml: string) => `<a14:m>${omml}</a14:m>`

function body(paragraphs: string, bodyPr = '<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>'): DrawingTextBody {
  return parseTextBody(parseXmlOrdered(`<p:txBody xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ${NS}>${bodyPr}<a:lstStyle/>${paragraphs}</p:txBody>`),
    undefined, undefined, {}, [], { math: true })
}

const identityFont = (family: string): string => family
const ctx2d = () => createCanvas(800, 600).getContext('2d') as unknown as CanvasRenderingContext2D
const measure = createTextBodyMeasurer(ctx2d(), identityFont)
const mathSegments = (layout: TextLayout): PlacedTextSegment[] => layout.lines.flatMap(line => line.segments.filter(s => s.math))

let math: MathContextLike
beforeAll(async () => {
  const font = await loadMathFont(async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf'))))
  math = mathContextFor(font)
})

describe('the DrawingML text layout hosts equations', () => {
  it('places text and an equation on one baseline, in source order', () => {
    for (const powerPoint of [false, true]) {
      const b = body(`<a:p>${run('Area = ')}${equation(FRACTION)}${run(' cm')}<a:endParaRPr sz="1800"/></a:p>`)
      b.powerPoint = powerPoint
      const layout = layoutTextBody(b, 600, 400, measure, undefined, { math })
      expect(layout.lines).toHaveLength(1)
      const [line] = layout.lines
      const index = line.segments.findIndex(s => s.math)
      expect(index).toBeGreaterThan(0)
      const item = line.segments[index]
      expect(item.text).toBe('1/2')
      expect(line.segments.slice(0, index).map(s => s.text).join('')).toBe('Area = ')
      expect(line.segments.slice(index + 1).map(s => s.text).join('')).toBe(' cm')
      const before = line.segments[index - 1], after = line.segments[index + 1]
      expect(item.x).toBeGreaterThanOrEqual(before.x + before.width - 1e-6)
      expect(item.x + item.width).toBeLessThanOrEqual(after.x + 1e-6)
      expect(item.width).toBe(item.math!.width)
      expect(line.baseline - line.y).toBeGreaterThanOrEqual(item.math!.ascent - 1e-6)
      expect(line.y + line.height - line.baseline).toBeGreaterThanOrEqual(item.math!.descent - 1e-6)
    }
  })

  it('wraps the equation as one unit', () => {
    const b = body(`<a:p>${run('Area = ')}${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`)
    const wide = layoutTextBody(b, 600, 400, measure, undefined, { math })
    const [item] = mathSegments(wide)
    const textWidth = wide.lines[0].segments.filter(s => !s.math).reduce((sum, s) => sum + s.width, 0)
    const narrow = layoutTextBody(b, textWidth + item.width / 2, 400, measure, undefined, { math })
    expect(narrow.lines).toHaveLength(2)
    expect(narrow.lines[0].segments.some(s => s.math)).toBe(false)
    expect(narrow.lines[1].segments[0].math).toBeDefined()
    expect(narrow.lines[1].segments[0].text).toBe('1/2')
    expect(mathSegments(narrow)).toHaveLength(1)
  })

  it('gives each equation of an m:oMathPara its own item, with a line break between', () => {
    const para = '<m:oMathPara><m:oMath><m:r><a:rPr sz="1800"/><m:t>a</m:t></m:r></m:oMath><m:oMath><m:r><a:rPr sz="1800"/><m:t>b</m:t></m:r></m:oMath></m:oMathPara>'
    const layout = layoutTextBody(body(`<a:p>${equation(para)}<a:endParaRPr sz="1800"/></a:p>`), 600, 400, measure, undefined, { math })
    expect(layout.lines).toHaveLength(2)
    expect(mathSegments(layout).map(s => [s.text, s.sourceStart, s.sourceEnd])).toEqual([['a', 0, 1], ['b', 2, 3]])
    expect(mathSegments(layout).map(s => layout.lines.findIndex(line => line.segments.includes(s)))).toEqual([0, 1])
  })

  it('shrinks the equation with normAutofit', () => {
    const paragraphs = `<a:p>${run('Area = ')}${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`
    const full = mathSegments(layoutTextBody(body(paragraphs), 600, 400, measure, undefined, { math }))[0]
    const scaled = body(paragraphs, '<a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:normAutofit fontScale="50000"/></a:bodyPr>')
    expect(scaled.autofit).toMatchObject({ kind: 'normal', fontScale: 0.5 })
    const half = mathSegments(layoutTextBody(scaled, 600, 400, measure, undefined, { math }))[0]
    expect(Math.abs(half.width - full.width * 0.5)).toBeLessThanOrEqual(1)
  })

  it('without a math context, draws the linear text as before', () => {
    const b = body(`<a:p>${run('Area = ')}${equation(FRACTION)}${run(' cm')}<a:endParaRPr sz="1800"/></a:p>`)
    const layout = layoutTextBody(b, 600, 400, measure)
    expect(layout.lines.flatMap(line => line.segments.map(s => s.text)).join('')).toBe('Area = 1/2 cm')
    expect(mathSegments(layout)).toEqual([])
  })

  it('records the linear text once and announces it to a paint observer', () => {
    const b = body(`<a:p>${run('Area = ')}${equation(FRACTION)}${run(' cm')}<a:endParaRPr sz="1800"/></a:p>`)
    const recording = ctx2d() as CanvasRenderingContext2D & { [RECORD_TEXT]?: unknown }
    const recorded: string[] = []
    recording[RECORD_TEXT] = (text: string) => { recorded.push(text) }
    paintTextBody(b, recording, 10, 20, 600, 400, identityFont, undefined, { math })
    expect(recorded.filter(text => text === '1/2')).toHaveLength(1)
    expect(recorded.join('')).toBe('Area = 1/2 cm')

    const painting = ctx2d() as CanvasRenderingContext2D & { [PAINT_MATH]?: unknown }
    const calls: PaintMathLine[] = []
    let drawn = 0
    painting[PAINT_MATH] = (line: PaintMathLine, draw: () => void) => { calls.push(line); draw(); drawn++ }
    paintTextBody(b, painting, 10, 20, 600, 400, identityFont, undefined, { math })
    const layout = layoutTextBody(b, 600, 400, createTextBodyMeasurer(painting, identityFont), undefined, { math })
    const line = layout.lines[0], item = mathSegments(layout)[0]
    expect(calls).toHaveLength(1)
    expect(drawn).toBe(1)
    expect(calls[0]).toMatchObject({ text: '1/2', line: 0, lines: 1 })
    expect(calls[0].x).toBeCloseTo(10 + item.x, 6)
    expect(calls[0].y).toBeCloseTo(20 + line.baseline - item.math!.ascent, 6)
    expect(calls[0].width).toBeCloseTo(item.math!.width, 6)
    expect(calls[0].height).toBeCloseTo(item.math!.ascent + item.math!.descent, 6)
  })

  it('draws the equation as ink in its box, in the run colour, with no fillText of its linear text', () => {
    const red = '<m:oMath><m:f><m:num><m:r><a:rPr sz="3600"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><m:t>1</m:t></m:r></m:num><m:den><m:r><m:t>2</m:t></m:r></m:den></m:f></m:oMath>'
    const b = body(`<a:p>${equation(red)}<a:endParaRPr sz="3600"/></a:p>`)
    const canvas = createCanvas(400, 300)
    const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    const filled: string[] = []
    const fillText = ctx.fillText.bind(ctx)
    ctx.fillText = (text: string, x: number, y: number, maxWidth?: number) => { filled.push(text); fillText(text, x, y, maxWidth) }
    paintTextBody(b, ctx, 10, 20, 380, 260, identityFont, undefined, { math })
    expect(filled).not.toContain('1/2')
    const layout = layoutTextBody(b, 380, 260, createTextBodyMeasurer(ctx, identityFont), undefined, { math })
    const line = layout.lines[0], item = mathSegments(layout)[0]
    const left = Math.floor(10 + item.x), top = Math.floor(20 + line.baseline - item.math!.ascent)
    const data = ctx.getImageData(left, top, Math.ceil(item.math!.width) + 1, Math.ceil(item.math!.ascent + item.math!.descent) + 1).data
    let red255 = 0, other = 0
    for (let i = 0; i < data.length; i += 4) {
      if (data[i + 3] < 200) continue
      if (data[i] > 200 && data[i + 1] < 60 && data[i + 2] < 60) red255++
      else other++
    }
    expect(red255).toBeGreaterThan(20)
    expect(other).toBe(0)
  })

  it('refuses vertical and warped bodies and refused equations', () => {
    const plain = body(`<a:p>${run('Area = ')}${equation(FRACTION)}</a:p>`)
    expect(mathRefusal(plain, math)).toBeUndefined()
    expect(mathRefusal(body(`<a:p>${equation(FRACTION)}</a:p>`, '<a:bodyPr vert="vert"/>'), math)).toBeTypeOf('string')
    expect(mathRefusal(body(`<a:p>${equation(FRACTION)}</a:p>`, '<a:bodyPr><a:prstTxWarp prst="textArchUp"><a:avLst/></a:prstTxWarp></a:bodyPr>'), math)).toBeTypeOf('string')
    expect(mathRefusal(body(`<a:p>${equation(FRACTION)}</a:p>`, '<a:bodyPr><a:prstTxWarp prst="textNoShape"><a:avLst/></a:prstTxWarp></a:bodyPr>'), math)).toBeUndefined()
    const pastLimit = `<m:oMath><m:r><m:t>${'x'.repeat(100_001)}</m:t></m:r></m:oMath>`
    expect(mathRefusal(body(`<a:p>${run('a')}${equation(pastLimit)}</a:p>`), math)).toBeTypeOf('string')
    // A refused equation keeps its linear text in the layout (a line break inside an inline equation is refused).
    const broken = `<m:oMath><m:r><m:t>x</m:t></m:r><m:r><m:br/><m:t>y</m:t></m:r></m:oMath>`
    expect(mathRefusal(body(`<a:p>${equation(broken)}</a:p>`), math)).toBeTypeOf('string')
    const layout = layoutTextBody(body(`<a:p>${equation(broken)}</a:p>`), 600, 400, measure, undefined, { math })
    expect(mathSegments(layout)).toEqual([])
    expect(layout.lines.flatMap(line => line.segments.map(s => s.text)).join('')).toBe('x\ny')
  })
})

describe('equations whose run paint a flat colour cannot carry', () => {
  const styled = (rPr: string) => body(`<a:p>${run('x = ')}${equation(`<m:oMath><m:r><a:rPr sz="1800">${rPr}</a:rPr><m:t>y</m:t></m:r></m:oMath>`)}</a:p>`)

  it('refuses an outlined, gradient-filled or pattern-filled equation and accepts a solid one', () => {
    const outlined = styled('<a:ln w="12700"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill></a:ln><a:noFill/>')
    expect(outlined.paragraphs[0].runs[1].textOutline).toBeDefined()
    expect(mathRefusal(outlined, math)).toMatch(/outline/)
    const gradient = styled('<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs><a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>')
    expect(gradient.paragraphs[0].runs[1].textFill?.kind).toBe('gradient')
    expect(mathRefusal(gradient, math)).toMatch(/gradient/)
    const pattern = styled('<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr><a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>')
    expect(pattern.paragraphs[0].runs[1].textFill?.kind).toBe('pattern')
    expect(mathRefusal(pattern, math)).toMatch(/pattern/)
    const solid = styled('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>')
    expect(solid.paragraphs[0].runs[1].color).toBe('#FF0000')
    expect(mathRefusal(solid, math)).toBeUndefined()
  })
})

describe('alignment and width rules from the Office-authored files', () => {
  const display = (pPr: string, paraPr = '') => body(`<a:p>${pPr}${equation(`<m:oMathPara>${paraPr}${FRACTION}</m:oMathPara>`)}<a:endParaRPr sz="1800"/></a:p>`)
  /** The item's centre minus the line's centre (insets are 0 and the box is 600 px wide). */
  const offCentre = (b: DrawingTextBody, width = 600) => {
    const [item] = mathSegments(layoutTextBody(b, width, 400, measure, undefined, { math }))
    return item.x + item.width / 2 - width / 2
  }

  it('centres a display equation with no m:jc, even in a left-aligned paragraph', () => {
    expect(Math.abs(offCentre(display('')))).toBeLessThanOrEqual(1)
    expect(Math.abs(offCentre(display('<a:pPr algn="l"/>')))).toBeLessThanOrEqual(1)
    expect(Math.abs(offCentre(display('<a:pPr algn="r"/>')))).toBeLessThanOrEqual(1)
    expect(Math.abs(offCentre(display('<a:pPr algn="l"/>', '<m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr>')))).toBeLessThanOrEqual(1)
  })

  it('follows m:jc left and right on a display equation', () => {
    const left = mathSegments(layoutTextBody(display('<a:pPr algn="ctr"/>', '<m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>'), 600, 400, measure, undefined, { math }))[0]
    expect(left.x).toBeCloseTo(0, 6)
    const right = mathSegments(layoutTextBody(display('<a:pPr algn="l"/>', '<m:oMathParaPr><m:jc m:val="right"/></m:oMathParaPr>'), 600, 400, measure, undefined, { math }))[0]
    expect(right.x + right.width).toBeCloseTo(600, 6)
  })

  it('keeps the paragraph alignment for an inline equation', () => {
    const inline = (pPr: string) => mathSegments(layoutTextBody(body(`<a:p>${pPr}${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`), 600, 400, measure, undefined, { math }))[0]
    expect(inline('').x).toBeCloseTo(0, 6)
    const right = inline('<a:pPr algn="r"/>')
    expect(right.x + right.width).toBeCloseTo(600, 6)
  })

  it('refuses an equation wider than its box, and accepts one that just fits', () => {
    const b = body(`<a:p>${run('Area = ')}${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`, '<a:bodyPr lIns="91440" rIns="91440" tIns="0" bIns="0"/>')
    const [item] = mathSegments(layoutTextBody(b, 600, 400, measure, undefined, { math }))
    const fitting = item.width + 2 * 9.6
    expect(mathRefusal(b, math, fitting)).toBeUndefined()
    expect(mathRefusal(b, math, fitting - 0.5)).toMatch(/wider than its text box/)
    // A paragraph indent narrows the line the equation can start.
    const indented = body(`<a:p><a:pPr marL="95250"/>${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`, '<a:bodyPr lIns="91440" rIns="91440" tIns="0" bIns="0"/>')
    expect(mathRefusal(indented, math, fitting)).toMatch(/wider/)
    expect(mathRefusal(indented, math, fitting + 10)).toBeUndefined()
    // Under normAutofit the width is judged at the authored fontScale, the scale Office laid the box out at.
    const scaled = body(`<a:p>${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`, '<a:bodyPr lIns="91440" rIns="91440" tIns="0" bIns="0"><a:normAutofit fontScale="50000"/></a:bodyPr>')
    const [half] = mathSegments(layoutTextBody(scaled, 600, 400, measure, undefined, { math }))
    expect(mathRefusal(scaled, math, 2 * 9.6 + half.width)).toBeUndefined()
    expect(mathRefusal(scaled, math, 2 * 9.6 + half.width - 0.5)).toMatch(/wider/)
    const unscaled = body(`<a:p>${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`, '<a:bodyPr lIns="91440" rIns="91440" tIns="0" bIns="0"><a:normAutofit/></a:bodyPr>')
    expect(mathRefusal(unscaled, math, 2 * 9.6 + half.width)).toMatch(/wider/)
    // A body that doesn't wrap lets its text run past the box, in Office too: no width refusal.
    const unwrapped = body(`<a:p>${equation(FRACTION)}<a:endParaRPr sz="1800"/></a:p>`, '<a:bodyPr wrap="none" lIns="91440" rIns="91440" tIns="0" bIns="0"/>')
    expect(mathRefusal(unwrapped, math, 10)).toBeUndefined()
  })
})

describe('the Office-authored files', () => {
  const fixture = (name: string) => new Uint8Array(readFileSync(join(process.cwd(), 'tests/fixtures/omml-office', name)))
  type Choice = { source?: { name?: string }; widthEmu: number; heightEmu: number; textBody?: DrawingTextBody }
  const choices = (shapes: readonly { mathAlternate?: { choice: unknown[] } }[]) => shapes.flatMap(shape => (shape.mathAlternate?.choice ?? []) as Choice[])
  const px = (emu: number) => emu / 9525

  it('lays out the Office-authored PowerPoint boxes', async () => {
    const doc = await parsePptx(await OfficePackage.load(fixture('slide-equations.pptx')))
    const boxes: Record<string, Choice> = Object.fromEntries(choices(doc.slides[0].shapes).map(shape => [shape.source?.name, shape]))
    expect(Object.keys(boxes).sort()).toEqual(['boxA', 'boxB', 'boxC'])
    const lay = (box: Choice) => layoutTextBody(box.textBody!, px(box.widthEmu), px(box.heightEmu), measure, undefined, { math })
    for (const name of ['boxA', 'boxB']) expect(mathRefusal(boxes[name].textBody!, math, px(boxes[name].widthEmu))).toBeUndefined()

    const a = lay(boxes.boxA)
    expect(a.lines).toHaveLength(1)
    expect(a.lines[0].segments.map(s => !!s.math)).toEqual([false, true])
    expect(a.lines[0].segments[0].text).toBe('Area = ')

    const b = lay(boxes.boxB), [bItem] = mathSegments(b)
    const bInsets = px(boxes.boxB.textBody!.insetLeftEmu), bRight = px(boxes.boxB.widthEmu) - px(boxes.boxB.textBody!.insetRightEmu)
    expect(Math.abs(bItem.x + bItem.width / 2 - (bInsets + bRight) / 2)).toBeLessThanOrEqual(1)

    // boxC: at PowerPoint's fontScale 0.55 the equation is wider than the box, and PowerPoint broke it over three lines
    // (fallback-slide-c.png). Text boxes never break equations, so the box keeps its picture.
    const c = boxes.boxC
    expect(c.textBody!.autofit).toMatchObject({ kind: 'normal', fontScale: 0.55 })
    const noShrink = { ...c.textBody!, autofit: undefined, paragraphs: c.textBody!.paragraphs.map(p => ({ ...p, runs: p.runs.map(r => ({ ...r, fontSizePt: (r.fontSizePt ?? 12) * 0.55 })) })) }
    const [cItem] = mathSegments(layoutTextBody(noShrink, px(c.widthEmu), px(c.heightEmu), measure, undefined, { math }))
    expect(cItem.style.fontSizePt).toBeCloseTo(28 * 0.55, 6)
    expect(cItem.width).toBeGreaterThan(px(c.widthEmu) - px(c.textBody!.insetLeftEmu) - px(c.textBody!.insetRightEmu))
    expect(mathRefusal(c.textBody!, math, px(c.widthEmu))).toMatch(/wider than its text box/)
  })

  it('refuses the Office-authored Excel long equation', async () => {
    const doc = await parseXlsx(await OfficePackage.load(fixture('drawing-equations.xlsx')))
    const boxes: Record<string, Choice> = Object.fromEntries(choices(doc.sheets[0].drawings ?? []).map(shape => [shape.source?.name, shape]))
    expect(Object.keys(boxes).sort()).toEqual(['boxA', 'boxB', 'boxC'])
    const c = boxes.boxC
    const [item] = mathSegments(layoutTextBody(c.textBody!, px(c.widthEmu), px(c.heightEmu), measure, undefined, { math }))
    expect(item.style.fontSizePt).toBe(11)
    const available = px(c.widthEmu) - px(c.textBody!.insetLeftEmu) - px(c.textBody!.insetRightEmu)
    expect(item.width).toBeGreaterThan(available)
    expect(mathRefusal(c.textBody!, math, px(c.widthEmu))).toMatch(/wider than its text box/)
    for (const name of ['boxA', 'boxB']) expect(mathRefusal(boxes[name].textBody!, math, px(boxes[name].widthEmu))).toBeUndefined()
  })
})

describe('the shape decision uses the box width', () => {
  const fixture = (name: string) => new Uint8Array(readFileSync(join(process.cwd(), 'tests/fixtures/omml-office', name)))
  const nameOf = (shape: { mathAlternate?: { choice: unknown[] } }) => (shape.mathAlternate!.choice[0] as { source?: { name?: string } }).source?.name

  it('keeps the picture for the Office-authored boxes too wide to draw, and draws the rest', async () => {
    const slide = (await parsePptx(await OfficePackage.load(fixture('slide-equations.pptx')))).slides[0].shapes.filter(s => s.mathAlternate)
    expect(Object.fromEntries(slide.map(shape => [nameOf(shape), resolveMathAlternate(shape, math).use]))).toEqual({ boxA: 'choice', boxB: 'choice', boxC: 'fallback' })
    const sheet = ((await parseXlsx(await OfficePackage.load(fixture('drawing-equations.xlsx')))).sheets[0].drawings ?? []).filter(s => s.mathAlternate)
    const resolved: Record<string, { use: string; reason?: string }> = Object.fromEntries(sheet.map(shape => [nameOf(shape), resolveMathAlternate(shape, math)]))
    expect(Object.fromEntries(Object.entries(resolved).map(([name, r]) => [name, r.use]))).toEqual({ boxA: 'choice', boxB: 'choice', boxC: 'fallback' })
    expect(resolved.boxC).toMatchObject({ reason: 'an equation is wider than its text box' })
  })
})

describe('display style for m:oMathPara', () => {
  it('lays an m:oMathPara out in display style and an inline m:oMath in text style', () => {
    const item = (omml: string) => mathSegments(layoutTextBody(body(`<a:p>${equation(omml)}<a:endParaRPr sz="1800"/></a:p>`), 600, 400, measure, undefined, { math }))[0]
    const inline = item(FRACTION), display = item(`<m:oMathPara>${FRACTION}</m:oMathPara>`)
    // A display fraction keeps its numerator and denominator at full size; inline, they are script size.
    expect(display.math!.ascent + display.math!.descent).toBeGreaterThan(inline.math!.ascent + inline.math!.descent + 2)
    expect(display.text).toBe(inline.text)
    // The context is asked for display layout only for the m:oMathPara.
    const calls: Array<[string, boolean]> = []
    const spy: MathContextLike = { layoutEquation: (node, name, options) => { calls.push([name, options.display]); return math.layoutEquation(node, name, options) }, draw: math.draw }
    layoutTextBody(body(`<a:p>${equation(FRACTION)}</a:p><a:p>${equation(`<m:oMathPara>${FRACTION}</m:oMathPara>`)}</a:p>`), 600, 400, measure, undefined, { math: spy })
    expect([...new Set(calls.map(c => c.join(':')))].sort()).toEqual(['oMath:false', 'oMathPara:true'])
  })
})
