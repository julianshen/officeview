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
