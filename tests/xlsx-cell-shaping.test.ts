// @vitest-environment node
// Stage 4 of text shaping: Excel cell text on the static path (sheet pages and print pages of getPaintables).
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import { OfficePackage } from '../src/core/zip'
import { loadShaper } from '../src/core/shaping'
import { createRecordingContext, type TextSpan } from '../src/core/search'
import { cellFontString, cellShapeStyle } from '../src/xlsx/cellFont'
import { layoutCellBody, paintCellLayout, textMeasurer } from '../src/xlsx/render'
import { parseXlsx } from '../src/xlsx/parse'
import type { XlsxCell, XlsxCellStyle, XlsxSheet } from '../src/xlsx/types'
import { getPaintables } from '../src/render/paint'
import { buildXlsx } from '../src/testdata/ooxml-builders'

const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
const carlito = { fonts: [{ family: 'Carlito', data: font('Carlito-Regular.ttf') }], aliases: { Calibri: 'Carlito' } }
const PX = 96 / 72
// Carlito's unkerned advances for AVATAR total 6827 units of its 2048 per em.
const AVATAR_EM = 6827 / 2048

/** A canvas that reports what reached `fillText` and how often a path was filled. */
function canvas(width = 600, height = 200) {
  const surface = createCanvas(width, height), ctx = surface.getContext('2d') as unknown as CanvasRenderingContext2D
  const texts: string[] = [], counts = { fill: 0 }
  const fillText = ctx.fillText.bind(ctx), fill = ctx.fill.bind(ctx)
  ctx.fillText = (...args: Parameters<typeof fillText>) => { texts.push(args[0]); fillText(...args) }
  ctx.fill = ((...args: []) => { counts.fill++; fill(...args) }) as typeof ctx.fill
  return { ctx, texts, counts }
}
const sheet = { name: 'One', rows: [], cells: [] } as unknown as XlsxSheet
const cell = (value: string | number, style: Partial<XlsxCellStyle> = {}): XlsxCell =>
  ({ ref: 'A1', row: 0, col: 0, value, styleIndex: 0, style: { numFmtId: 0, fontSizePt: 11, ...style } }) as XlsxCell

describe('cell text shaping', () => {
  it('reads a cell font string back as the shaper\'s style, without kerning or ligatures', () => {
    expect(cellShapeStyle(cellFontString({ bold: true, italic: true, fontName: 'Arial' }, 10.5))).toMatchObject({ fontFamily: 'Arial', fontSizePt: 10.5, bold: true, italic: true })
    const calibri = cellShapeStyle(cellFontString(undefined, 11))!
    expect(calibri).toMatchObject({ fontFamily: 'Calibri', fontSizePt: 11, bold: false, italic: false })
    expect(calibri.simpleFeatures).toContain('kern=0')
    expect(calibri.simpleFeatures).toContain('liga=0')
    expect(cellShapeStyle('12px serif')).toBeUndefined()
  })

  it('measures with the shaper what it can set, and with the canvas the rest', async () => {
    const { shaper } = await loadShaper(carlito)
    const { ctx } = canvas(), font = cellFontString(undefined, 11)
    const shaped = textMeasurer(ctx, shaper), plain = textMeasurer(ctx)
    expect(shaped(font, 'AVATAR')).toBeCloseTo(AVATAR_EM * 11 * PX, 6)
    expect(shaped.shaper).toBe(shaper)
    expect(plain.shaper).toBeUndefined()
    // No font here has the emoji, and no font at all is given for Arial: both are the canvas's.
    expect(shaped(font, '\u{1F600}')).toBe(plain(font, '\u{1F600}'))
    const arial = cellFontString({ fontName: 'Arial' }, 11)
    expect(shaped(arial, 'AVATAR')).toBe(plain(arial, 'AVATAR'))
  })

  it('draws plain cell text by the shaper at the measured width', async () => {
    const { shaper } = await loadShaper(carlito)
    const { ctx, texts, counts } = canvas()
    const body = layoutCellBody(ctx, sheet, cell('AVATAR'), 0, 0, 300, 20, textMeasurer(ctx, shaper))
    expect(body.text).toMatchObject({ kind: 'plain', text: 'AVATAR' })
    expect((body.text as { width: number }).width).toBeCloseTo(AVATAR_EM * 11 * PX, 6)
    paintCellLayout(ctx, body, { width: 600, height: 200 }, 'all', shaper)
    expect(texts).toEqual([])
    expect(counts.fill).toBeGreaterThan(0)
  })

  it('measures a plain cell by the font it was given, not the canvas\'s normalised reading of it', async () => {
    const { shaper } = await loadShaper(carlito)
    const { ctx } = canvas()
    // A browser reads `ctx.font` back in px with bare family names.
    const proto = Object.getPrototypeOf(ctx) as object, own = Object.getOwnPropertyDescriptor(proto, 'font')!
    Object.defineProperty(ctx, 'font', { configurable: true, set(value: string) { own.set!.call(ctx, value) }, get: () => '14.6667px Calibri, Carlito, Arial, sans-serif' })
    const body = layoutCellBody(ctx, sheet, cell('AVATAR'), 0, 0, 300, 20, textMeasurer(ctx, shaper))
    expect((body.text as { width: number }).width).toBeCloseTo(AVATAR_EM * 11 * PX, 6)
  })

  it('keeps the canvas for a cell without a shaper, and for text the shaper cannot set', async () => {
    const { shaper } = await loadShaper(carlito)
    const without = canvas()
    paintCellLayout(without.ctx, layoutCellBody(without.ctx, sheet, cell('AVATAR'), 0, 0, 300, 20, textMeasurer(without.ctx)), { width: 600, height: 200 })
    expect(without.texts).toEqual(['AVATAR'])
    const emoji = canvas()
    paintCellLayout(emoji.ctx, layoutCellBody(emoji.ctx, sheet, cell('\u{1F600}'), 0, 0, 300, 20, textMeasurer(emoji.ctx, shaper)), { width: 600, height: 200 }, 'all', shaper)
    expect(emoji.texts).toEqual(['\u{1F600}'])
  })

  it('lays out and draws wrapped, aligned and rotated cell text by the shaper', async () => {
    const { shaper } = await loadShaper(carlito)
    for (const style of [{ wrapText: true }, { horizontal: 'center' }, { textRotation: 45 }, { textRotation: 255 }] as Array<Partial<XlsxCellStyle>>) {
      const { ctx, texts, counts } = canvas()
      const body = layoutCellBody(ctx, sheet, cell('AVATAR AVATAR AVATAR', style), 0, 0, 60, 120, textMeasurer(ctx, shaper))
      expect(body.text?.kind).toBe('layout')
      paintCellLayout(ctx, body, { width: 600, height: 200 }, 'all', shaper)
      expect(texts, JSON.stringify(style)).toEqual([])
      expect(counts.fill, JSON.stringify(style)).toBeGreaterThan(0)
    }
    // The wrap follows the shaper's widths: a box one and a half AVATARs wide holds one word a line.
    const { ctx } = canvas()
    const wrapped = layoutCellBody(ctx, sheet, cell('AVATAR AVATAR AVATAR', { wrapText: true }), 0, 0, AVATAR_EM * 11 * PX * 1.5, 120, textMeasurer(ctx, shaper))
    expect((wrapped.text as { lines: number }).lines).toBe(3)
  })

  it('judges a number\'s fit in the cell\'s own face when the shaper has it', async () => {
    // "Wide" is a face no canvas has; the shaper sets it in Liberation Mono, far wider than Calibri.
    const { shaper } = await loadShaper({ fonts: [...carlito.fonts, { family: 'Wide', data: font('LiberationMono-Regular.ttf') }], aliases: carlito.aliases })
    const { ctx } = canvas(), number = cell(123456789, { fontName: 'Wide', numFmtId: 1 })
    // 74 px holds nine digits in Calibri (7.4 px each), not in the mono face (8.8 px each).
    const withShaper = layoutCellBody(ctx, sheet, number, 0, 0, 74, 20, textMeasurer(ctx, shaper))
    expect(withShaper.formattedText).toMatch(/^#+$/)
    const withoutShaper = layoutCellBody(ctx, sheet, number, 0, 0, 74, 20, textMeasurer(ctx))
    expect(withoutShaper.formattedText).toBe('123456789')
  })

  it('keeps Excel\'s fit for a number the shaper has the face for but cannot set', () => {
    // The shaper knows the family and still cannot set this text (a missing glyph, say), so the canvas draws it,
    // in a fallback face a third wider than Calibri here. Excel's own widths then decide, as without a shaper.
    const { ctx } = canvas(), canvasMeasure = textMeasurer(ctx)
    const refusing = { covers: () => true, shape: () => undefined } as unknown as NonNullable<Awaited<ReturnType<typeof loadShaper>>['shaper']>
    const measured = Object.assign((_font: string, text: string) => canvasMeasure(cellFontString(undefined, 11), text) * 4 / 3, { shaper: refusing })
    const width = Math.ceil(canvasMeasure(cellFontString(undefined, 11), '123456789') * 1.15)
    expect(layoutCellBody(ctx, sheet, cell(123456789, { fontName: 'Digits', numFmtId: 1 }), 0, 0, width, 20, measured).formattedText).toBe('123456789')
  })

  it('shapes control whitespace as spaces, as the canvas draws it', async () => {
    const { shaper } = await loadShaper(carlito)
    const { ctx } = canvas(), measured = textMeasurer(ctx, shaper), fontString = cellFontString(undefined, 11)
    for (const control of ['\t', '\n', '\f', '\r']) expect(measured(fontString, `A${control}B`), JSON.stringify(control)).toBe(measured(fontString, 'A B'))
  })

  it('asks the shaper for the same face on the plain and the laid-out path', async () => {
    const { shaper } = await loadShaper({ fonts: [{ family: 'Wide', data: font('LiberationMono-Regular.ttf') }] })
    for (const style of [{}, { horizontal: 'center' }] as Array<Partial<XlsxCellStyle>>) {
      const { ctx, texts } = canvas()
      // The font string drops the characters CSS cannot carry in a name; both paths shape "Wide".
      paintCellLayout(ctx, layoutCellBody(ctx, sheet, cell('AVATAR', { fontName: 'Wi;de', ...style }), 0, 0, 300, 20, textMeasurer(ctx, shaper)), { width: 600, height: 200 }, 'all', shaper)
      expect(texts, JSON.stringify(style)).toEqual([])
    }
  })

  it('shapes the cells of a sheet page, and still records their text for search', async () => {
    const doc = await parseXlsx(await OfficePackage.load(await buildXlsx([{ name: 'One', rows: [
      { r: 1, cells: [{ ref: 'A1', v: 'Cell', t: 'str' }, { ref: 'B1', v: 42 }] },
    ] }])))
    const registerFont = async () => {}
    const pages = await getPaintables(doc, { registerFont, shaping: carlito }), unshaped = await getPaintables(doc, { registerFont })
    try {
      const page = canvas(pages[0].spec.widthPx, pages[0].spec.heightPx)
      pages[0].paint(page.ctx)
      expect(page.texts).toEqual([])
      expect(page.counts.fill).toBeGreaterThan(0)
      const before = canvas(unshaped[0].spec.widthPx, unshaped[0].spec.heightPx)
      unshaped[0].paint(before.ctx)
      expect(before.texts).toEqual(expect.arrayContaining(['Cell', '42']))
      // A recording context hears only fillText; the shaped cells report themselves, at the shaper's widths.
      const spans: TextSpan[] = []
      pages[0].paint(createRecordingContext(canvas(pages[0].spec.widthPx, pages[0].spec.heightPx).ctx, spans))
      const cellSpan = spans.find(span => span.text === 'Cell')!
      expect(spans.map(span => span.text)).toEqual(expect.arrayContaining(['Cell', '42']))
      const { shaper } = await loadShaper(carlito)
      expect(cellSpan.width).toBeCloseTo(textMeasurer(page.ctx, shaper)(cellFontString(undefined, cellSpan.fontSize * 72 / 96), 'Cell'), 3)
    } finally { pages.dispose(); unshaped.dispose() }
  })
})
