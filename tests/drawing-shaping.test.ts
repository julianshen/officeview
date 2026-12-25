// @vitest-environment node
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import JSZip from 'jszip'
import { OfficePackage } from '../src/core/zip'
import { loadShaper } from '../src/core/shaping'
import { attachedShaper, withAttachedShaper } from '../src/core/shaping/attach'
import { layoutTextBody } from '../src/drawing/text-layout'
import { createTextBodyMeasurer, paintTextBody } from '../src/drawing/text-paint'
import type { DrawingTextBody, DrawingTextRun } from '../src/drawing/text'
import { parseDocx } from '../src/docx/parse'
import { parsePptx } from '../src/pptx/parse'
import { parseXlsx } from '../src/xlsx/parse'
import { getPaintables } from '../src/render/paint'
import { buildDocx, buildPptx, buildXlsx } from '../src/testdata/ooxml-builders'

const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
const carlito = { fonts: [{ family: 'Carlito', data: font('Carlito-Regular.ttf') }], aliases: { Calibri: 'Carlito' } }
const PX = 96 / 72
// Carlito's unkerned advances for AVATAR total 6827 units of its 2048 per em.
const AVATAR_EM = 6827 / 2048

const body = (runs: DrawingTextRun[], extra: Partial<DrawingTextBody> = {}): DrawingTextBody => ({
  paragraphs: [{ runs, align: 'left', level: 0 }], anchor: 't', wrap: true, insetLeftEmu: 0, insetRightEmu: 0, insetTopEmu: 0, insetBottomEmu: 0, ...extra,
})
const run = (text: string, extra: Partial<DrawingTextRun> = {}): DrawingTextRun => ({ text, fontFamily: 'Calibri', fontSizePt: 24, color: '#000000', ...extra })
const plain = (family: string) => family

/** A canvas that reports what reached `fillText` and how often a path was filled or stroked. */
function canvas(width = 600, height = 200) {
  const surface = createCanvas(width, height), ctx = surface.getContext('2d') as unknown as CanvasRenderingContext2D
  const texts: string[] = [], counts = { fill: 0, stroke: 0 }
  const fillText = ctx.fillText.bind(ctx), fill = ctx.fill.bind(ctx), stroke = ctx.stroke.bind(ctx)
  ctx.fillText = (...args: Parameters<typeof fillText>) => { texts.push(args[0]); fillText(...args) }
  ctx.fill = ((...args: []) => { counts.fill++; fill(...args) }) as typeof ctx.fill
  ctx.stroke = ((...args: []) => { counts.stroke++; stroke(...args) }) as typeof ctx.stroke
  const ink = () => {
    const { data } = ctx.getImageData(0, 0, width, height)
    let left = width, right = -1
    for (let y = 0; y < height; y++) for (let x = 0; x < width; x++) if (data[(y * width + x) * 4 + 3] > 40) { left = Math.min(left, x); right = Math.max(right, x) }
    return { left, right }
  }
  return { ctx, texts, counts, ink }
}

describe('drawing text shaped with HarfBuzz', () => {
  it('carries the shaper with the resolver, and leaves the resolver it was given without one', async () => {
    const { shaper } = await loadShaper(carlito)
    const carried = withAttachedShaper(plain, shaper)
    expect(attachedShaper(carried)).toBe(shaper)
    expect(attachedShaper(plain)).toBeUndefined()
    expect(carried('Calibri')).toBe('Calibri')
    expect(withAttachedShaper(plain, undefined)).toBe(plain)
  })

  it('measures with the font\'s own advances and draws no canvas text', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx, texts, counts, ink } = canvas()
    const text = body([run('AVATAR')])
    const layout = layoutTextBody(text, 600, 200, createTextBodyMeasurer(ctx, resolve))
    const segment = layout.lines[0].segments[0]
    expect(segment.width).toBeCloseTo(AVATAR_EM * 24 * PX, 2)
    paintTextBody(text, ctx, 0, 0, 600, 200, resolve)
    expect(texts).toEqual([])
    expect(counts.fill).toBeGreaterThan(0)
    // The ink lies inside the measured advance.
    const { left, right } = ink()
    expect(left).toBeGreaterThanOrEqual(Math.floor(segment.x) - 1)
    expect(right).toBeLessThanOrEqual(Math.ceil(segment.x + segment.width) + 1)
  })

  it('without a shaper on the resolver nothing changes', async () => {
    const { ctx, texts } = canvas()
    const text = body([run('AVATAR')])
    const measure = createTextBodyMeasurer(ctx, plain)
    expect(measure.canvas).toBeUndefined()
    paintTextBody(text, ctx, 0, 0, 600, 200, plain)
    expect(texts).toEqual(['AVATAR'])
  })

  it('a family with no font stays with the canvas, piece by piece', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx, texts } = canvas()
    paintTextBody(body([run('Shaped '), run('canvas', { fontFamily: 'No Such Face' })]), ctx, 0, 0, 600, 200, resolve)
    expect(texts).toEqual(['canvas'])
  })

  it('kerns from the size the run names, and not by default', async () => {
    const { shaper } = await loadShaper(carlito)
    const { ctx } = canvas(), measure = createTextBodyMeasurer(ctx, withAttachedShaper(plain, shaper))
    const width = (extra: Partial<DrawingTextRun>) => measure('AVATAR', run('AVATAR', extra)).width
    expect(width({})).toBeCloseTo(AVATAR_EM * 32, 2)
    expect(width({ kernFromPt: 12 })).toBeLessThan(width({}) - 2)
    // 24 pt text is below a 36 pt threshold.
    expect(width({ kernFromPt: 36 })).toBeCloseTo(width({}), 5)
  })

  it('reads kern from the run properties', async () => {
    const zip = await JSZip.loadAsync(await buildPptx([{ off: ['0', '0'], ext: ['9525000', '9525000'], paragraphs: [{ runs: [{ text: 'replace' }] }] }]))
    const path = 'ppt/slides/slide1.xml'
    zip.file(path, (await zip.file(path)!.async('string')).replace(/<p:txBody>[\s\S]*?<\/p:txBody>/, '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr kern="1200"/><a:t>AV</a:t></a:r></a:p></p:txBody>'))
    const doc = await parsePptx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    expect(doc.slides[0].shapes[0].textBody!.paragraphs[0].runs[0].kernFromPt).toBe(12)
  })

  it('judges kerning at the size the text is set in, with an adapter\'s other settings', async () => {
    const { shaper } = await loadShaper(carlito)
    const { ctx } = canvas(), measure = createTextBodyMeasurer(ctx, withAttachedShaper(plain, shaper))
    const at = (fontSizePt: number, extra: Partial<DrawingTextRun> = {}) => measure('AVATAR', run('AVATAR', { fontSizePt, ...extra })).width / fontSizePt
    const word = { kernFromPt: 20, shapingFeatures: 'liga=0,clig=0,hlig=0,dlig=0,calt=0' }
    // The same run shrunk by autofit from 24 pt to 12 pt falls below its threshold and is no longer kerned.
    expect(at(24, word)).toBeLessThan(at(24) - 0.05)
    expect(at(12, word)).toBeCloseTo(at(12), 6)
  })

  it('keeps text the shaper cannot set apart from the text it can', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx, texts } = canvas()
    const text = body([run('ABC \u{1F600} DEF')])
    const measure = createTextBodyMeasurer(ctx, resolve)
    const segments = layoutTextBody(text, 600, 200, measure).lines[0].segments
    expect(segments.map(segment => [segment.text, measure.shapes!(segment.text, segment.style)])).toEqual([['ABC ', true], ['\u{1F600}', false], [' DEF', true]])
    // Each piece has the width of whoever sets it, so the line is as wide as the wrap check took it to be.
    for (const segment of segments) expect(segment.width).toBeCloseTo(measure(segment.text, segment.style).width, 6)
    paintTextBody(text, ctx, 0, 0, 600, 200, resolve)
    expect(texts).toEqual(['\u{1F600}'])
  })

  it('shapes the same after the cache has turned over its glyph budget', async () => {
    const { shaper } = await loadShaper(carlito)
    const style = { fontFamily: 'Calibri', fontSizePt: 12, bold: false, italic: false }
    const first = shaper!.shape('AVATAR', style)!.width
    // Sixty distinct lines of twenty thousand glyphs: more than the cache may hold.
    for (let line = 0; line < 60; line++) expect(shaper!.shape(`${line} `.padEnd(20000, 'ab'), style)!.width).toBeGreaterThan(0)
    expect(shaper!.shape('AVATAR', style)!.width).toBe(first)
  })

  it('adds character spacing after each cluster, measured and drawn alike', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx, texts, ink } = canvas()
    const measure = createTextBodyMeasurer(ctx, resolve)
    const tight = measure('AVATAR', run('AVATAR')).width, spaced = measure('AVATAR', run('AVATAR', { characterSpacingPt: 6 })).width
    expect(spaced).toBeCloseTo(tight + 6 * 6 * PX, 3)
    paintTextBody(body([run('AVATAR', { characterSpacingPt: 6 })]), ctx, 0, 0, 600, 200, resolve)
    expect(texts).toEqual([])
    // The last letter starts five gaps further right than unspaced: the ink widens by about that much.
    const wide = ink()
    const { ctx: plainCtx, ink: plainInk } = canvas()
    paintTextBody(body([run('AVATAR')]), plainCtx, 0, 0, 600, 200, resolve)
    const narrow = plainInk()
    expect((wide.right - wide.left) - (narrow.right - narrow.left)).toBeGreaterThan(5 * 6 * PX - 3)
    expect((wide.right - wide.left) - (narrow.right - narrow.left)).toBeLessThan(5 * 6 * PX + 3)
  })

  it('outlines shaped text by stroking its glyph paths', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx, texts, counts } = canvas()
    paintTextBody(body([run('AV', { textOutline: { color: '#ff0000', widthPx: 2 } })]), ctx, 0, 0, 600, 200, resolve)
    expect(texts).toEqual([])
    expect(counts.fill).toBeGreaterThan(0)
    expect(counts.stroke).toBeGreaterThan(0)
  })

  it('draws a shaped bullet', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx, texts } = canvas()
    const text = body([run('Item')])
    Object.assign(text.paragraphs[0], { bullet: true, bulletCharacter: '-' })
    const layout = layoutTextBody(text, 600, 200, createTextBodyMeasurer(ctx, resolve))
    expect(layout.lines[0].bullet).toBe('-')
    paintTextBody(text, ctx, 0, 0, 600, 200, resolve)
    expect(texts).toEqual([])
  })

  it('leaves warped text to the canvas, measured and drawn', async () => {
    const { shaper } = await loadShaper(carlito)
    const resolve = withAttachedShaper(plain, shaper), { ctx } = canvas()
    const measure = createTextBodyMeasurer(ctx, resolve)
    const warped = body([run('AVATAR')], { textWarp: { preset: 'textArchUp' } as DrawingTextBody['textWarp'] })
    const canvasWidth = measure.canvas!('AVATAR', run('AVATAR')).width
    expect(layoutTextBody(warped, 600, 200, measure).lines[0].segments[0].width).toBeCloseTo(canvasWidth, 5)
    // The same body without the warp is measured by the shaper.
    expect(layoutTextBody(body([run('AVATAR')]), 600, 200, measure).lines[0].segments[0].width).toBeCloseTo(AVATAR_EM * 32, 2)
  })

  it('shapes slide text through getPaintables, and reports nothing when all is well', async () => {
    const zip = await JSZip.loadAsync(await buildPptx([{ off: ['0', '0'], ext: ['9525000', '9525000'], paragraphs: [{ runs: [{ text: 'replace' }] }] }]))
    const path = 'ppt/slides/slide1.xml'
    zip.file(path, (await zip.file(path)!.async('string')).replace(/<p:txBody>[\s\S]*?<\/p:txBody>/, '<p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2400"><a:latin typeface="Calibri"/></a:rPr><a:t>Slide text</a:t></a:r></a:p></p:txBody>'))
    const doc = await parsePptx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    const registerFont = async () => {}
    const shaped = await getPaintables(doc, { registerFont, shaping: carlito })
    const unshaped = await getPaintables(doc, { registerFont })
    try {
      expect(shaped.shapingDiagnostics).toBeUndefined()
      const texts = (pages: typeof shaped) => {
        const { ctx, texts } = canvas(pages[0].spec.widthPx, pages[0].spec.heightPx)
        pages[0].paint(ctx)
        return texts
      }
      expect(texts(shaped)).toEqual([])
      expect(texts(unshaped)).toEqual(['Slide text'])
    } finally { shaped.dispose(); unshaped.dispose() }
  })
  /** What reaches `fillText` when page or sheet 0 is painted with and without shaping. */
  async function drawn(doc: Parameters<typeof getPaintables>[0]): Promise<{ shaped: string[]; unshaped: string[] }> {
    const registerFont = async () => {}
    const withShaping = await getPaintables(doc, { registerFont, shaping: carlito }), without = await getPaintables(doc, { registerFont })
    try {
      const texts = (pages: typeof withShaping) => {
        const { ctx, texts } = canvas(pages[0].spec.widthPx, pages[0].spec.heightPx)
        pages[0].paint(ctx)
        return texts
      }
      return { shaped: texts(withShaping), unshaped: texts(without) }
    } finally { withShaping.dispose(); without.dispose() }
  }

  it('shapes a Word text box', async () => {
    const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'replace' }] }]))
    const path = 'word/document.xml'
    const box = '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="2743200" cy="914400"/><wp:docPr id="1" name="Text Box 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="48"/></w:rPr><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
    zip.file(path, (await zip.file(path)!.async('string')).replace(/<w:p>[\s\S]*?<\/w:p>/, box))
    const { shaped, unshaped } = await drawn(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))))
    expect(unshaped).toEqual(['Boxed'])
    expect(shaped).toEqual([])
  })

  it("keeps a Word run's own settings in a text box, under the document's OpenType setting", async () => {
    const inkWidth = async (rPr: string, text = 'AVATAR', openType?: '0') => {
      const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'replace' }] }]))
      const path = 'word/document.xml'
      const box = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="2743200" cy="914400"/><wp:docPr id="1" name="Text Box 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>${rPr}<w:sz w:val="48"/></w:rPr><w:t>${text}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
      zip.file(path, (await zip.file(path)!.async('string')).replace(/<w:p>[\s\S]*?<\/w:p>/, box))
      if (openType) {
        const rels = 'word/_rels/document.xml.rels', W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
        const existing = await zip.file(rels)?.async('string') ?? '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
        zip.file(rels, existing.replace('</Relationships>', '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>'))
        zip.file('word/settings.xml', `<w:settings ${W}><w:compat><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="${openType}"/></w:compat></w:settings>`)
      }
      const pages = await getPaintables(await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))), { registerFont: async () => {}, shaping: carlito })
      try {
        const { ctx, texts, ink } = canvas(pages[0].spec.widthPx, pages[0].spec.heightPx)
        // The page's white ground is not ink: paint the text on a clear canvas.
        const fillRect = ctx.fillRect.bind(ctx)
        ctx.fillRect = () => {}
        pages[0].paint(ctx)
        ctx.fillRect = fillRect
        expect(texts).toEqual([])
        const { left, right } = ink()
        return right - left
      } finally { pages.dispose() }
    }
    const unkerned = await inkWidth(''), kerned = await inkWidth('<w:kern w:val="2"/>')
    expect(kerned).toBeLessThan(unkerned - 2)
    // Ligatures the run asks for are set, unless the document turns OpenType features off; kerning predates them.
    const ligatures = '<w14:ligatures xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:val="standard"/>'
    const plainWidth = await inkWidth('', 'office affix'), joined = await inkWidth(ligatures, 'office affix'), turnedOff = await inkWidth(ligatures, 'office affix', '0')
    expect(joined).not.toBe(plainWidth)
    expect(turnedOff).toBe(plainWidth)
    expect(await inkWidth('<w:kern w:val="2"/>', 'AVATAR', '0')).toBe(kerned)
  })

  it('shapes a shape on a sheet, and leaves the cells to the canvas', async () => {
    const zip = await JSZip.loadAsync(await buildXlsx([{ name: 'One', rows: [{ r: 1, cells: [{ ref: 'A1', v: 'Cell', t: 'str' }] }] }]))
    const sheet = 'xl/worksheets/sheet1.xml'
    zip.file(sheet, (await zip.file(sheet)!.async('string')).replace('</worksheet>', '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdDrawing"/></worksheet>'))
    zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDrawing" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>')
    zip.file('xl/drawings/drawing1.xml', '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="1905000" y="952500"/><xdr:ext cx="2857500" cy="952500"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Calibri"/></a:rPr><a:t>On the sheet</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>')
    const { shaped, unshaped } = await drawn(await parseXlsx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))))
    expect(unshaped).toContain('On the sheet')
    expect(unshaped).toContain('Cell')
    expect(shaped).not.toContain('On the sheet')
    expect(shaped).toContain('Cell')
  })
})
