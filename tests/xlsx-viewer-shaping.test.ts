// @vitest-environment node
// Stage 4, second half: the interactive sheet viewer lays out, paints and fits cell text with the viewer's shaper.
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import { loadShaper } from '../src/core/shaping'
import { attachedShaper } from '../src/core/shaping/attach'
import { cellFontString } from '../src/xlsx/cellFont'
import { renderSheetViewport, createCellLayoutHost } from '../src/xlsx/view/renderViewport'
import { buildSheetGeometry } from '../src/xlsx/view/viewport'
import { createFitMeasure } from '../src/xlsx/view/autoFit'
import { MainMemoryLedger, SHAPER_ENTRY_BYTES, SHAPER_GLYPH_BYTES, SHAPER_OUTLINE_BYTES, VIEWER_SHAPER_CACHE, viewerShaperBytes } from '../src/xlsx/view/mainLedger'
import { SharedMeasureContext } from '../src/components/xlsx/measureContext'
import { preparePrintUnits, prepareSheetAssets } from '../src/components/xlsx/sheetAssets'
import type { XlsxCellStyle, XlsxSheet } from '../src/xlsx/types'

const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
// "Wide" exists only in the shaper (Liberation Mono's advances), so the canvas falls back to a face of another width.
const wide = { fonts: [{ family: 'Wide', data: font('LiberationMono-Regular.ttf') }] }
const PX = 96 / 72
// Every Liberation Mono glyph advances 1229 of 2048 units.
const MONO_EM = 1229 / 2048
const TEXT = 'Shaped cell'

function sheetOf(style: Partial<XlsxCellStyle>, value: string | number = TEXT): XlsxSheet {
  return { name: 'S', sheetId: '1', rows: [{ index: 0, cells: [{ row: 0, col: 0, ref: 'A1', value, styleIndex: 0, style }] }], cols: [{ min: 1, max: 1, widthChars: 40 }], merges: [], mergeRanges: [] } as unknown as XlsxSheet
}
function surface(width = 600, height = 120) {
  const canvas = createCanvas(width, height), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
  const texts: string[] = [], counts = { fill: 0 }
  const fillText = ctx.fillText.bind(ctx), fill = ctx.fill.bind(ctx)
  ctx.fillText = (...args: Parameters<typeof fillText>) => { texts.push(args[0]); fillText(...args) }
  ctx.fill = ((...args: []) => { counts.fill++; fill(...args) }) as typeof ctx.fill
  return { ctx, texts, counts }
}
const viewport = { box: { x: 0, y: 0, width: 600, height: 120 }, zoom: 1, deviceScale: 1 } as never

describe('interactive sheet viewer shaping', () => {
  it('reports the fonts a shaper holds, and bounds its caches when asked', async () => {
    const data = font('LiberationMono-Regular.ttf')
    const lease = await loadShaper({ fonts: [{ family: 'Wide', data }] }, undefined, { entries: 2, glyphs: 64, outlines: 4 })
    expect(lease.shaper).toBeDefined()
    expect(lease.fontBytes).toBe(data.byteLength)
    expect(lease.faces).toBe(1)
    // A bounded shaper still sets every text; a cache miss shapes again.
    const style = { fontFamily: 'Wide', fontSizePt: 11, bold: false, italic: false }
    const widths = ['a', 'bb', 'ccc', 'a', 'bb'].map(text => lease.shaper!.shape(text, style)?.width)
    expect(widths).toEqual([1, 2, 3, 1, 2].map(n => expect.closeTo(n * MONO_EM * 11 * PX, 3)))
    lease.dispose()
  })

  it('counts cached text the fonts cannot set against the glyph bound', async () => {
    const lease = await loadShaper(wide, undefined, { entries: 100, glyphs: 300, outlines: 4 })
    const style = { fontFamily: 'Wide', fontSizePt: 11, bold: false, italic: false }
    const parts = () => (lease.shaper!.shape('a', style) as unknown as { parts: unknown }).parts
    const first = parts()
    expect(parts()).toBe(first)
    // Liberation Mono has no CJK: each of these is cached as a miss, holding its text and no glyph.
    for (const ch of ['\u4e00', '\u4e8c', '\u4e09', '\u56db']) expect(lease.shaper!.shape(ch.repeat(80), style)).toBeUndefined()
    // Together they pass the bound, so the oldest entry went.
    expect(parts()).not.toBe(first)
    lease.dispose()
  })

  it('releases a pool without the owners held back', () => {
    const ledger = new MainMemoryLedger()
    ledger.set('canvasText', 'shaper-1', 100)
    ledger.set('canvasText', 'measure', 10)
    ledger.releaseAll('canvasText', owner => owner.startsWith('shaper-'))
    expect(ledger.bytes).toBe(100)
    ledger.releaseAll('canvasText')
    expect(ledger.bytes).toBe(0)
  })

  it('charges a viewer shaper its fonts plus full caches', () => {
    expect(viewerShaperBytes(0, 0)).toBe(VIEWER_SHAPER_CACHE.entries * SHAPER_ENTRY_BYTES + VIEWER_SHAPER_CACHE.glyphs * SHAPER_GLYPH_BYTES)
    expect(viewerShaperBytes(1000, 2) - viewerShaperBytes(0, 0)).toBe(1000 + 2 * VIEWER_SHAPER_CACHE.outlines * SHAPER_OUTLINE_BYTES)
    // The fixed part stays well inside the smaller (mobile) main-thread budget of 32 MiB.
    expect(viewerShaperBytes(0, 4)).toBeLessThan(8 * 1024 * 1024)
  })

  it('paints a viewport tile\'s cell with the shaper, and with the canvas without one', async () => {
    const { shaper } = await loadShaper(wide)
    const sheet = sheetOf({ fontName: 'Wide', fontSizePt: 11 }), geometry = buildSheetGeometry(sheet)
    const shaped = surface()
    renderSheetViewport(sheet, shaped.ctx, geometry, viewport, undefined, { shaper })
    expect(shaped.texts).not.toContain(TEXT)
    expect(shaped.counts.fill).toBeGreaterThan(0)
    const plain = surface()
    renderSheetViewport(sheet, plain.ctx, geometry, viewport)
    expect(plain.texts).toContain(TEXT)
  })

  it('lays a record out with the shaper\'s width', async () => {
    const { shaper } = await loadShaper(wide)
    const { ctx } = surface()
    const sheet = sheetOf({ fontName: 'Wide', fontSizePt: 11 })
    const cell = sheet.rows[0].cells[0]
    const body = createCellLayoutHost(ctx, sheet, shaper).layoutBody(cell, 300, 20)
    const unshaped = createCellLayoutHost(ctx, sheet).layoutBody(cell, 300, 20)
    const expected = TEXT.length * MONO_EM * 11 * PX
    expect(body.text?.kind).toBe('plain')
    expect((body.text as { width: number }).width).toBeCloseTo(expected, 3)
    expect(Math.abs((unshaped.text as { width: number }).width - expected)).toBeGreaterThan(1)
  })

  it('measures records on the shared context with the shaper once it is set, and without it again when it is dropped', async () => {
    const { shaper } = await loadShaper(wide)
    const admission = { admit: () => true, release: () => {} }
    const measure = new SharedMeasureContext(() => admission as never)
    const sheet = sheetOf({ fontName: 'Wide', fontSizePt: 11 }), cell = sheet.rows[0].cells[0]
    const expected = TEXT.length * MONO_EM * 11 * PX
    const width = () => (measure.host(sheet).layoutBody(cell, 300, 20).text as { width: number }).width
    // The shared pair is made from the document's canvases.
    const scope = globalThis as { document?: unknown }, saved = scope.document
    scope.document = { createElement: () => createCanvas(1, 1), documentElement: null }
    try {
      expect(Math.abs(width() - expected)).toBeGreaterThan(1)
      measure.setShaper(shaper)
      expect(width()).toBeCloseTo(expected, 3)
      measure.setShaper(undefined)
      expect(Math.abs(width() - expected)).toBeGreaterThan(1)
    } finally { scope.document = saved }
  })

  it('fits a column to the shaper\'s width', async () => {
    const { shaper } = await loadShaper(wide)
    const fontString = cellFontString({ fontName: 'Wide' }, 11)
    const canvasOf = () => createCanvas(1, 1) as never
    const withShaper = createFitMeasure({ admit: () => true, shaper, createCanvas: canvasOf })
    const without = createFitMeasure({ admit: () => true, createCanvas: canvasOf })
    const expected = TEXT.length * MONO_EM * 11 * PX
    expect(withShaper.measure(fontString, TEXT)).toBeCloseTo(expected, 3)
    expect(Math.abs(without.measure(fontString, TEXT) - expected)).toBeGreaterThan(1)
  })

  it('carries a loaded shaper on the sheet lease\'s font resolver', async () => {
    const { shaper } = await loadShaper(wide)
    const doc = { sheets: [sheetOf({ fontName: 'Wide' })] }
    const lease = await prepareSheetAssets(doc as never, { shaper, registerFont: (() => undefined) as never })
    expect(attachedShaper(lease.assets.resolveFont)).toBe(shaper)
    lease.dispose()
    const bare = await prepareSheetAssets(doc as never, { registerFont: (() => undefined) as never })
    expect(attachedShaper(bare.assets.resolveFont)).toBeUndefined()
    bare.dispose()
  })

  it('paints the viewer\'s print pages with the shaper it passes on', async () => {
    const { shaper } = await loadShaper(wide)
    const doc = { sheets: [sheetOf({ fontName: 'Wide', fontSizePt: 11 })] }
    const register = (() => undefined) as never
    const shapedUnits = await preparePrintUnits(doc as never, { shaper, registerFont: register })
    const shaped = surface(800, 400)
    shapedUnits[0].paint(shaped.ctx)
    expect(shaped.texts).not.toContain(TEXT)
    shapedUnits.dispose?.()
    const plainUnits = await preparePrintUnits(doc as never, { registerFont: register })
    const plain = surface(800, 400)
    plainUnits[0].paint(plain.ctx)
    expect(plain.texts).toContain(TEXT)
    plainUnits.dispose?.()
  })
})
