// @vitest-environment node
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { createCanvas } from 'canvas'
import { loadShaper } from '../src/core/shaping'
import type { ShapeStyle } from '../src/core/shaping'

const font = (file: string) => new Uint8Array(readFileSync(new URL(`../fontpack/${file}`, import.meta.url)))
const carlito = [
  { family: 'Carlito', data: font('Carlito-Regular.ttf') },
  { family: 'Carlito', bold: true, data: font('Carlito-Bold.ttf') },
]
const style = (extra: Partial<ShapeStyle> = {}): ShapeStyle => ({ fontFamily: 'Carlito', fontSizePt: 12, bold: false, italic: false, ...extra })

describe('HarfBuzz shaper', () => {
  it('shapes with the fonts it is given and leaves other families to the canvas', async () => {
    const { shaper, diagnostics } = await loadShaper({ fonts: carlito, aliases: { Calibri: 'Carlito' } })
    expect(diagnostics).toEqual([])
    expect(shaper).toBeDefined()
    expect(shaper!.covers(style())).toBe(true)
    expect(shaper!.covers(style({ fontFamily: 'calibri' }))).toBe(true)
    expect(shaper!.covers(style({ fontFamily: 'Arial' }))).toBe(false)
    expect(shaper!.shape('Hello', style({ fontFamily: 'Arial' }))).toBeUndefined()
    const shaped = shaper!.shape('Hello', style())!
    // Carlito's advances for these glyphs total 4315 units of its 2048 per em; 12 pt is 16 px.
    expect(shaped.width).toBeCloseTo(4315 / 2048 * 16, 3)
  })

  it('scales with size and applies OpenType settings', async () => {
    const { shaper } = await loadShaper({ fonts: carlito })
    const word = 'AVATAR office'
    const kerned = shaper!.shape(word, style())!.width
    const plain = shaper!.shape(word, style({ simpleFeatures: 'kern=0,liga=0,clig=0' }))!.width
    expect(plain).toBeGreaterThan(kerned)
    expect(shaper!.shape(word, style({ fontSizePt: 24 }))!.width).toBeCloseTo(kerned * 2, 6)
    // Word's kerning and ligature settings do not reach other scripts: a run with none of the simple ones is unchanged.
    expect(shaper!.shape('12 34', style({ simpleFeatures: 'kern=0' }))!.width).toBeCloseTo(shaper!.shape('12 34', style({ features: 'kern=0' }))!.width, 6)
  })

  it('refuses text a font lacks, so the canvas draws it', async () => {
    const { shaper } = await loadShaper({ fonts: carlito })
    expect(shaper!.shape('漢字', style())).toBeUndefined()
    expect(shaper!.shape('a\u200db', style())).toBeDefined()
  })

  it('uses a fallback family for characters the font lacks', async () => {
    const { shaper } = await loadShaper({ fonts: [...carlito, { family: 'Liberation Sans', data: font('LiberationSans-Regular.ttf') }], fallback: ['Liberation Sans'] })
    // U+02C9 MODIFIER LETTER MACRON: in Liberation Sans, not in Carlito.
    const alone = await loadShaper({ fonts: carlito })
    expect(alone.shaper!.shape('a\u02c9b', style())).toBeUndefined()
    expect(shaper!.shape('a\u02c9b', style())!.width).toBeGreaterThan(shaper!.shape('ab', style())!.width)
  })

  it('places right-to-left text in visual order with the same advance', async () => {
    const { shaper } = await loadShaper({ fonts: [{ family: 'Liberation Sans', data: font('LiberationSans-Regular.ttf') }] })
    const sans = style({ fontFamily: 'Liberation Sans' })
    const hebrew = 'שלום'
    const ltr = shaper!.shape(`ab ${hebrew}`, sans, 'ltr')!
    const rtl = shaper!.shape(`ab ${hebrew}`, sans, 'rtl')!
    expect(rtl.width).toBeCloseTo(ltr.width, 6)
    const xs = (shaped: unknown) => (shaped as { parts: Array<{ xs: number[]; ids: number[] }> }).parts
    // Left-to-right base: the Latin run is leftmost. Right-to-left base: it is rightmost, after the Hebrew word.
    expect(xs(ltr)[0].ids.length).toBe(3)
    expect(xs(rtl)[xs(rtl).length - 1].ids.length).toBe(2)
    // Inside the Hebrew run the glyphs run left to right on the page: the word's last letter (final mem) is first.
    const finalMem = xs(shaper!.shape('ם', sans)!)[0].ids[0]
    expect(xs(ltr)[1].ids[0]).toBe(finalMem)
  })

  it('reports font metrics and synthesises a missing variant', async () => {
    const { shaper } = await loadShaper({ fonts: carlito })
    const box = shaper!.fontBox(style({ fontSizePt: 72 }))!
    // Carlito hhea: ascender 1950, descender -550, no line gap (2048 upm); 72 pt = 96 px.
    expect(box.ascent).toBeCloseTo(1950 / 2048 * 96, 3)
    expect(box.descent).toBeCloseTo(550 / 2048 * 96, 3)
    expect(box.gap).toBe(0)
    expect(shaper!.covers(style({ italic: true }))).toBe(true)
    const ink = shaper!.inkBox(shaper!.shape('Mg', style({ fontSizePt: 72 }))!)
    expect(ink.ascent).toBeGreaterThan(40)
    expect(ink.descent).toBeGreaterThan(5)
  })

  it('draws glyph outlines where the text was measured', async () => {
    const { shaper } = await loadShaper({ fonts: carlito })
    const canvas = createCanvas(200, 60), ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, 200, 60)
    ctx.fillStyle = '#000'
    const shaped = shaper!.shape('Hi', style({ fontSizePt: 30 }))!
    shaper!.paint(ctx, shaped, 10, 45)
    const data = ctx.getImageData(0, 0, 200, 60).data
    let left = 200, right = 0, top = 60, bottom = 0
    for (let y = 0; y < 60; y++) for (let x = 0; x < 200; x++) if (data[(y * 200 + x) * 4] < 128) { left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y) }
    expect(left).toBeGreaterThanOrEqual(10)
    expect(right).toBeLessThanOrEqual(10 + Math.ceil(shaped.width))
    expect(right).toBeGreaterThan(10 + shaped.width / 2)
    expect(bottom).toBeLessThanOrEqual(46)
    expect(top).toBeLessThan(25)
  })

  it("puts the host's fonts and aliases before a font the document embeds", async () => {
    // The document embeds a font it calls Calibri (Liberation Sans here, so the two are told apart by width).
    const embedded = [{ family: 'Calibri', variant: 'regular' as const, bytes: font('LiberationSans-Regular.ttf') }]
    const calibri = style({ fontFamily: 'Calibri' })
    const widthOf = async (options: Parameters<typeof loadShaper>[0]) => (await loadShaper(options, embedded)).shaper!.shape('Hello', calibri)?.width
    const carlitoWidth = 4315 / 2048 * 16
    const embeddedWidth = (await widthOf({}))!
    expect(embeddedWidth).not.toBeCloseTo(carlitoWidth, 1)
    // An alias the host asked for is not overridden by the document.
    expect(await widthOf({ fonts: carlito, aliases: { Calibri: 'Carlito' } })).toBeCloseTo(carlitoWidth, 3)
    // Nor is a font the host gave under the same name.
    expect(await widthOf({ fonts: [{ family: 'Calibri', data: font('Carlito-Regular.ttf') }] })).toBeCloseTo(carlitoWidth, 3)
    // An alias to a family with no font falls back to the embedded one.
    expect(await widthOf({ aliases: { Calibri: 'Missing' } })).toBeCloseTo(embeddedWidth, 6)
    // `embedded: false` keeps the document's fonts out altogether.
    expect(await widthOf({ embedded: false })).toBeUndefined()
  })

  it('refuses a file that is not a font', async () => {
    const { shaper, diagnostics } = await loadShaper({ fonts: [{ family: 'Bad', data: new TextEncoder().encode('<html>') }] })
    expect(diagnostics).toEqual([{ kind: 'shaping-font-refused', family: 'Bad', message: 'not a TrueType or OpenType font' }])
    expect(shaper!.covers({ fontFamily: 'Bad', bold: false, italic: false })).toBe(false)
  })

  it('refuses a font file cut short, and still takes a good one for the same family', async () => {
    const { shaper, diagnostics } = await loadShaper({ fonts: [
      { family: 'Carlito', data: new Uint8Array([0, 1, 0, 0]) },
      { family: 'Carlito', data: font('Carlito-Regular.ttf').slice(0, 4000) },
      ...carlito,
    ] })
    expect(diagnostics).toEqual([
      { kind: 'shaping-font-refused', family: 'Carlito', message: 'font file is incomplete' },
      { kind: 'shaping-font-refused', family: 'Carlito', message: 'font file is incomplete' },
    ])
    expect(shaper!.shape('Hello', style())).toBeDefined()
  })

  it('leaves a font with SVG colour glyphs to the canvas', async () => {
    // Carlito with one directory entry renamed to `SVG `: the table HarfBuzz cannot draw as outlines.
    const bytes = font('Carlito-Regular.ttf').slice()
    const count = (bytes[4] << 8) | bytes[5]
    const tagAt = (i: number) => String.fromCharCode(...bytes.subarray(12 + i * 16, 16 + i * 16))
    const spare = Array.from({ length: count }, (_, i) => i).find(i => ['gasp', 'prep', 'fpgm', 'cvt '].includes(tagAt(i)))!
    bytes.set([0x53, 0x56, 0x47, 0x20], 12 + spare * 16)
    const { shaper, diagnostics } = await loadShaper({ fonts: [{ family: 'Carlito', data: bytes }] })
    expect(diagnostics).toEqual([])
    expect(shaper!.covers(style())).toBe(true)
    expect(shaper!.shape('Hello', style())).toBeUndefined()
  })
})
