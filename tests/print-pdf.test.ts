// @vitest-environment node
import { inflateSync } from 'node:zlib'
import { describe, expect, it } from 'vitest'
import { PdfWriter, PX_TO_PT, rgbOf, zlibDeflate } from '../src/print/pdf'

const latin1 = (bytes: Uint8Array) => Buffer.from(bytes).toString('latin1')
async function build(sizes: Array<[number, number]>, title?: string) {
  const writer = new PdfWriter(title)
  const pixels: Uint8Array[] = []
  for (const [w, h] of sizes) {
    const rgba = new Uint8Array(w * h * 4)
    for (let i = 0; i < w * h; i++) { rgba[i * 4] = i & 255; rgba[i * 4 + 1] = 7; rgba[i * 4 + 2] = (i >> 8) & 255; rgba[i * 4 + 3] = 255 }
    pixels.push(rgbOf(rgba))
    writer.addPage({ widthPt: w * PX_TO_PT, heightPt: h * PX_TO_PT, width: w, height: h, flate: await zlibDeflate(pixels.at(-1)!) })
  }
  const blob = writer.finish()
  return { bytes: new Uint8Array(await blob.arrayBuffer()), type: blob.type, pixels }
}

describe('the print PDF', () => {
  it('drops alpha and keeps the colours in order', () => {
    expect([...rgbOf(new Uint8Array([1, 2, 3, 255, 4, 5, 6, 0]))]).toEqual([1, 2, 3, 4, 5, 6])
  })
  it('writes one page per image, each at its own size', async () => {
    const { bytes, type } = await build([[40, 60], [60, 40], [40, 60]])
    const text = latin1(bytes)
    expect(type).toBe('application/pdf')
    expect(text.startsWith('%PDF-1.4\n')).toBe(true)
    expect(text.trimEnd().endsWith('%%EOF')).toBe(true)
    expect([...text.matchAll(/\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/g)].map(m => [Number(m[1]), Number(m[2])])).toEqual([[30, 45], [45, 30], [30, 45]])
    expect(text).toMatch(/\/Type \/Pages \/Count 3 \/Kids \[(\d+ 0 R ?){3}\]/)
  })
  it('has a cross-reference table whose every offset lands on its object', async () => {
    const { bytes } = await build([[8, 8], [16, 4]], 'Report')
    const text = latin1(bytes)
    const start = Number(/startxref\n(\d+)\n%%EOF/.exec(text)![1])
    expect(text.slice(start, start + 5)).toBe('xref\n')
    const rows = text.slice(start).split('\n').filter(line => /^\d{10} \d{5} n $/.test(line))
    // Catalog, page tree, three objects per page, and the document information.
    expect(rows).toHaveLength(2 + 2 * 3 + 1)
    rows.forEach((row, index) => expect(text.slice(Number(row.slice(0, 10))).startsWith(`${index + 1} 0 obj\n`)).toBe(true))
    expect(text).toMatch(new RegExp(`/Size ${rows.length + 1} /Root 1 0 R /Info \\d+ 0 R`))
  })
  it('stores each image as a stream that inflates back to its RGB pixels', async () => {
    const { bytes, pixels } = await build([[9, 5], [3, 11]])
    const text = latin1(bytes)
    const streams = [...text.matchAll(/\/Subtype \/Image \/Width (\d+) \/Height (\d+) \/ColorSpace \/DeviceRGB \/BitsPerComponent 8 \/Filter \/FlateDecode \/Length (\d+) >>\nstream\n/g)]
    expect(streams.map(m => [Number(m[1]), Number(m[2])])).toEqual([[9, 5], [3, 11]])
    streams.forEach((m, index) => {
      const from = m.index + m[0].length, length = Number(m[3])
      expect(text.slice(from + length, from + length + 11)).toBe('\nendstream\n')
      expect(new Uint8Array(inflateSync(bytes.subarray(from, from + length)))).toEqual(pixels[index])
    })
  })
  it('writes the title as a Unicode text string and refuses a page with no size', async () => {
    const { bytes } = await build([[2, 2]], '報告 A')
    expect(latin1(bytes)).toContain('/Title <FEFF5831544A00200041>')
    const writer = new PdfWriter()
    expect(() => writer.addPage({ widthPt: 0, heightPt: 10, width: 1, height: 1, flate: new Uint8Array(1) })).toThrow(RangeError)
    expect(() => writer.addPage({ widthPt: 10, heightPt: NaN, width: 1, height: 1, flate: new Uint8Array(1) })).toThrow(RangeError)
    // A size that would be written as 0, and an image with no whole pixel size.
    expect(() => writer.addPage({ widthPt: 0.0004, heightPt: 10, width: 1, height: 1, flate: new Uint8Array(1) })).toThrow(RangeError)
    expect(() => writer.addPage({ widthPt: 10, heightPt: 10, width: 1.5, height: 1, flate: new Uint8Array(1) })).toThrow(RangeError)
    expect(writer.pages).toBe(0)
  })
})
