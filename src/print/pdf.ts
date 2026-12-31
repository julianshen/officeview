/**
 * A minimal PDF writer for printing: every page is one opaque RGB image that
 * fills its page box. Print goes through a PDF so the page sizes travel with
 * the job: nothing depends on the host page's CSS, on `@page` support, or on
 * how a browser rounds an image against the paper.
 */

/** One page: its box in points (1/72 in) and the image that fills it. */
export interface PdfImagePage {
  widthPt: number
  heightPt: number
  /** Image size in pixels. */
  width: number
  height: number
  /** zlib-wrapped deflate of `width × height` RGB triples, row by row. */
  flate: Uint8Array
}

/** CSS pixels (96 per inch) to PDF points. */
export const PX_TO_PT = 0.75

/** RGBA pixels as RGB triples. The pages are painted on white, so alpha is dropped. */
export function rgbOf(rgba: Uint8ClampedArray | Uint8Array): Uint8Array {
  const n = rgba.length >> 2, out = new Uint8Array(n * 3)
  for (let i = 0, j = 0; i < n; i++, j += 3) {
    const k = i << 2
    out[j] = rgba[k]!; out[j + 1] = rgba[k + 1]!; out[j + 2] = rgba[k + 2]!
  }
  return out
}

/** zlib (RFC 1950) deflate, as PDF's FlateDecode reads it. */
export async function zlibDeflate(bytes: Uint8Array): Promise<Uint8Array> {
  if (typeof CompressionStream === 'function') {
    const stream = new CompressionStream('deflate'), writer = stream.writable.getWriter(), reader = stream.readable.getReader()
    // Written and read together: the stream holds little, and a write waits for its reader.
    const written = writer.write(bytes as Uint8Array<ArrayBuffer>).then(() => writer.close())
    // Awaited below; a failed read must not leave this one unhandled.
    written.catch(() => {})
    const chunks: Uint8Array[] = []
    let size = 0
    for (;;) {
      const { done, value } = await reader.read()
      if (done) break
      chunks.push(value); size += value.length
    }
    await written
    const out = new Uint8Array(size)
    let at = 0
    for (const chunk of chunks) { out.set(chunk, at); at += chunk.length }
    return out
  }
  const { deflate } = await import('pako')
  return deflate(bytes)
}

const num = (v: number) => String(Math.round(v * 1000) / 1000)
const ascii = (s: string) => Uint8Array.from(s, c => c.charCodeAt(0) & 0xff)
/** A PDF text string: UTF-16BE with a byte order mark, written as hex. */
function textString(s: string): string {
  let hex = 'FEFF'
  for (let i = 0; i < s.length; i++) hex += s.charCodeAt(i).toString(16).padStart(4, '0').toUpperCase()
  return `<${hex}>`
}

/** Writes pages as they come, so only one page's image is held beside the parts already written. */
export class PdfWriter {
  private parts: Uint8Array[] = []
  private size = 0
  /** Byte offset of each object, by object number (1-based). Objects 1 and 2 are the catalog and the page tree. */
  private offsets: number[] = [0, 0]
  private kids: number[] = []
  constructor(private readonly title = '') { this.put(ascii('%PDF-1.4\n%\xE2\xE3\xCF\xD3\n')) }
  /** Bytes written so far. */
  get bytes(): number { return this.size }
  get pages(): number { return this.kids.length }
  private put(bytes: Uint8Array): void { this.parts.push(bytes); this.size += bytes.length }
  private object(body: string, stream?: Uint8Array): number {
    this.offsets.push(this.size)
    const id = this.offsets.length
    this.put(ascii(`${id} 0 obj\n${body}\n`))
    if (stream) { this.put(ascii('stream\n')); this.put(stream); this.put(ascii('\nendstream\n')) }
    this.put(ascii('endobj\n'))
    return id
  }
  addPage(page: PdfImagePage): void {
    const { widthPt: w, heightPt: h } = page
    // Sizes are written to a thousandth of a point: one that rounds to zero is no page.
    if (!(Number.isFinite(w) && Number.isFinite(h) && Math.round(w * 1000) > 0 && Math.round(h * 1000) > 0)) throw new RangeError('PDF page size must be finite and positive')
    if (!(Number.isSafeInteger(page.width) && Number.isSafeInteger(page.height) && page.width > 0 && page.height > 0)) throw new RangeError('PDF image size must be a positive whole number of pixels')
    const image = this.object(`<< /Type /XObject /Subtype /Image /Width ${page.width} /Height ${page.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /Length ${page.flate.length} >>`, page.flate)
    const content = ascii(`q ${num(w)} 0 0 ${num(h)} 0 0 cm /Im0 Do Q`)
    const contents = this.object(`<< /Length ${content.length} >>`, content)
    this.kids.push(this.object(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${num(w)} ${num(h)}] /Resources << /XObject << /Im0 ${image} 0 R >> >> /Contents ${contents} 0 R >>`))
  }
  finish(): Blob {
    const info = this.title ? this.object(`<< /Title ${textString(this.title)} >>`) : 0
    const fixed = (id: number, body: string) => { this.offsets[id - 1] = this.size; this.put(ascii(`${id} 0 obj\n${body}\nendobj\n`)) }
    fixed(1, '<< /Type /Catalog /Pages 2 0 R >>')
    fixed(2, `<< /Type /Pages /Count ${this.kids.length} /Kids [${this.kids.map(k => `${k} 0 R`).join(' ')}] >>`)
    const xref = this.size, count = this.offsets.length + 1
    let table = `xref\n0 ${count}\n0000000000 65535 f \n`
    for (const offset of this.offsets) table += `${String(offset).padStart(10, '0')} 00000 n \n`
    this.put(ascii(`${table}trailer\n<< /Size ${count} /Root 1 0 R${info ? ` /Info ${info} 0 R` : ''} >>\nstartxref\n${xref}\n%%EOF\n`))
    const blob = new Blob(this.parts as Uint8Array<ArrayBuffer>[], { type: 'application/pdf' })
    this.parts = []
    return blob
  }
}
