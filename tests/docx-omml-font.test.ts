import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it, vi } from 'vitest'
import { stixTwoMathUrl } from '@officeview/omml/stix-two-math'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { docHasMath } from '../src/docx/math-blocks'
import { loadMathFont } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'
import { getPaintables, mathLayoutOptions } from '../src/render/paint'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`

async function load(body: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const withEquation = () => load(`<w:p>${wr('Area ')}<m:oMath>${mr('x+1')}</m:oMath>${wr(' m')}</w:p>`)
const withoutEquation = () => load(`<w:p>${wr('Plain text')}</w:p>`)
// vitest serves import.meta.url over http, so the bundled file is read from the package directory.
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)

describe('the lazily loaded math font', () => {
  it('officeMath unset never reads the font', async () => {
    const spy = vi.fn(async () => fontBytes())
    await getPaintables(await withEquation(), { mathFont: spy })
    expect(spy).not.toHaveBeenCalled()
  })

  it('officeMath on a document with no equation never reads the font', async () => {
    const spy = vi.fn(async () => fontBytes())
    await getPaintables(await withoutEquation(), { officeMath: true, mathFont: spy })
    expect(spy).not.toHaveBeenCalled()
  })

  it('officeMath on a document with an equation reads the font once across two calls', async () => {
    const spy = vi.fn(async () => fontBytes())
    const doc = await withEquation()
    await getPaintables(doc, { officeMath: true, mathFont: spy })
    await getPaintables(doc, { officeMath: true, mathFont: spy })
    expect(spy).toHaveBeenCalledTimes(1)
  })

  it('a rejected load is not cached: the next document retries', async () => {
    let calls = 0
    const read = async () => { calls++; if (calls === 1) throw new Error('offline'); return fontBytes() }
    await expect(loadMathFont(read)).rejects.toThrow('offline')
    const font = await loadMathFont(read)
    expect(calls).toBe(2)
    expect(await loadMathFont(read)).toBe(font)
  })

  it('bytes that are not a font reject, and are not cached', async () => {
    let calls = 0
    const read = async () => { calls++; return new Uint8Array(16) }
    await expect(loadMathFont(read)).rejects.toThrow()
    await expect(loadMathFont(read)).rejects.toThrow()
    expect(calls).toBe(2)
  })

  it('the bundled font URL names STIX Two Math, and the default reader fetches it and loads it', async () => {
    expect(stixTwoMathUrl().href).toMatch(/STIXTwoMath-Regular\.otf$/)
    const requested: string[] = []
    vi.stubGlobal('fetch', async (url: unknown) => { requested.push(String(url)); return new Response(fontBytes()) })
    try {
      const font = await loadMathFont()
      expect(requested.map(url => url.replace(/^.*\//, ''))).toEqual(['STIXTwoMath-Regular.otf'])
      expect(await loadMathFont()).toBe(font)
      expect(requested.length).toBe(1)
    } finally { vi.unstubAllGlobals() }
  })

  it('docHasMath finds an equation in the body and none in plain text', async () => {
    expect(docHasMath(await withEquation())).toBe(true)
    expect(docHasMath(await withoutEquation())).toBe(false)
  })

  it('docHasMath finds an equation in a table cell, a header, a footer and a footnote', async () => {
    const base = await withoutEquation()
    const eq = (await withEquation()).sections[0].blocks.flatMap(b => (b.kind === 'p' ? [b.paragraph] : []))[0]
    const section = base.sections[0]
    expect(docHasMath({ ...base, sections: [{ ...section, headerBlocks: [{ kind: 'p', paragraph: eq }] }] })).toBe(true)
    expect(docHasMath({ ...base, sections: [{ ...section, footerBlocks: [{ kind: 'p', paragraph: eq }] }] })).toBe(true)
    expect(docHasMath({ ...base, sections: [{ ...section, blocks: [{ kind: 'table', table: { gridColsTwips: [1000], rows: [{ cells: [{ paragraphs: [eq], gridSpan: 1 }] }], cellMargins: { topTwips: 0, rightTwips: 0, bottomTwips: 0, leftTwips: 0 } } as never }] }] })).toBe(true)
    expect(docHasMath({ ...base, footnotes: [{ id: 1, paragraphs: [eq], blocks: [{ kind: 'p', paragraph: eq }] }] })).toBe(true)
  })
})

describe('a font that cannot load', () => {
  it('lays out the stage 0 linear text and marks the page', async () => {
    const doc = await withEquation()
    const normal = layoutDocx(doc, measure())
    const unavailable = layoutDocx(doc, measure(), { mathUnavailable: 'offline' })
    expect(unavailable[0].diagnostics).toEqual(['math-linear-fallback'])
    expect(unavailable[0].lines.map(l => l.segs.map(s => s.text))).toEqual(normal[0].lines.map(l => l.segs.map(s => s.text)))
    expect(normal[0].diagnostics).toBeUndefined()
  })

  it('a document without equations gains no diagnostic', async () => {
    const pages = layoutDocx(await withoutEquation(), measure(), { mathUnavailable: 'offline' })
    expect(pages[0].diagnostics).toBeUndefined()
  })

  it('through getPaintables: the failed load still paints the linear text', async () => {
    const paintables = await getPaintables(await withEquation(), { officeMath: true, mathFont: () => Promise.reject(new Error('offline')) })
    expect(paintables.length).toBe(1)
    const ctx = createCanvas(816, 1056).getContext('2d') as unknown as CanvasRenderingContext2D
    expect(() => paintables[0].paint(ctx)).not.toThrow()
  })
})

describe('the paint path turns a failed font load into the page diagnostic', () => {
  it('a rejected read becomes mathUnavailable with its reason, and layout marks the page', async () => {
    const doc = await withEquation()
    const options = await mathLayoutOptions(doc, { officeMath: true, mathFont: () => Promise.reject(new Error('offline')) })
    expect(options).toEqual({ mathUnavailable: 'offline' })
    expect(layoutDocx(doc, measure(), options)[0].diagnostics).toEqual(['math-linear-fallback'])
  })

  it('bytes that are not a font also become mathUnavailable', async () => {
    const options = await mathLayoutOptions(await withEquation(), { officeMath: true, mathFont: async () => new Uint8Array(16) })
    expect(options?.mathUnavailable).toMatch(/refused/)
    expect(options?.math).toBeUndefined()
  })

  it('a loaded font gives the math context with the document settings, and no diagnostic', async () => {
    const doc = await withEquation()
    const read = async () => fontBytes()
    const options = await mathLayoutOptions(doc, { officeMath: true, mathFont: read })
    expect(options?.mathUnavailable).toBeUndefined()
    expect(options?.math?.font).toBeTruthy()
    expect(options?.math?.settings.mathFont).toBe('Cambria Math')
    expect(layoutDocx(doc, measure(), options)[0].diagnostics).toBeUndefined()
  })

  it('the flag off, or no equation, gives no options', async () => {
    expect(await mathLayoutOptions(await withEquation(), { mathFont: () => Promise.reject(new Error('x')) })).toBeUndefined()
    expect(await mathLayoutOptions(await withoutEquation(), { officeMath: true, mathFont: () => Promise.reject(new Error('x')) })).toBeUndefined()
  })
})
