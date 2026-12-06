// @vitest-environment node
/**
 * An equation whose linear text is empty can still have visible geometry (an empty m:borderBox draws four rules).
 * With `officeMath` it is drawn; refused, or with no font, its page says so. Flag off it stays as stage 0 left it:
 * nothing shown, no run, no diagnostic.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it, vi } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type PageLayout } from '../src/docx/layout'
import { docHasMath } from '../src/docx/math-blocks'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'
import { getPaintables } from '../src/render/paint'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
/** An empty bordered box: no linear text, four visible rules. */
const BOX = '<m:oMath><m:borderBox><m:e/></m:borderBox></m:oMath>'
/** Also no linear text, but an element the package does not know: it refuses the equation. */
const REFUSED = '<m:oMath><m:borderBox><m:e/></m:borderBox><m:notAnElement/></m:oMath>'

async function load(body: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const readFont = async () => fontBytes()
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const mathSegs = (pages: PageLayout[]) => pages.flatMap(page => page.lines.flatMap(line => line.segs)).filter(seg => seg.math)
/** Lines without their per-layout identity token, to compare two layouts. */
const shape = (pages: PageLayout[]) => pages.map(page => ({ ...page, lines: page.lines.map(({ paragraph: _token, ...line }) => line) }))
let font: MathFont
beforeAll(async () => { font = await loadMathFont(readFont) })

describe('an equation with visible geometry and empty linear text', () => {
  it('flag off: no run, no diagnostic, and the page lays out as if it were absent', async () => {
    const doc = await load(`<w:p>${wr('Boxed ')}${BOX}</w:p>`)
    const p = doc.sections[0].blocks![0]
    expect(p.kind === 'p' && p.paragraph.runs.map(run => run.text)).toEqual(['Boxed '])
    expect(p.kind === 'p' && (p.paragraph.diagnostics ?? []).filter(d => d.kind === 'unsupported-math')).toEqual([])
    const without = await load(`<w:p>${wr('Boxed ')}</w:p>`)
    const m = measure()
    expect(shape(layoutDocx(doc, m))).toEqual(shape(layoutDocx(without, m)))
  })

  it('counts as an equation, so the font is fetched for it', async () => {
    const doc = await load(`<w:p>${wr('Boxed ')}${BOX}</w:p>`)
    expect(docHasMath(doc)).toBe(true)
    const spy = vi.fn(readFont)
    ;(await getPaintables(doc, { officeMath: true, mathFont: spy })).dispose()
    expect(spy).toHaveBeenCalledTimes(1)
  })

  it('inline, with the math drawn: a segment as wide as its box, painted, recording no text', async () => {
    const doc = await load(`<w:p>${wr('Boxed ')}${BOX}</w:p>`)
    const pages = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })
    const [seg] = mathSegs(pages)
    expect(seg).toBeDefined()
    expect(seg.text).toBe('')
    expect(seg.widthPx).toBeGreaterThan(0)
    expect(pages[0].diagnostics).toBeUndefined()
    const draws: string[] = []
    const base = createCanvas(816, 1056).getContext('2d') as unknown as CanvasRenderingContext2D
    const ctx = new Proxy(base as unknown as object, {
      get(target, prop) {
        const value = (target as Record<string | symbol, unknown>)[prop]
        if (typeof value !== 'function') return value
        return (...args: unknown[]) => { draws.push(String(prop)); return (value as (...a: unknown[]) => unknown).apply(target, args) }
      },
      set(target, prop, value) { (target as Record<string | symbol, unknown>)[prop] = value; return true },
    }) as unknown as CanvasRenderingContext2D
    renderPages(pages, ctx)
    expect(draws.filter(name => name === 'fill' || name === 'fillRect' || name === 'stroke').length).toBeGreaterThan(1)
  })

  it('display, with the math drawn: its own line holding the box', async () => {
    const doc = await load(`<w:p><m:oMathPara>${BOX}</m:oMathPara></w:p>`)
    const pages = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })
    const [seg] = mathSegs(pages)
    expect(seg).toBeDefined()
    expect(seg.math!.width).toBeGreaterThan(0)
    expect(pages[0].diagnostics).toBeUndefined()
  })

  it('refused by the package: its page reports math-linear-fallback', async () => {
    const doc = await load(`<w:p>${wr('Boxed ')}${REFUSED}</w:p>`)
    const p = doc.sections[0].blocks![0]
    expect(p.kind === 'p' && p.paragraph.runs.map(run => run.text)).toEqual(['Boxed '])
    const pages = await getPaintables(doc, { officeMath: true, mathFont: readFont })
    expect(pages.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-linear-fallback', message: expect.any(String) }])
    pages.dispose()
  })

  it('the math font unavailable: its page reports math-linear-fallback', async () => {
    const doc = await load(`<w:p>${wr('Boxed ')}${BOX}</w:p>`)
    const pages = await getPaintables(doc, { officeMath: true, mathFont: async () => { throw new Error('offline') } })
    expect(pages.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-linear-fallback', message: expect.stringContaining('offline') }])
    pages.dispose()
  })
})
