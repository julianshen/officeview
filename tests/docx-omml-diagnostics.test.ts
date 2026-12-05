// @vitest-environment node
/**
 * Equation diagnostics with `officeMath`: a page whose equations fell back to linear text says so in the paint result,
 * and an equation drawn as math no longer carries stage 0's "shown as linear text" diagnostic. Flag off, both stay as
 * they were.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import type { DocxDocument, DocxParagraph } from '../src/docx/types'
import { getPaintables } from '../src/render/paint'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** A matrix one row past the package's limit: the parser refuses it, so it stays linear text even with the font. */
const HOSTILE = `<m:oMath><m:m>${`<m:mr><m:e>${mr('x')}</m:e></m:mr>`.repeat(101)}</m:m></m:oMath>`

async function load(body: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const readFont = async () => fontBytes()
const failingFont = async (): Promise<Uint8Array> => { throw new Error('offline') }
const paragraphs = (doc: DocxDocument): DocxParagraph[] => doc.sections[0].blocks!.flatMap(b => (b.kind === 'p' ? [b.paragraph] : []))
const stage0 = (p: DocxParagraph) => (p.diagnostics ?? []).filter(d => d.kind === 'unsupported-math' && d.feature === 'OMML')

describe('the fallback diagnostic reaches the paint result', () => {
  it('a font that cannot load: the page holding the equation reports math-linear-fallback', async () => {
    const doc = await load(`<w:p>${wr('Area ')}<m:oMath>${mr('x+1')}</m:oMath></w:p>`)
    const pages = await getPaintables(doc, { officeMath: true, mathFont: failingFont })
    expect(pages.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-linear-fallback', message: expect.stringContaining('offline') }])
    pages.dispose()
  })

  it('an equation the package refuses: its page reports math-linear-fallback', async () => {
    const doc = await load(`<w:p>${wr('M ')}${HOSTILE}</w:p>`)
    const pages = await getPaintables(doc, { officeMath: true, mathFont: readFont })
    expect(pages.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-linear-fallback', message: expect.any(String) }])
    pages.dispose()
  })

  it('equations drawn as math, or the flag off: no mathDiagnostics at all', async () => {
    const doc = await load(`<w:p>${wr('Area ')}<m:oMath>${mr('x+1')}</m:oMath></w:p>`)
    const on = await getPaintables(doc, { officeMath: true, mathFont: readFont })
    expect('mathDiagnostics' in on).toBe(false)
    on.dispose()
    const off = await getPaintables(doc, { mathFont: failingFont })
    expect('mathDiagnostics' in off).toBe(false)
    off.dispose()
  })
})

describe('stage 0\'s "shown as linear text" diagnostic', () => {
  it('is gone from a paragraph whose equations are drawn as math, and back exactly when the same document paints with the flag off', async () => {
    const doc = await load(`<w:p>${wr('Area ')}<m:oMath>${mr('x+1')}</m:oMath></w:p><w:p>${wr('Plain')}</w:p>`)
    const before = structuredClone(paragraphs(doc).map(p => p.diagnostics))
    expect(stage0(paragraphs(doc)[0])).toHaveLength(1)
    const on = await getPaintables(doc, { officeMath: true, mathFont: readFont })
    expect(stage0(paragraphs(doc)[0])).toEqual([])
    on.dispose()
    const off = await getPaintables(doc)
    expect(paragraphs(doc).map(p => p.diagnostics)).toEqual(before)
    off.dispose()
  })

  it('stays on a paragraph whose equation fell back (font unavailable, or refused)', async () => {
    const unavailable = await load(`<w:p>${wr('Area ')}<m:oMath>${mr('x+1')}</m:oMath></w:p>`)
    ;(await getPaintables(unavailable, { officeMath: true, mathFont: failingFont })).dispose()
    expect(stage0(paragraphs(unavailable)[0])).toHaveLength(1)
    const refused = await load(`<w:p>${wr('M ')}${HOSTILE}<m:oMath>${mr('y')}</m:oMath></w:p>`)
    ;(await getPaintables(refused, { officeMath: true, mathFont: readFont })).dispose()
    expect(stage0(paragraphs(refused)[0])).toHaveLength(1)
  })

  it('is gone from a header paragraph holding a PAGE field and an equation drawn as math', async () => {
    const doc = await load(`<w:p>${wr('Body')}</w:p>`)
    const field = `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${wr('1')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`
    const header = parseParagraph(parseXmlOrdered(`<w:p ${NS}>${wr('Page ')}${field}${wr(' ')}<m:oMath>${mr('x+1')}</m:oMath></w:p>`))
    expect(header.runs.some(run => run.field === 'PAGE')).toBe(true)
    doc.sections[0].headerBlocks = [{ kind: 'p', paragraph: header }]
    expect(stage0(header)).toHaveLength(1)
    const on = await getPaintables(doc, { officeMath: true, mathFont: readFont })
    expect(stage0(header)).toEqual([])
    expect('mathDiagnostics' in on).toBe(false)
    on.dispose()
  })
})
