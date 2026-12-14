// @vitest-environment node
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { buildTextIndex, findMatches, type TextIndex } from '../src/core/search'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, renderPages, type LineBox, type MeasureFn, type PageLayout } from '../src/docx/layout'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import type { DocxDocument, DocxParagraph } from '../src/docx/types'

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const PIC_NS = `${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/>'
const r = (t: string) => `<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
const ref = (id: number) => `<w:r><w:rPr>${FONT}</w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
const p = (runs: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${runs}</w:p>`
const words = (prefix: string, count: number) => Array.from({ length: count }, (_, i) => `${prefix}${String(i + 1).padStart(3, '0')}`)

const REL_HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`

/**
 * A Letter-high page (no header/footer) whose text column is `columnPx` wide. `footnotes` is the body of
 * word/footnotes.xml; `files` adds package parts (pictures, their relationships).
 */
async function load(body: string, columnPx = 624, footnotes?: string, files: Record<string, string | Uint8Array> = {}): Promise<DocxDocument> {
  const pageTwips = Math.round(columnPx * 15) + 2880
  const sect = `<w:sectPr><w:pgSz w:w="${pageTwips}" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>`
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}${sect}</w:body></w:document>`)
  if (footnotes !== undefined) {
    zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>`)
    zip.file('word/footnotes.xml', `<w:footnotes ${PIC_NS}>${footnotes}</w:footnotes>`)
  }
  for (const [path, data] of Object.entries(files)) zip.file(path, data)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${NS}>${body}</w:p>`))
const measure = (): MeasureFn => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
const lineWords = (lines: LineBox[]) => lines.flatMap(line => line.segs.map(seg => seg.text)).join(' ').split(/\s+/).filter(Boolean)
const note = (id: number, ...paragraphs: DocxParagraph[]) =>
  ({ id, paragraphs, blocks: paragraphs.map(paragraph => ({ kind: 'p' as const, paragraph })) })

describe('footnotes at their measured height', () => {
  it('a wrapped footnote on a half-empty page shows every line', async () => {
    const text = words('f', 40)
    const doc = await load(p(r('Body text') + ref(1)), 300)
    const noteParagraph = para(r(text.join(' ')))
    doc.footnotes = [note(1, noteParagraph)]
    const pages = layoutDocx(doc, measure())
    const lines = pages[0].footnotes!.lines
    expect(lines.length).toBeGreaterThanOrEqual(3)
    expect(lineWords(lines)).toEqual(text)
    expect(pages[0].diagnostics ?? []).not.toContain('footnote-overflow')
    const last = lines[lines.length - 1]
    expect(last.yPx + last.heightPx).toBeLessThanOrEqual(pages[0].heightPx - 96 + 1e-6)
  })
})

