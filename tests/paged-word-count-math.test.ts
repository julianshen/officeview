// @vitest-environment node
/**
 * With `officeMath`, the word count reads a Word equation as it is drawn: a hidden n-ary limit (`m:subHide`) is not
 * counted, matching what search and copy serve. Without the flag the equation shows as Word's linear text, hidden
 * parts included, and the count follows that text.
 */
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { countDocumentWords, wordSourceChunks } from '../src/components/paged/wordCount'
import { OfficePackage } from '../src/core/zip'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** ∑ with a hidden three-word lower limit, a shown upper limit n and body VISK. Word's linear text, ∑_(HID LIM MORE)^n VISK,
 * is four words; drawn, ∑^n VISK is two. (A one-word hidden limit joins the ∑ token, so the count could not tell.) */
const NARY = `<m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide m:val="1"/></m:naryPr><m:sub>${mr('HID LIM MORE')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('VISK')}</m:e></m:nary></m:oMath>`

async function load(body: string): Promise<DocxDocument> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const now = () => 0
const schedule = (cb: () => void) => { cb(); return () => {} }
const count = (doc: DocxDocument, officeMath?: boolean) =>
  countDocumentWords(doc, { signal: new AbortController().signal, now, schedule, ...(officeMath ? { officeMath } : {}) })

describe('word count of a Word equation with a hidden limit', () => {
  it('inline: with officeMath the hidden limit is not counted; without it, the linear text is', async () => {
    const doc = await load(`<w:p><w:r><w:t xml:space="preserve">one two </w:t></w:r>${NARY}<w:r><w:t xml:space="preserve"> three</w:t></w:r></w:p>`)
    const off = await count(doc)
    const on = await count(doc, true)
    expect(off).toBe(7)
    expect(on).toBe(5)
  })

  it('display: an m:oMathPara equation drops its hidden limit too, and only with the flag', async () => {
    const doc = await load(`<w:p><m:oMathPara>${NARY}</m:oMathPara></w:p><w:p><w:r><w:t>after</w:t></w:r></w:p>`)
    expect(await count(doc)).toBe(5)
    expect(await count(doc, true)).toBe(3)
  })

  it('the drawn text of the equation leaves out the hidden limit', async () => {
    const doc = await load(`<w:p>${NARY}</w:p>`)
    const text = (officeMath: boolean) => [...wordSourceChunks(doc, { officeMath })].filter(x => typeof x === 'string').join('')
    expect(text(false)).toContain('HID LIM MORE')
    expect(text(true)).not.toContain('HID')
    expect(text(true)).toContain('VISK')
  })
})
