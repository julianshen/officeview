// @vitest-environment node
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import { buildChartDocument } from '../src/testdata/chart-gallery'
import type { DocxParagraph } from '../src/docx/types'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${NS}>${body}</w:p>`))
const texts = (p: DocxParagraph) => p.runs.map(run => run.text)
const mathDiagnostics = (p: DocxParagraph) => (p.diagnostics ?? []).filter(d => d.kind === 'unsupported-math')

describe('Word equations as linear text', () => {
  it('an inline equation becomes a run between its neighbours, with one diagnostic', () => {
    const p = para(`${wr('Area ')}<m:oMath>${mr('π')}<m:sSup><m:e>${mr('r')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup></m:oMath>${wr(' m')}`)
    expect(texts(p)).toEqual(['Area ', 'πr^2', ' m'])
    expect(p.runs[1].mathLinear).toBe(true)
    expect(p.runs[0].mathLinear).toBeUndefined()
    expect(mathDiagnostics(p)).toEqual([{ kind: 'unsupported-math', feature: 'OMML', message: 'Equation shown as linear text' }])
  })

  it('two equations in one paragraph give one diagnostic', () => {
    const p = para(`<m:oMath>${mr('a')}</m:oMath>${wr(' and ')}<m:oMath>${mr('b')}</m:oMath>`)
    expect(texts(p)).toEqual(['a', ' and ', 'b'])
    expect(mathDiagnostics(p)).toHaveLength(1)
  })

  it('a display-only paragraph is centred and joins its equations by newline', () => {
    const p = para(`<m:oMathPara><m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b=2')}</m:oMath></m:oMathPara>`)
    expect(texts(p).join('')).toBe('a=1\nb=2')
    expect(p.align).toBe('center')
  })

  it('display alignment follows m:jc, then an explicit w:jc', () => {
    const left = para(`<m:oMathPara><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>${mr('a')}</m:oMath></m:oMathPara>`)
    expect(left.align).toBe('left')
    const group = para(`<m:oMathPara><m:oMathParaPr><m:jc m:val="centerGroup"/></m:oMathParaPr><m:oMath>${mr('a')}</m:oMath></m:oMathPara>`)
    expect(group.align).toBe('center')
    const right = para(`<w:pPr><w:jc w:val="right"/></w:pPr><m:oMathPara><m:oMath>${mr('a')}</m:oMath></m:oMathPara>`)
    expect(right.align).toBe('right')
  })

  it('a display equation sharing its paragraph with text keeps the paragraph alignment', () => {
    const p = para(`${wr('Then ')}<m:oMathPara><m:oMath>${mr('a')}</m:oMath></m:oMathPara>`)
    expect(p.align).toBe(para(wr('Then ')).align)
  })

  it('equations inside a hyperlink, a content control and a tracked insertion show; a tracked deletion stays hidden', () => {
    expect(texts(para(`<w:hyperlink><m:oMath>${mr('h')}</m:oMath></w:hyperlink>`))).toEqual(['h'])
    expect(texts(para(`<w:sdt><w:sdtContent><m:oMath>${mr('s')}</m:oMath></w:sdtContent></w:sdt>`))).toEqual(['s'])
    expect(texts(para(`<w:ins><m:oMath>${mr('i')}</m:oMath></w:ins>`))).toEqual(['i'])
    const deleted = para(`<w:del><m:oMath>${mr('d')}</m:oMath></w:del>`)
    expect(texts(deleted)).toEqual([])
    expect(mathDiagnostics(deleted)).toEqual([])
  })

  it('an empty equation adds no run and no diagnostic', () => {
    const p = para(`${wr('x')}<m:oMath/>`)
    expect(texts(p)).toEqual(['x'])
    expect(mathDiagnostics(p)).toEqual([])
  })

  it('a whole document: inline and display equations survive parseDocx', async () => {
    const doc = await parseDocx(await OfficePackage.load(await buildChartDocument('docx', [], { omml: true, heading: 'Before' })))
    const [first, second] = doc.sections[0].paragraphs
    expect(texts(first)).toEqual(['Before', 'a+b'])
    expect(texts(second).join('')).toBe('E=mc^2')
    expect(second.align).toBe('center')
  })

  it('an equation in a table cell survives parseDocx', async () => {
    const zip = new JSZip()
    zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`)
    zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body><w:tbl><w:tr><w:tc><w:p><m:oMath>${mr('x')}<m:sSub><m:e>${mr('a')}</m:e><m:sub>${mr('k')}</m:sub></m:sSub></m:oMath></w:p></w:tc></w:tr></w:tbl><w:p/></w:body></w:document>`)
    const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    const found: string[] = []
    JSON.stringify(doc, (_key, value) => {
      if (value && typeof value === 'object' && value.mathLinear === true) found.push(value.text)
      return value
    })
    expect(found).toContain('xa_k')
  })
})
