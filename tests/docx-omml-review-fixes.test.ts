// @vitest-environment node
// Final-review findings for OMML stage 0: places where a Word equation was still lost, or hidden text was shown.
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import { ommlLinearText } from '../src/docx/math-text'
import type { DocxParagraph } from '../src/docx/types'

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const NS = `xmlns:m="${M}" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`
const DOC_NS = `${NS} xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:q="urn:foreign" xmlns:mm="${M}" mc:Ignorable="q"`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const eq = (t: string) => `<m:oMath>${mr(t)}</m:oMath>`
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${DOC_NS}>${body}</w:p>`))
const texts = (p: DocxParagraph) => p.runs.map(run => run.text)
const math = (p: DocxParagraph) => (p.diagnostics ?? []).filter(d => d.kind === 'unsupported-math')
const linear = (body: string) => ommlLinearText(parseXmlOrdered(`<m:oMath ${NS}>${body}</m:oMath>`))

async function docx(body: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${DOC_NS}><w:body>${body}<w:p/></w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
/** Every run text marked mathLinear, and every paragraph diagnostic of kind unsupported-math, anywhere in the model. */
function collect(doc: unknown) {
  const runs: string[] = [], diagnostics: string[] = []
  JSON.stringify(doc, (_key, value) => {
    if (value && typeof value === 'object') {
      if (value.mathLinear === true) runs.push(value.text)
      if (value.kind === 'unsupported-math') diagnostics.push(value.message)
    }
    return value
  })
  return { runs, diagnostics }
}

describe('equations in Word text boxes', () => {
  it('a native text box without a saved picture shows its equation', async () => {
    const box = `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1828800" cy="457200"/><wp:docPr id="1" name="Text Box 1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p>${wr('see ')}${eq('x+1')}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    expect(collect(await docx(box)).runs).toContain('x+1')
  })
  it('a legacy VML text box records that its equation is not shown', async () => {
    const box = `<w:p><w:r><w:pict><v:shape style="width:100pt;height:30pt"><v:textbox><w:txbxContent><w:p>${eq('y')}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>`
    expect(collect(await docx(box)).diagnostics).toContain('Equation in a legacy text box is not shown')
  })
})

describe('equations inside other Word wrappers', () => {
  it('simple fields, custom XML and smart tags', () => {
    expect(texts(para(`<w:fldSimple w:instr="QUOTE">${eq('f')}</w:fldSimple>`))).toEqual(['f'])
    expect(texts(para(`<w:customXml w:element="x">${eq('c')}</w:customXml>`))).toEqual(['c'])
    expect(texts(para(`<w:smartTag w:element="x">${eq('s')}</w:smartTag>`))).toEqual(['s'])
  })
  it('an equation-only Choice with no Fallback', () => {
    expect(texts(para(`<mc:AlternateContent><mc:Choice Requires="m">${eq('a')}</mc:Choice></mc:AlternateContent>`))).toEqual(['a'])
  })
  it('an equation-only Choice with a Fallback keeps the Fallback', () => {
    expect(texts(para(`<mc:AlternateContent><mc:Choice Requires="m">${eq('a')}</mc:Choice><mc:Fallback>${wr('fallback')}</mc:Fallback></mc:AlternateContent>`))).toEqual(['fallback'])
  })
  it('the simple-field case through parseDocx', async () => {
    // A section lists each paragraph under both `paragraphs` and `blocks`, so the walk sees it twice.
    expect(new Set(collect(await docx(`<w:p><w:fldSimple w:instr="QUOTE">${eq('q')}</w:fldSimple></w:p>`)).runs)).toEqual(new Set(['q']))
  })
})

describe('equations in complex fields', () => {
  const begin = '<w:r><w:fldChar w:fldCharType="begin"/></w:r>', separate = '<w:r><w:fldChar w:fldCharType="separate"/></w:r>', end = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  const instr = (i: string) => `<w:r><w:instrText xml:space="preserve"> ${i} </w:instrText></w:r>`
  it('an equation before the cached value does not take the field', () => {
    const p = para(`${begin}${instr('PAGE')}${separate}${eq('e')}${wr('11')}${end}`)
    expect(texts(p)).toEqual(['e', '11'])
    expect(p.runs[0].field).toBeUndefined()
    expect(p.runs[1].field).toBe('PAGE')
  })
  it('an equation after the cached value is kept', () => {
    const p = para(`${begin}${instr('PAGE')}${separate}${wr('3')}${eq('e')}${end}`)
    expect(texts(p)).toEqual(['3', 'e'])
    expect(p.runs[0].field).toBe('PAGE')
  })
  it('an equation in the field instruction stays hidden and leaves no diagnostic', () => {
    const p = para(`${begin}${instr('QUOTE')}${eq('hidden')}${separate}${wr('v')}${end}`)
    expect(texts(p)).toEqual(['v'])
    expect(math(p)).toEqual([])
  })
})

describe('linear text keeps visible tokens and hides hidden ones', () => {
  it('symbols, non-breaking hyphens and breaks inside a math run', () => {
    expect(linear(`<m:r><m:t>a</m:t><w:noBreakHyphen/><w:sym w:font="Symbol" w:char="00D7"/><w:br/><m:t>b</m:t></m:r>`)).toBe('a‑×\nb')
  })
  it('an equation that is only a symbol', () => {
    expect(texts(para(`<m:oMath><m:r><w:sym w:font="Symbol" w:char="00D7"/></m:r></m:oMath>`))).toEqual(['×'])
  })
  it('direct m:t under an unknown element', () => {
    expect(linear(`<m:foo><m:t>z</m:t></m:foo>`)).toBe('z')
  })
  it('tracked deletions and moves inside an equation stay hidden', () => {
    expect(linear(`${mr('a')}<w:del><m:r><m:t>deleted</m:t></m:r></w:del><w:moveFrom><m:r><m:t>moved</m:t></m:r></w:moveFrom>${mr('b')}`)).toBe('ab')
  })
  it('a hidden phantom stays hidden past the depth limit', () => {
    const depth = 40
    const hidden = `<m:phant><m:phantPr><m:show m:val="0"/></m:phantPr><m:e>${mr('p')}</m:e></m:phant>`
    expect(linear(`${'<m:box><m:e>'.repeat(depth)}${mr('x')}${hidden}${'</m:e></m:box>'.repeat(depth)}`)).toBe('x')
    const deleted = `<w:del><m:r><m:t>d</m:t></m:r></w:del>`
    expect(linear(`${'<m:box><m:e>'.repeat(depth)}${mr('x')}${deleted}${'</m:e></m:box>'.repeat(depth)}`)).toBe('x')
  })
})

describe('only the Office Math namespace counts', () => {
  it('an ignorable foreign element named oMath adds nothing and changes no alignment', () => {
    const p = para(`<q:oMath><q:r><q:t>foreign</q:t></q:r></q:oMath>`)
    expect(texts(p)).toEqual([])
    expect(math(p)).toEqual([])
    expect(para(`<q:oMathPara><q:oMath><q:r><q:t>x</q:t></q:r></q:oMath></q:oMathPara>`).align).toBe(para('').align)
  })
  it('another prefix bound to the Office Math namespace works', () => {
    expect(texts(para(`<mm:oMath><mm:r><mm:t>k</mm:t></mm:r></mm:oMath>`))).toEqual(['k'])
  })
})

// Verifier findings on the fix pass: recovery and the text-box scan must not reach into content they do not show.
describe('equation recovery stays in context', () => {
  const box = (inner: string) => `<w:r><w:drawing><wp:inline><wp:extent cx="1" cy="1"/><wp:docPr id="9" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent><w:p>${inner}</w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  it('an unusable Choice holding a text box does not pull its equation into the host paragraph', () => {
    const p = para(`${wr('host ')}<mc:AlternateContent><mc:Choice Requires="zz9">${box(`${wr('label ')}${eq('z')}`)}</mc:Choice></mc:AlternateContent>`)
    expect(p.runs.filter(run => run.mathLinear)).toEqual([])
  })
  it('the outer Fallback wins over an equation nested in an unusable inner Choice', () => {
    const inner = `<mc:AlternateContent><mc:Choice Requires="zz9">${box(eq('z'))}</mc:Choice></mc:AlternateContent>`
    const p = para(`${wr('host ')}<mc:AlternateContent><mc:Choice Requires="wps">${inner}</mc:Choice><mc:Fallback>${wr('FALLBACK')}</mc:Fallback></mc:AlternateContent>`)
    expect(texts(p)).toEqual(['host ', 'FALLBACK'])
  })
  it('a simple field does not pull an equation out of a drawing inside it', () => {
    expect(texts(para(`<w:fldSimple w:instr="QUOTE">${box(eq('z'))}</w:fldSimple>`)).filter(t => t === 'z')).toEqual([])
  })
  it('a visible equation still records its diagnostic after a legacy text-box one', () => {
    const p = para(`<w:r><w:pict><v:shape><v:textbox><w:txbxContent><w:p>${eq('y')}</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>${eq('k')}`)
    expect(math(p).map(d => d.feature).sort()).toEqual(['OMML', 'OMML-legacy-text-box'])
  })
})

describe('the drawing scan lets only Word text-box paragraph math through', async () => {
  const { prepareCompatibleDrawingContent } = await import('../src/drawing/content')
  const { parseThemeContext } = await import('../src/drawing/style')
  const zip = new JSZip(); zip.file('word/document.xml', '<w:document xmlns:w="x"/>')
  const pkg = await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' }))
  const root = (box: string) => parseXmlOrdered(`<wp:inline ${DOC_NS}><wp:extent cx="1" cy="1"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${box}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline>`)
  const prepare = (box: string, adapters: object) => prepareCompatibleDrawingContent(pkg, root(box), 'word/document.xml', { colors: new Map(), fonts: new Map() }, parseThemeContext(), adapters as never)
  const parseParagraph = () => ({ runs: [], images: [], align: 'left' })
  it('Word: math directly in a text-box paragraph is drawn natively', async () => {
    expect((await prepare(`<w:p>${eq('x')}</w:p>`, { parseParagraph, wordParagraphMath: true }))?.content).toBeDefined()
  })
  it('Word: math in a table inside the text box still fails the scan (the Fallback stays)', async () => {
    expect(await prepare(`<w:tbl><w:tr><w:tc><w:p>${eq('x')}</w:p></w:tc></w:tr></w:tbl>`, { parseParagraph, wordParagraphMath: true })).toBeUndefined()
  })
  it('PowerPoint and Excel paragraph adapters do not get the exception', async () => {
    expect(await prepare(`<w:p>${eq('x')}</w:p>`, { parseParagraph })).toBeUndefined()
  })
})
