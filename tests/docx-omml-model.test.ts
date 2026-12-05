// @vitest-environment node
import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { parseMathSettings } from '@officeview/omml'
import { parseXmlOrdered } from '../src/core/xml'
import { OfficePackage } from '../src/core/zip'
import { ommlNode, parseEquation } from '../src/docx/omml'
import { parseDocx, parseParagraph } from '../src/docx/parse'
import type { DocxParagraph } from '../src/docx/types'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const M_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const para = (body: string): DocxParagraph => parseParagraph(parseXmlOrdered(`<w:p ${NS}>${body}</w:p>`))
const refused = (result: unknown) => typeof result === 'object' && result !== null && (result as { refused?: boolean }).refused === true

const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`

async function load(documentXml: string, settingsXml?: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', documentXml)
  if (settingsXml) zip.file('word/settings.xml', settingsXml)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const documentOf = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`
const settingsOf = (body: string) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}>${body}</w:settings>`

describe('the equation kept on its run', () => {
  it('an inline equation keeps its element, undisplayed, and the package can read it', () => {
    const p = para(`${wr('Area ')}<m:oMath>${mr('π')}</m:oMath>${wr(' m')}`)
    expect(p.runs[0].math).toBeUndefined()
    expect(p.runs[2].math).toBeUndefined()
    const math = p.runs[1].math!
    expect(math).toMatchObject({ name: 'oMath', display: false, equation: 0 })
    expect(refused(parseEquation(math.node, math.name))).toBe(false)
  })

  it('a two-equation display paragraph numbers its equations on one shared element; the separator carries none', () => {
    const p = para(`<m:oMathPara><m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b=2')}</m:oMath></m:oMathPara>`)
    expect(p.runs.map(run => run.text)).toEqual(['a=1', '\n', 'b=2'])
    const [first, separator, second] = p.runs
    expect(first.math).toMatchObject({ name: 'oMathPara', display: true, equation: 0 })
    expect(second.math).toMatchObject({ name: 'oMathPara', display: true, equation: 1 })
    expect(first.math!.node).toBe(second.math!.node)
    expect(separator.math).toBeUndefined()
    expect(refused(parseEquation(first.math!.node, first.math!.name))).toBe(false)
  })

  it('an equation with no text, between two with text, keeps its own index', () => {
    const p = para(`<m:oMathPara><m:oMath>${mr('a')}</m:oMath><m:oMath/><m:oMath>${mr('c')}</m:oMath></m:oMathPara>`)
    expect(p.runs.map(run => [run.text, run.math?.equation])).toEqual([['a', 0], ['\n', undefined], ['c', 2]])
  })

  it('equations found inside a simple field and in a Choice holding only equations carry their element', () => {
    const field = para(`<w:fldSimple w:instr="SEQ x"><m:oMath>${mr('f')}</m:oMath></w:fldSimple>`)
    expect(field.runs.map(run => run.math?.name)).toEqual(['oMath'])
    const choice = para(`<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="m"><m:oMath>${mr('c')}</m:oMath></mc:Choice></mc:AlternateContent></w:r>`)
    expect(choice.runs.map(run => run.text)).toEqual(['c'])
    expect(choice.runs[0].math).toMatchObject({ name: 'oMath', display: false, equation: 0 })
  })

  it('equations in a document read from a package parse as equations, not foreign elements', async () => {
    const doc = await load(documentOf(`<w:p>${wr('x ')}<m:oMath>${mr('a')}<m:sSup><m:e>${mr('b')}</m:e><m:sup>${mr('2')}</m:sup></m:sSup></m:oMath></w:p><w:p><m:oMathPara><m:oMath>${mr('e')}</m:oMath></m:oMathPara></w:p>`))
    const runs = doc.sections[0].paragraphs.flatMap(p => p.runs).filter(run => run.math)
    expect(runs).toHaveLength(2)
    for (const run of runs) {
      const result = parseEquation(run.math!.node, run.math!.name)
      expect(refused(result)).toBe(false)
    }
  })

  it('every equation of the real Word fixture document is readable by the package, with none refused as foreign', async () => {
    const source = readFileSync(new URL('../packages/omml/tests/fixtures/word-equations.document.xml', import.meta.url), 'utf8')
    const doc = await load(source)
    const runs: Array<NonNullable<DocxParagraph['runs'][number]['math']>> = []
    const visit = (paragraphs: DocxParagraph[]) => { for (const p of paragraphs) for (const run of p.runs) if (run.math) runs.push(run.math) }
    for (const section of doc.sections) visit(section.paragraphs)
    expect(runs.length).toBeGreaterThan(0)
    for (const math of runs) {
      const result = parseEquation(math.node, math.name)
      expect(refused(result), JSON.stringify(result)).toBe(false)
    }
  })
})

describe('m:mathPr kept on the document', () => {
  it('reads the package settings from the document and exposes the OMML namespace', async () => {
    const doc = await load(documentOf('<w:p/>'), settingsOf('<w:autoHyphenation/><m:mathPr><m:brkBin m:val="after"/></m:mathPr>'))
    expect(doc.mathPr).toBeDefined()
    const node = ommlNode(doc.mathPr!, 'mathPr')
    expect(node.childNodes![0].namespaceURI).toBe(M_NS)
    expect(parseMathSettings(node).brkBin).toBe('after')
    expect(doc.autoHyphenation).toBe(true)
  })

  it('is undefined without one, and without a settings part', async () => {
    expect((await load(documentOf('<w:p/>'), settingsOf('<w:autoHyphenation/>'))).mathPr).toBeUndefined()
    expect((await load(documentOf('<w:p/>'))).mathPr).toBeUndefined()
  })
})
