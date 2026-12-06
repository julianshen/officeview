// @vitest-environment node
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { orderedChildren, parseXmlOrdered, type XmlNode } from '../src/core/xml'
import { parseEquation } from '../src/docx/omml'
import { parseTextBody } from '../src/drawing/text-parse'
import { ommlLinearText } from '../src/docx/math-text'
import { buildChartDocument } from '../src/testdata/chart-gallery'

const NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const txBody = (paragraphs: string): XmlNode => parseXmlOrdered(`<p:txBody xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ${NS}><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody>`)
const run = (text: string) => `<a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r>`

/** The OMML string the chart gallery's equation objects carry, read back from a built slide. */
async function galleryOmml(): Promise<string> {
  const zip = await JSZip.loadAsync(await buildChartDocument('pptx', [{ name: 'equation', choice: 'omml' }]))
  const slide = await zip.file('ppt/slides/slide1.xml')!.async('string')
  const found = /<a14:m>(.*?)<\/a14:m>/s.exec(slide)
  if (!found) throw new Error('the gallery slide has no a14:m')
  return found[1]
}

describe('math runs in the DrawingML text model', () => {
  it('reads a14:m as a math run carrying its linear text, only when asked', async () => {
    const body = txBody(`<a:p><a14:m>${await galleryOmml()}</a14:m></a:p>`)
    const withMath = parseTextBody(body, undefined, undefined, {}, [], { math: true })
    const runs = withMath.paragraphs[0].runs
    expect(runs).toHaveLength(1)
    expect(runs[0].math?.name).toBe('oMathPara')
    expect(runs[0].text).toBe(ommlLinearText(runs[0].math!.node))
    expect(runs[0].text).toBe('E=mc^2')
    expect(parseTextBody(body).paragraphs[0].runs).toEqual([])
  })

  it('keeps text and equations in source order', async () => {
    const body = txBody(`<a:p>${run('Area = ')}<a14:m>${await galleryOmml()}</a14:m>${run(' cm')}</a:p>`)
    const runs = parseTextBody(body, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs
    expect(runs.map(r => r.text)).toEqual(['Area = ', 'E=mc^2', ' cm'])
    expect(runs.map(r => r.math !== undefined)).toEqual([false, true, false])
    expect(parseTextBody(body).paragraphs[0].runs.map(r => r.text)).toEqual(['Area = ', ' cm'])
  })

  it('styles a math run from its own a:rPr', () => {
    const body = txBody(`<a:p><a14:m><m:oMath><m:r><a:rPr sz="2400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><m:t>x</m:t></m:r></m:oMath></a14:m></a:p>`)
    const [math] = parseTextBody(body, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs
    expect(math.math?.name).toBe('oMath')
    expect(math.fontSizePt).toBe(24)
    expect(math.color).toBe('#FF0000')
    expect(math.directProperties).toMatchObject({ fontSizePt: 24, color: '#FF0000' })
  })

  it('does not take the math properties (m:rPr) for the run properties', () => {
    const body = txBody(`<a:p><a14:m><m:oMath><m:r><m:rPr><m:sty m:val="p"/></m:rPr><a:rPr sz="1800"/><m:t>x</m:t></m:r></m:oMath></a14:m></a:p>`)
    const [math] = parseTextBody(body, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs
    expect(math.fontSizePt).toBe(18)
  })

  it('takes the style from m:ctrlPr when no run carries one, else the paragraph end properties', () => {
    const control = txBody(`<a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r><m:ctrlPr><a:rPr sz="3000"/></m:ctrlPr></m:oMath></a14:m></a:p>`)
    expect(parseTextBody(control, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs[0].fontSizePt).toBe(30)
    const bare = txBody(`<a:p><a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m><a:endParaRPr sz="2000"/></a:p>`)
    expect(parseTextBody(bare, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs[0].fontSizePt).toBe(20)
  })

  it('reads each top-level equation of an a14:m as its own run', () => {
    const body = txBody(`<a:p><a14:m><m:oMath><m:r><m:t>a</m:t></m:r></m:oMath><m:oMathPara><m:oMath><m:r><m:t>b</m:t></m:r></m:oMath></m:oMathPara></a14:m></a:p>`)
    const runs = parseTextBody(body, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs
    expect(runs.map(r => [r.math?.name, r.text])).toEqual([['oMath', 'a'], ['oMathPara', 'b']])
  })

  it('ignores an m element outside the a14 namespace', () => {
    const body = parseXmlOrdered(`<p:txBody xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" ${NS} xmlns:x="urn:other"><a:bodyPr/><a:p><x:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></x:m></a:p></p:txBody>`)
    expect(parseTextBody(body, undefined, undefined, {}, [], { math: true }).paragraphs[0].runs).toEqual([])
  })
})

describe('the Office-authored files', () => {
  /** Every txBody (p:txBody or xdr:txBody) in an ordered XML tree, in document order. */
  function textBodies(node: XmlNode, out: XmlNode[] = []): XmlNode[] {
    for (const [name, child] of orderedChildren(node)) {
      if (name === '#text') continue
      if (name === 'txBody') out.push(child)
      else textBodies(child, out)
    }
    return out
  }

  it('reads the Office-authored slide equations', () => {
    for (const file of ['slide-equations.xml', 'drawing-equations.xml']) {
      const xml = readFileSync(join(process.cwd(), 'tests/fixtures/omml-office', file), 'utf8')
      const authored = xml.match(/<a14:m>/g)?.length ?? 0
      expect(authored, file).toBe(3)
      const runs = textBodies(parseXmlOrdered(xml)).flatMap(body => parseTextBody(body, undefined, undefined, {}, [], { math: true }).paragraphs.flatMap(p => p.runs.filter(r => r.math)))
      expect(runs, file).toHaveLength(authored)
      for (const run of runs) {
        const tree = parseEquation(run.math!.node, run.math!.name)
        expect('refused' in tree ? tree : 'parsed', `${file}: ${run.text}`).toBe('parsed')
        expect(run.text.length).toBeGreaterThan(0)
      }
    }
  })
})
