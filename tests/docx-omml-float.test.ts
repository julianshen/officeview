// @vitest-environment node
/**
 * A display equation beside a floating picture: the package places it within the width it is given, so it must be
 * placed within the band the float leaves (or below the float when it does not fit there), never off the page.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type LineBox, type PageLayout } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'
import type { DocxDocument } from '../src/docx/types'

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** 1 inch margins on a Letter page: the content box is x 96..720. */
const CONTENT = { left: 96, right: 720 }
/** A left-aligned, 2-inch square float with square wrapping, anchored at the top of its (empty) paragraph. */
const FLOAT = `<w:p><w:r><w:drawing><wp:anchor behindDoc="0" relativeHeight="5"><wp:simplePos x="0" y="0"/>
  <wp:positionH relativeFrom="column"><wp:align>left</wp:align></wp:positionH>
  <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
  <wp:extent cx="1828800" cy="1828800"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="1" name="Float 1"/>
  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="img"/><pic:cNvPicPr/></pic:nvPicPr>
  <pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
  <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>
</wp:anchor></w:drawing></w:r></w:p>`
const display = (jc: string, body: string) => `<w:p><m:oMathPara><m:oMathParaPr><m:jc m:val="${jc}"/></m:oMathParaPr><m:oMath>${body}</m:oMath></m:oMathPara></w:p>`
/** Wider than the band beside the float (about 1.9 inches of the 6.5-inch column), narrower than the column. */
const WIDE = mr('a+b+c+d+e+f+g+h+i+j+k+l+m+n+o+p+q+r+s+t+u+v+w+x+y+z')

async function load(body: string): Promise<DocxDocument> {
  const png = createCanvas(20, 20)
  png.getContext('2d').fillRect(0, 0, 20, 20)
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/media/image1.png', new Uint8Array(png.toBuffer('image/png')))
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document ${NS}><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const fontBytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const measure = () => createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
let font: MathFont
beforeAll(async () => { font = await loadMathFont(async () => fontBytes()) })

/** Each drawn equation line's page-space box (a placed display line is painted left-aligned from its pen offset). */
function equationBoxes(page: PageLayout): Array<{ left: number; right: number; top: number; line: LineBox }> {
  return page.lines.flatMap(line => line.segs.filter(seg => seg.math).map(seg => {
    const left = line.xPx + (seg.penOffset ?? 0)
    return { left, right: left + seg.widthPx, top: line.yPx, line }
  }))
}
const floatBox = (page: PageLayout) => page.images.find(image => image.floating)!

describe('a display equation beside a left square-wrap float', () => {
  it('without the float, a right-aligned equation ends at the content box\'s right edge (unchanged)', async () => {
    const doc = await load(display('right', mr('x=1')))
    const [box] = equationBoxes(layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })[0])
    expect(box.right).toBeCloseTo(CONTENT.right, 3)
  })

  it('right-aligned beside the float: it ends at the band\'s right edge, on the page and clear of the float', async () => {
    const doc = await load(FLOAT + display('right', mr('x=1')))
    const page = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })[0]
    const float = floatBox(page)
    const [box] = equationBoxes(page)
    expect(box.top).toBeLessThan(float.yPx + float.heightPx)
    expect(box.right).toBeLessThanOrEqual(CONTENT.right + 1e-6)
    expect(box.right).toBeCloseTo(CONTENT.right, 3)
    expect(box.left).toBeGreaterThanOrEqual(float.xPx + float.widthPx)
  })

  it('centred beside the float: centred in the band', async () => {
    const doc = await load(FLOAT + display('center', mr('x=1')))
    const page = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })[0]
    const [box] = equationBoxes(page)
    const bandLeft = box.line.xPx
    const bandRight = bandLeft + box.line.contentWidthPx!
    expect(box.left - bandLeft).toBeCloseTo(bandRight - box.right, 3)
    expect(box.left).toBeGreaterThanOrEqual(floatBox(page).xPx + floatBox(page).widthPx)
  })

  it('wider than the band: moved below the float, within the content box', async () => {
    const doc = await load(FLOAT + display('right', WIDE))
    const page = layoutDocx(doc, measure(), { math: mathContextOf(doc, font) })[0]
    const float = floatBox(page)
    const boxes = equationBoxes(page)
    expect(boxes.length).toBe(1)
    // Wider than the band (the column less the float and its gap), so it sits below the float.
    expect(boxes[0].right - boxes[0].left).toBeGreaterThan(CONTENT.right - (float.xPx + float.widthPx))
    expect(boxes[0].top).toBeGreaterThanOrEqual(float.yPx + float.heightPx)
    for (const box of boxes) {
      expect(box.left).toBeGreaterThanOrEqual(CONTENT.left - 1e-6)
      expect(box.right).toBeLessThanOrEqual(CONTENT.right + 1e-6)
      const besideFloat = box.top < float.yPx + float.heightPx
      if (besideFloat) expect(box.left).toBeGreaterThanOrEqual(float.xPx + float.widthPx)
    }
  })
})
