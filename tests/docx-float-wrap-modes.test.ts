// @vitest-environment node
// The anchor's own wrap settings: distances (distT/B/L/R), the side text may use (wrapText), and top-and-bottom wrap.
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { freeBandsFor, layoutDocx, type ImageBox, type LineBox, type MeasureFn } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'

const measureFixed: MeasureFn = (t, s) => t.length * s.fontSizePt * 0.6 * (96 / 72)
const EMU_PER_PX = 9525
const CONTENT_X = 96
const CONTENT_W = 624
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAYAAACp8Z5+AAAABmJLR0QA/wD/AP+gvaeTAAAAFUlEQVQImWPs6Oj4z4AEmBjQAGEBAKpEAp/VofMxAAAAAElFTkSuQmCC'

interface Anchor {
  /** The wrap element, e.g. `<wp:wrapSquare wrapText="left"/>`. */
  wrap: string
  /** Picture box in px: x from the column's left edge, y from the anchor paragraph's top. */
  x: number
  y: number
  w: number
  h: number
  /** distT/distB/distL/distR in px; absent attributes are left out of the XML. */
  dist?: { top?: number; bottom?: number; left?: number; right?: number }
  /** Paragraphs after the anchor paragraph, as XML. */
  after?: string
  /** How many 'tail' words follow the picture in its paragraph (default 300). */
  tailWords?: number
}

/** A lead paragraph, the anchor paragraph (picture + 'tail' words) and nothing else, on a Letter page with 1in margins. */
async function docWith(a: Anchor) {
  const d = a.dist ?? {}
  const distAttrs = ([['distT', d.top], ['distB', d.bottom], ['distL', d.left], ['distR', d.right]] as const)
    .filter(([, v]) => v !== undefined).map(([k, v]) => `${k}="${v! * EMU_PER_PX}"`).join(' ')
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/media/image1.png', Uint8Array.from(atob(PNG), ch => ch.charCodeAt(0)))
  zip.file('word/_rels/document.xml.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>')
  zip.file('word/document.xml', `<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>
    <w:p><w:r><w:t>lead</w:t></w:r></w:p>
    <w:p><w:r><w:drawing><wp:anchor ${distAttrs} behindDoc="0" relativeHeight="5"><wp:simplePos x="0" y="0"/>
      <wp:positionH relativeFrom="column"><wp:posOffset>${a.x * EMU_PER_PX}</wp:posOffset></wp:positionH>
      <wp:positionV relativeFrom="paragraph"><wp:posOffset>${a.y * EMU_PER_PX}</wp:posOffset></wp:positionV>
      <wp:extent cx="${a.w * EMU_PER_PX}" cy="${a.h * EMU_PER_PX}"/>${a.wrap}<wp:docPr id="1" name="Float"/>
      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="img"/><pic:cNvPicPr/></pic:nvPicPr>
        <pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${a.w * EMU_PER_PX}" cy="${a.h * EMU_PER_PX}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>
    </wp:anchor></w:drawing></w:r>${a.tailWords === 0 ? '' : `<w:r><w:t>${'tail '.repeat(a.tailWords ?? 300).trim()}</w:t></w:r>`}</w:p>${a.after ?? ''}
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>
  </w:body></w:document>`)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}

async function laidOut(a: Anchor) {
  const page = layoutDocx(await docWith(a), measureFixed)[0]
  const box = page.images[0]
  const tail = page.lines.filter(l => l.segs.some(s => s.text === 'tail'))
  return { page, box, tail }
}

const overlaps = (l: LineBox, top: number, bottom: number) => l.yPx < bottom && l.yPx + l.heightPx > top
const leftOf = (l: LineBox) => l.xPx
const rightOf = (l: LineBox) => l.xPx + l.widthPx

const float = (x: number, y: number, w: number, h: number, extra: Partial<NonNullable<ImageBox['floating']>> = {}): ImageBox => ({
  xPx: x, yPx: y, widthPx: w, heightPx: h, imageIndex: 0, floating: { behindDoc: false, relativeHeight: 0, wrap: 'square', ...extra },
})

describe('the anchor\'s wrap settings are read', () => {
  it('reads distT/distB/distL/distR and wrapText', async () => {
    const doc = await docWith({ wrap: '<wp:wrapSquare wrapText="left"/>', x: 0, y: 0, w: 96, h: 96, dist: { top: 4, bottom: 8, left: 16, right: 24 } })
    const para = doc.sections[0].blocks.flatMap(b => b.kind === 'p' ? [b.paragraph] : [])[1]
    const f = para.images![0].floating!
    expect(f.wrapText).toBe('left')
    expect(f.distEmu).toEqual({ top: 4 * EMU_PER_PX, bottom: 8 * EMU_PER_PX, left: 16 * EMU_PER_PX, right: 24 * EMU_PER_PX })
  })

  it('leaves wrapText and distances out when the anchor has none', async () => {
    const doc = await docWith({ wrap: '<wp:wrapSquare/>', x: 0, y: 0, w: 96, h: 96 })
    const para = doc.sections[0].blocks.flatMap(b => b.kind === 'p' ? [b.paragraph] : [])[1]
    const f = para.images![0].floating!
    expect(f.wrapText).toBeUndefined()
    expect(f.distEmu).toEqual({})
  })
})

describe('freeBandsFor uses the float\'s own distances', () => {
  it('keeps text distL/distR away from the picture instead of the 12 px default', () => {
    const f = float(CONTENT_X + 200, 200, 100, 100, { distPx: { left: 30, right: 6, top: 0, bottom: 0 } })
    expect(freeBandsFor([f], 210, 230, CONTENT_X, CONTENT_W)).toEqual([
      { x: CONTENT_X, width: 170 },
      { x: CONTENT_X + 306, width: CONTENT_W - 306 },
    ])
  })

  it('extends the picture by distT above and distB below', () => {
    const f = float(CONTENT_X + 200, 200, 100, 100, { distPx: { left: 12, right: 12, top: 20, bottom: 30 } })
    // a line ending 10 px above the picture is still inside distT; one starting 25 px below it is inside distB
    expect(freeBandsFor([f], 170, 190, CONTENT_X, CONTENT_W)).toBeDefined()
    expect(freeBandsFor([f], 325, 345, CONTENT_X, CONTENT_W)).toBeDefined()
    expect(freeBandsFor([f], 331, 350, CONTENT_X, CONTENT_W)).toBeUndefined()
  })
})

describe('wrapText picks the side text may use', () => {
  const middle = (side: string) => ({ wrap: `<wp:wrapSquare wrapText="${side}"/>`, x: 200, y: 0, w: 160, h: 160, dist: { left: 12, right: 12 } })

  it('left: lines beside the picture end before it', async () => {
    const { box, tail } = await laidOut(middle('left'))
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    expect(beside.length).toBeGreaterThan(0)
    for (const l of beside) expect(rightOf(l)).toBeLessThanOrEqual(box.xPx - 12 + 0.5)
  })

  it('right: lines beside the picture start after it', async () => {
    const { box, tail } = await laidOut(middle('right'))
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    expect(beside.length).toBeGreaterThan(0)
    for (const l of beside) expect(leftOf(l)).toBeGreaterThanOrEqual(box.xPx + box.widthPx + 12 - 0.5)
  })

  it('largest: lines use the wider side (here the right, 252 px against 188 px)', async () => {
    const { box, tail } = await laidOut({ ...middle('largest'), x: 200 })
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    for (const l of beside) expect(leftOf(l)).toBeGreaterThanOrEqual(box.xPx + box.widthPx + 12 - 0.5)
  })

  it('largest picks the left when it is wider', async () => {
    const { box, tail } = await laidOut({ ...middle('largest'), x: 300 })
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    for (const l of beside) expect(rightOf(l)).toBeLessThanOrEqual(box.xPx - 12 + 0.5)
  })
})

describe('top-and-bottom wrap', () => {
  it('moves every line that would overlap the picture below it, plus distB', async () => {
    const { box, tail } = await laidOut({ wrap: '<wp:wrapTopAndBottom/>', x: 200, y: 48, w: 160, h: 96, dist: { top: 0, bottom: 10 } })
    const pictureBottom = box.yPx + box.heightPx
    for (const l of tail) expect(overlaps(l, box.yPx, pictureBottom + 10)).toBe(false)
    // lines above the picture stay full width; the first line after it starts at its bottom + distB
    const below = tail.filter(l => l.yPx >= pictureBottom)
    expect(below[0].yPx).toBeCloseTo(pictureBottom + 10, 5)
    for (const l of tail) expect(l.contentWidthPx).toBe(CONTENT_W)
  })

  it('keeps distT clear above the picture', async () => {
    const { box, tail } = await laidOut({ wrap: '<wp:wrapTopAndBottom/>', x: 200, y: 48, w: 160, h: 96, dist: { top: 20, bottom: 0 } })
    for (const l of tail) expect(overlaps(l, box.yPx - 20, box.yPx + box.heightPx)).toBe(false)
  })
})

describe('a gap beside a float too narrow for the next word', () => {
  // measureFixed makes 'tail' 38.4 px wide
  it('stays empty: the lines move down to where the picture ends (Word 16.115, 18 pt gap)', async () => {
    const { box, tail } = await laidOut({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 36, y: 0, w: CONTENT_W - 36, h: 96, dist: { left: 12, right: 0 } })
    const pictureBottom = box.yPx + box.heightPx
    for (const l of tail) expect(overlaps(l, box.yPx, pictureBottom)).toBe(false)
    expect(tail[0].yPx).toBeCloseTo(pictureBottom, 5)
  })

  it('takes one word per line when one fits (Word 16.115, 36 pt gap)', async () => {
    const { box, tail } = await laidOut({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 60, y: 0, w: CONTENT_W - 60, h: 96, dist: { left: 12, right: 0 } })
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    expect(beside.length).toBeGreaterThan(0)
    for (const l of beside) {
      expect(l.xPx).toBe(CONTENT_X)
      expect(l.segs.filter(s => s.text === 'tail')).toHaveLength(1)
      expect(rightOf(l)).toBeLessThanOrEqual(box.xPx - 12 + 0.5)
    }
  })

  it('a float across the whole column leaves no line over it', async () => {
    const { box, tail } = await laidOut({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 0, y: 24, w: CONTENT_W, h: 96 })
    for (const l of tail) expect(overlaps(l, box.yPx, box.yPx + box.heightPx)).toBe(false)
  })

  it('an empty paragraph beside a float moves below it too', async () => {
    // the anchor paragraph holds only the picture, so it and the empty paragraphs after it fall beside the picture
    for (const wrap of ['<wp:wrapTopAndBottom/>', '<wp:wrapSquare wrapText="bothSides"/>']) {
      const doc = await docWith({ wrap, x: 0, y: 0, w: CONTENT_W, h: 96, tailWords: 0, after: '<w:p/><w:p/><w:p><w:r><w:t>end</w:t></w:r></w:p>' })
      const page = layoutDocx(doc, measureFixed)[0]
      const box = page.images[0]
      const afterAnchor = page.lines.filter(l => l.yPx >= box.yPx - 1 && !l.segs.some(s => s.text === 'lead'))
      expect(afterAnchor.length).toBeGreaterThanOrEqual(3)
      for (const l of afterAnchor) expect(overlaps(l, box.yPx, box.yPx + box.heightPx), `${wrap} line at ${l.yPx}`).toBe(false)
    }
  })
})

describe('both sides of a float in the middle of the column', () => {
  it('fill on the same line, left gap first, as Word 16.115 does', async () => {
    const { box, tail } = await laidOut({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 200, y: 0, w: 160, h: 160, dist: { left: 12, right: 12 } })
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    const rows = [...new Set(beside.map(l => l.yPx))]
    expect(rows.length).toBeGreaterThan(2)
    for (const y of rows) {
      const row = beside.filter(l => l.yPx === y)
      expect(row).toHaveLength(2)
      const [left, right] = row
      expect(rightOf(left)).toBeLessThanOrEqual(box.xPx - 12 + 0.5)
      expect(leftOf(right)).toBeCloseTo(box.xPx + box.widthPx + 12, 5)
    }
    // the next row starts one line below, not two
    expect(rows[1] - rows[0]).toBeCloseTo(beside[0].heightPx, 5)
  })

  it('skips a side too narrow for the next word and keeps reading order', async () => {
    // the right gap is 8 px: every row holds only its left piece
    const { box, tail } = await laidOut({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 200, y: 0, w: CONTENT_W - 200 - 20, h: 96, dist: { left: 12, right: 12 } })
    const beside = tail.filter(l => overlaps(l, box.yPx, box.yPx + box.heightPx))
    expect(beside.length).toBeGreaterThan(0)
    for (const l of beside) expect(rightOf(l)).toBeLessThanOrEqual(box.xPx - 12 + 0.5)
    expect(new Set(beside.map(l => l.yPx)).size).toBe(beside.length)
  })
})

const inlinePicture = (w: number, h: number) => `<w:r><w:drawing><wp:inline><wp:extent cx="${w * EMU_PER_PX}" cy="${h * EMU_PER_PX}"/><wp:docPr id="9" name="Inline"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="9" name="img"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${w * EMU_PER_PX}" cy="${h * EMU_PER_PX}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`

describe('review fixes', () => {
  it('an inline picture that starts a line goes to a gap it fits in, never over the float', async () => {
    // left gap 48 px, right gap 152 px; the 120 px picture fits only on the right
    const doc = await docWith({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 60, y: 0, w: 400, h: 200, dist: { left: 12, right: 12 }, tailWords: 0, after: `<w:p>${inlinePicture(120, 30)}<w:r><w:t>after</w:t></w:r></w:p>` })
    const page = layoutDocx(doc, measureFixed)[0]
    const float = page.images.find(i => i.floating)!
    const inline = page.images.find(i => !i.floating)!
    expect(inline.xPx + inline.widthPx <= float.xPx - 12 || inline.xPx >= float.xPx + float.widthPx + 12).toBe(true)
  })

  it('keeps the pieces of a row together when the row rolls onto the next page', async () => {
    // each row: six small words fill the 188 px left gap, and the right piece starts with a 36 pt word, so the right
    // piece is the taller one; four empty paragraphs put such a row where its left piece fits on page 1 and its right
    // piece does not
    const small = '<w:r><w:t xml:space="preserve">ab </w:t></w:r>'
    const words = Array.from({ length: 60 }, () => small.repeat(6) + '<w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t xml:space="preserve">BIG </w:t></w:r>').join('')
    const doc = await docWith({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 200, y: 0, w: 160, h: 1200, dist: { left: 12, right: 12 }, tailWords: 0, after: `${'<w:p/>'.repeat(4)}<w:p>${words}</w:p>` })
    const pages = layoutDocx(doc, measureFixed)
    expect(pages.length).toBeGreaterThan(1)
    const gapRight = CONTENT_X + 200 + 160 + 12
    for (const [p, page] of pages.entries()) {
      for (const line of page.lines) {
        if (Math.abs(line.xPx - gapRight) > 0.5) continue
        // a right piece always has its left piece beside it, on the same page
        expect(page.lines.some(other => other !== line && other.yPx === line.yPx && other.xPx < CONTENT_X + 200), `page ${p + 1}: right piece at ${line.yPx} alone`).toBe(true)
      }
    }
  })

  it('a right-to-left paragraph fills the right gap first', async () => {
    const doc = await docWith({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 200, y: 0, w: 160, h: 160, dist: { left: 12, right: 12 } })
    for (const block of doc.sections[0].blocks) if (block.kind === 'p') block.paragraph.bidi = true
    const page = layoutDocx(doc, measureFixed)[0]
    const box = page.images[0]
    const beside = page.lines.filter(l => l.segs.some(s => s.text === 'tail') && overlaps(l, box.yPx, box.yPx + box.heightPx))
    const row = beside.filter(l => l.yPx === beside[0].yPx)
    expect(row).toHaveLength(2)
    expect(row[0].xPx).toBeGreaterThan(box.xPx)
    expect(row[1].xPx).toBeLessThan(box.xPx)
  })

  it('a line that starts with a tab keeps clear of the float', async () => {
    const doc = await docWith({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 0, y: 0, w: 200, h: 200, dist: { left: 0, right: 12 }, tailWords: 0, after: '<w:p><w:r><w:tab/><w:t>tabbed</w:t></w:r></w:p>' })
    const page = layoutDocx(doc, measureFixed)[0]
    const box = page.images[0]
    const line = page.lines.find(l => l.segs.some(s => s.text === 'tabbed'))!
    expect(line.xPx).toBeGreaterThanOrEqual(box.xPx + box.widthPx + 12 - 0.5)
  })
})

describe('Codex review of #175', () => {
  // a float with a 48 px gap on its left and a 152 px gap on its right
  const twoGaps = { wrap: '<wp:wrapSquare wrapText="bothSides"/>', x: 60, y: 0, w: 400, h: 300, dist: { left: 12, right: 12 }, tailWords: 0 }

  it('an inline picture that wraps after text still goes to a gap it fits in', async () => {
    // 14 characters: 134.4 px, alone on the right; the 120 px picture after it wraps to the next row
    const doc = await docWith({ ...twoGaps, after: `<w:p><w:r><w:t>abcdefghijklmn</w:t></w:r>${inlinePicture(120, 20)}</w:p>` })
    const page = layoutDocx(doc, measureFixed)[0]
    const float = page.images.find(i => i.floating)!
    const inline = page.images.find(i => !i.floating)!
    expect(inline.xPx + inline.widthPx <= float.xPx - 12 || inline.xPx >= float.xPx + float.widthPx + 12).toBe(true)
  })

  it('a word with a soft hyphen breaks in a gap its first part fits, not below the float', async () => {
    // 20 characters (192 px) fit no gap whole; 'abcdefghij-' (105.6 px) fits the right one
    const doc = await docWith({ ...twoGaps, after: '<w:p><w:r><w:t>abcdefghij</w:t><w:softHyphen/><w:t>klmnopqrst</w:t></w:r></w:p>' })
    const page = layoutDocx(doc, measureFixed)[0]
    const float = page.images[0]
    const first = page.lines.find(l => l.segs.some(s => s.text.includes('abcdefghij')))!
    expect(first.yPx).toBeLessThan(float.yPx + float.heightPx)
    expect(first.xPx).toBeGreaterThanOrEqual(float.xPx + float.widthPx + 12 - 0.5)
  })
})
