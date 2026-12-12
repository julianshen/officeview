/**
 * The documents behind `measurements.json`: one floating picture per document, with text that wraps around it in
 * every wrap mode and side Word offers. Each word of the text is a numbered token (w001, w002, ...), so each line Word
 * prints is identified by its first token. `scripts/word-float-wrap/capture.ts` writes the documents for Word, and the
 * fixture test lays out the same bytes. Every document declares compatibilityMode 15, as Word 2013 and later save.
 */
import JSZip from 'jszip'

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
/** Page margins: 1 inch on every side of a Letter page, so the text column is 468 pt wide starting 72 pt in. */
export const MARGIN_PT = 72
export const COLUMN_WIDTH_PT = 468
const EMU_PER_PT = 12700

/** The anchor's wrap element and the picture's place, all in pt. */
export interface FloatCase {
  name: string
  /** wp:wrapSquare / wp:wrapTight / wp:wrapTopAndBottom. */
  wrap: 'square' | 'tight' | 'topAndBottom'
  /** wrapText on square and tight; Word writes bothSides by default. */
  side?: 'bothSides' | 'left' | 'right' | 'largest'
  /** Horizontal offset from the column's left edge. */
  xPt: number
  /** Vertical offset from the top of the anchor paragraph. */
  yPt: number
  widthPt: number
  heightPt: number
  /** distL/distR/distT/distB on the anchor; Word's defaults are 9 pt left and right, 0 pt top and bottom. */
  dist?: { left?: number; right?: number; top?: number; bottom?: number }
}

const DEFAULT_DIST = { left: 9, right: 9, top: 0, bottom: 0 }

export const FLOAT_CASES: FloatCase[] = [
  { name: 'square-right', wrap: 'square', xPt: 324, yPt: 36, widthPt: 144, heightPt: 108 },
  { name: 'square-left', wrap: 'square', xPt: 0, yPt: 0, widthPt: 144, heightPt: 108 },
  { name: 'square-middle', wrap: 'square', xPt: 162, yPt: 0, widthPt: 144, heightPt: 108 },
  { name: 'side-left', wrap: 'square', side: 'left', xPt: 162, yPt: 0, widthPt: 144, heightPt: 108 },
  { name: 'side-right', wrap: 'square', side: 'right', xPt: 162, yPt: 0, widthPt: 144, heightPt: 108 },
  { name: 'side-largest', wrap: 'square', side: 'largest', xPt: 100, yPt: 0, widthPt: 144, heightPt: 108 },
  { name: 'tight-right', wrap: 'tight', xPt: 324, yPt: 0, widthPt: 144, heightPt: 108 },
  { name: 'top-bottom', wrap: 'topAndBottom', xPt: 162, yPt: 36, widthPt: 144, heightPt: 72 },
  { name: 'top-bottom-dist', wrap: 'topAndBottom', xPt: 162, yPt: 36, widthPt: 144, heightPt: 72, dist: { top: 18, bottom: 18 } },
  { name: 'square-dist', wrap: 'square', xPt: 324, yPt: 36, widthPt: 144, heightPt: 72, dist: { left: 36, top: 18, bottom: 18 } },
  // narrow gaps beside the picture: does Word still put text there?
  { name: 'gap-18', wrap: 'square', xPt: 27, yPt: 0, widthPt: 441, heightPt: 72 },
  { name: 'gap-36', wrap: 'square', xPt: 45, yPt: 0, widthPt: 423, heightPt: 72 },
  { name: 'gap-54', wrap: 'square', xPt: 63, yPt: 0, widthPt: 405, heightPt: 72 },
  { name: 'gap-72', wrap: 'square', xPt: 81, yPt: 0, widthPt: 387, heightPt: 72 },
  { name: 'gap-both-60', wrap: 'square', xPt: 69, yPt: 0, widthPt: 330, heightPt: 72 },
]

const RPR = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr>'
const PPR = `<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${RPR}</w:pPr>`
const tokens = (from: number, count: number) => Array.from({ length: count }, (_, i) => `w${String(from + i).padStart(3, '0')}`).join(' ')
const text = (s: string) => `<w:r>${RPR}<w:t xml:space="preserve">${s}</w:t></w:r>`
const emu = (pt: number) => Math.round(pt * EMU_PER_PT)

function anchor(c: FloatCase, id: number): string {
  const d = { ...DEFAULT_DIST, ...c.dist }
  const side = c.side ?? 'bothSides'
  const wrap = c.wrap === 'square'
    ? `<wp:wrapSquare wrapText="${side}"/>`
    : c.wrap === 'tight'
      ? `<wp:wrapTight wrapText="${side}"><wp:wrapPolygon edited="0"><wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/></wp:wrapPolygon></wp:wrapTight>`
      : '<wp:wrapTopAndBottom/>'
  const cx = emu(c.widthPt)
  const cy = emu(c.heightPt)
  return `<w:r>${RPR}<w:drawing><wp:anchor distT="${emu(d.top)}" distB="${emu(d.bottom)}" distL="${emu(d.left)}" distR="${emu(d.right)}" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">`
    + '<wp:simplePos x="0" y="0"/>'
    + `<wp:positionH relativeFrom="column"><wp:posOffset>${emu(c.xPt)}</wp:posOffset></wp:positionH>`
    + `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${emu(c.yPt)}</wp:posOffset></wp:positionV>`
    + `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>${wrap}`
    + `<wp:docPr id="${id}" name="Picture ${id}"/>`
    + '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
    + '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic>'
    + '<pic:nvPicPr><pic:cNvPr id="1" name="float.png"/><pic:cNvPicPr/></pic:nvPicPr>'
    + '<pic:blipFill><a:blip r:embed="rIdImg"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
    + `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>`
    + '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
}

const PG = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const NS = `xmlns:w="${W_NS}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`

/**
 * One case's page: a lead paragraph, the anchor paragraph with the picture and enough text to pass it, a tail. Every
 * case but the last ends its own section, so each starts a new page.
 */
function body(c: FloatCase, index: number, last: boolean): string {
  const ppr = last ? PPR : PPR.replace('</w:pPr>', `<w:sectPr><w:type w:val="nextPage"/>${PG}</w:sectPr></w:pPr>`)
  return `<w:p>${PPR}${text(tokens(1, 12))}</w:p>`
    + `<w:p>${PPR}${anchor(c, index + 1)}${text(tokens(101, 150))}</w:p>`
    + `<w:p>${ppr}${text(tokens(301, 30))}</w:p>`
}

const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`

/** A 4×4 opaque grey PNG (the picture's pixels don't matter, only its box). */
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAQAAAAECAYAAACp8Z5+AAAABmJLR0QA/wD/AP+gvaeTAAAAFUlEQVQImWPs6Oj4z4AEmBjQAGEBAKpEAp/VofMxAAAAAElFTkSuQmCC'), ch => ch.charCodeAt(0))

/** The fixture .docx: every case, in FLOAT_CASES order, case N on page N. */
export async function floatWrapDocx(cases: FloatCase[] = FLOAT_CASES): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/><Override PartName="/word/settings.xml" ContentType="${CT}.settings+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="rIdImg" Type="${REL}/image" Target="media/float.png"/></Relationships>`)
  zip.file('word/media/float.png', PNG)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${cases.map((c, i) => body(c, i, i === cases.length - 1)).join('')}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`)
  zip.file('word/settings.xml', SETTINGS)
  return zip.generateAsync({ type: 'uint8array' })
}
