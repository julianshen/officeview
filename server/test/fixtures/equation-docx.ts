/** A one-paragraph Word document holding one equation (its linear text carries the marker `QXZ`). */
import JSZip from 'jszip'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
const ROOT_RELS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
/** The linear text of this equation is `a/b`-like; the marker is a letter run no other text on the page has. */
const EQUATION = `<m:oMath><m:f><m:num>${mr('QXZ')}</m:num><m:den>${mr('c')}</m:den></m:f></m:oMath>`

export async function equationDocx(): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body><w:p><w:r><w:t xml:space="preserve">Area </w:t></w:r>${EQUATION}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
  return zip.generateAsync({ type: 'uint8array' })
}


/** The same document with an equation the math package refuses (a matrix one row past its 100-row limit). */
export async function refusedEquationDocx(): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  const matrix = `<m:oMath><m:m>${`<m:mr><m:e>${mr('x')}</m:e></m:mr>`.repeat(101)}</m:m></m:oMath>`
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body><w:p><w:r><w:t xml:space="preserve">Matrix </w:t></w:r>${matrix}</w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
  return zip.generateAsync({ type: 'uint8array' })
}

/** QXZ+a+b+…+z: one long row with a break opportunity at every operator. */
export const WRAPPED_TEXT = `QXZ+${'abcdefghijklmnopqrstuvwxyz'.split('').join('+')}`
/**
 * A display equation (`m:oMathPara`) too wide for its 2-inch content width, so the math package breaks it onto
 * several lines. `filler` one-line paragraphs come first, on a page `pageTwips` tall (1-inch margins), so a caller
 * can push the equation's lines across a page break.
 */
export async function wrappedEquationDocx(o: { filler?: number; pageTwips?: number } = {}): Promise<Uint8Array> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  const filler = Array.from({ length: o.filler ?? 0 }, (_, i) => `<w:p><w:r><w:t>Line ${i + 1}</w:t></w:r></w:p>`).join('')
  const sect = `<w:sectPr><w:pgSz w:w="${2880 + 2880}" w:h="${o.pageTwips ?? 15840}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr>`
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${filler}<w:p><m:oMathPara><m:oMath>${mr(WRAPPED_TEXT)}</m:oMath></m:oMathPara></w:p>${sect}</w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
  return zip.generateAsync({ type: 'uint8array' })
}
