/**
 * The document behind `measurements.json`: every kind of forced page break, each line labelled by its first word
 * (A1, B1, ...). `scripts/word-page-breaks/capture.ts` writes it for Word, and the fixture test lays out the same
 * bytes. `legacy` has no settings part (Word opens it in an older compatibility mode); `modern` declares
 * compatibilityMode 15, as Word 2013 and later save.
 */
import JSZip from 'jszip'

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
export const TOP_MARGIN_TWIPS = 1440
export type CompatMode = 'legacy' | 'modern'

const RPR = '<w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="24"/></w:rPr>'
const spacing = (before: number) => `<w:spacing w:before="${before}" w:after="0" w:line="240" w:lineRule="auto"/>`
const text = (s: string) => `<w:r>${RPR}<w:t xml:space="preserve">${s}</w:t></w:r>`
const PAGE_BREAK = `<w:r>${RPR}<w:br w:type="page"/></w:r>`
const PBB = '<w:pageBreakBefore/>'
/** A paragraph; `lead` goes first in w:pPr (w:pStyle, w:pageBreakBefore), `tail` after w:rPr (w:sectPr). */
const para = (body: string, { lead = '', before = 0, tail = '' } = {}) =>
  `<w:p><w:pPr>${lead}${spacing(before)}${RPR}${tail}</w:pPr>${body}</w:p>`
const PG = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
const cell = (width: number, body: string) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${body}</w:tc>`

const firstTable = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr>${
  cell(5000, para(text('G1 cell paragraph with pageBreakBefore'), { lead: PBB }) + para(text('G2 cell second') + PAGE_BREAK + text('G3 cell after br')))
}</w:tr></w:tbl>`
const row = (a: string, b: string) => `<w:tr>${cell(4000, a)}${cell(4000, b)}</w:tr>`
const secondTable = `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>${[
  row(para(text('T1 r1c1')), para(text('T1 r1c2'))),
  row(para(text('T2 r2c1 pbb'), { lead: PBB }), para(text('T2 r2c2'))),
  row(para(text('T3 r3c1')), para(text('T3 r3c2 pbb'), { lead: PBB })),
  row(para(text('T4 r4c1')), para(text('T4 r4c2 first para')) + para(text('T4 r4c2 second para pbb'), { lead: PBB })),
].join('')}</w:tbl>`

const BODY = [
  para(text('A1 first paragraph has pageBreakBefore'), { lead: PBB }),
  para(text('A2 plain')),
  para(text('B1 pageBreakBefore with 36pt before'), { lead: PBB, before: 720 }),
  para(text('C1 text then break') + PAGE_BREAK + text('C2 after break same paragraph'), { before: 720 }),
  para(text('C3 next paragraph 36pt before'), { before: 720 }),
  para(text('D0 last line before a break-only paragraph')),
  para(PAGE_BREAK),
  para(text('D1 after break-only paragraph, 36pt before'), { before: 720 }),
  para(PAGE_BREAK),
  para(text('E1 pageBreakBefore right after break-only paragraph'), { lead: PBB }),
  para(text('F1 styled Chap paragraph'), { lead: '<w:pStyle w:val="Chap"/>' }),
  para(text('G0 before table')),
  firstTable,
  para(text('G4 after table')),
  secondTable,
  para(text('T5 after second table')),
  para(text('H0 last paragraph of section 1'), { tail: `<w:sectPr><w:type w:val="nextPage"/>${PG}</w:sectPr>` }),
  para(text('H1 first paragraph of section 2 with pageBreakBefore'), { lead: PBB }),
  para(text('J0 section 2 ends with a break') + PAGE_BREAK, { tail: `<w:sectPr><w:type w:val="nextPage"/>${PG}</w:sectPr>` }),
  para(text('J1 first paragraph of section 3')),
  para(text('I1 end, the document ends with a break') + PAGE_BREAK),
].join('')

const DOCUMENT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${BODY}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Chap"><w:name w:val="Chap"/><w:basedOn w:val="Normal"/><w:pPr><w:pageBreakBefore/></w:pPr></w:style></w:styles>`
const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** The fixture .docx in the given compatibility mode. */
export async function pageBreakDocx(mode: CompatMode): Promise<Uint8Array> {
  const modern = mode === 'modern'
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/>${modern ? `<Override PartName="/word/settings.xml" ContentType="${CT}.settings+xml"/>` : ''}</Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/>${modern ? `<Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/>` : ''}</Relationships>`)
  zip.file('word/document.xml', DOCUMENT)
  zip.file('word/styles.xml', STYLES)
  if (modern) zip.file('word/settings.xml', SETTINGS)
  return zip.generateAsync({ type: 'uint8array' })
}
