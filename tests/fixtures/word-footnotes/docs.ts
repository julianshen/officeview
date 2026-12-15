/**
 * The document behind `measurements.json`: pages of single-line body paragraphs with footnotes, to see where Word
 * breaks the body to make room for them and where it puts them. Each case starts a page; a body line is labelled by
 * its first word (B01, B02, ...) and a footnote line by `n` + the case and the line (nB1). The fixture test lays out
 * the same bytes. Body text is 12 pt Times New Roman, footnote text 10 pt, both single spaced with no space around
 * paragraphs; widow control is off, so only the footnotes move the breaks.
 */
import JSZip from 'jszip'

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

const font = (halfPoints: number) => `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="${halfPoints}"/>`
const BODY_RPR = `<w:rPr>${font(24)}</w:rPr>`
const NOTE_RPR = `<w:rPr>${font(20)}</w:rPr>`
const PPR_REST = '<w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
const text = (s: string, rpr = BODY_RPR) => `<w:r>${rpr}<w:t xml:space="preserve">${s}</w:t></w:r>`
const BR = (rpr: string) => `<w:r>${rpr}<w:br/></w:r>`
const ref = (id: number) => `<w:r><w:rPr>${font(24)}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
const para = (body: string, pageBreakBefore = false) => `<w:p><w:pPr>${pageBreakBefore ? '<w:pageBreakBefore/>' : ''}${PPR_REST}${BODY_RPR}</w:pPr>${body}</w:p>`
const label = (letter: string, i: number) => `${letter}${String(i).padStart(2, '0')}`

/** A case: `lines` single-line body paragraphs, with footnotes of `noteLines` lines referenced from body lines (1-based). */
export interface FootnoteCase {
  letter: string
  lines: number
  /** Body line (1-based) → the number of lines in the footnote referenced at its end. */
  notes: Record<number, number>
  /** Body line (1-based) → the number of lines in a second footnote referenced from the same line (labelled `m`). */
  second?: Record<number, number>
  /** Body lines (1-based, inclusive) joined into one paragraph by line breaks. */
  joined?: [number, number]
  /** The footnote text size in half-points (default 20). */
  noteHalfPoints?: number
  /** Body lines (1-based) that are one-cell table rows instead of paragraphs. */
  tableLines?: number[]
}

export const CASES: FootnoteCase[] = [
  // no footnote: the lines a page holds
  { letter: 'A', lines: 50, notes: {} },
  // one 1-line footnote from the first line: the room a footnote takes
  { letter: 'B', lines: 50, notes: { 1: 1 } },
  // a 3-line footnote
  { letter: 'C', lines: 50, notes: { 1: 3 } },
  // two 1-line footnotes
  { letter: 'D', lines: 50, notes: { 1: 1, 2: 1 } },
  // a 1-line footnote referenced from one of the last lines of the page
  { letter: 'E', lines: 50, notes: { 43: 1 } },
  { letter: 'F', lines: 50, notes: { 44: 1 } },
  { letter: 'G', lines: 50, notes: { 45: 1 } },
  { letter: 'H', lines: 50, notes: { 46: 1 } },
  // a footnote longer than the room left below its reference
  { letter: 'I', lines: 50, notes: { 30: 30 } },
  // a 10-line footnote referenced near the bottom
  { letter: 'J', lines: 50, notes: { 44: 10 } },
  // a 5-line paragraph near the bottom, with a 2-line footnote referenced from its fourth line
  { letter: 'K', lines: 50, notes: { 44: 2 }, joined: [41, 45] },
  // a short page: where the footnote sits when the body ends early
  { letter: 'L', lines: 3, notes: { 2: 1 } },
  // a footnote taller than a page's whole note room, referenced from the first line
  { letter: 'M', lines: 20, notes: { 1: 70 } },
  // a 10-line footnote referenced from the last line that leaves room for one footnote line
  { letter: 'N', lines: 50, notes: { 45: 10 } },
  // two footnotes referenced from neighbouring lines, with no room left for the second
  { letter: 'O', lines: 50, notes: { 40: 5, 41: 5 } },
  // the same, with room for part of the second
  { letter: 'P', lines: 50, notes: { 40: 3, 41: 5 } },
  // a footnote longer than two pages' note room
  { letter: 'Q', lines: 20, notes: { 1: 130 } },
  // a page that continues a footnote and has a footnote of its own
  { letter: 'R', lines: 50, notes: { 30: 30, 40: 1 } },
  // a continued footnote on a page that the body fills
  { letter: 'S', lines: 80, notes: { 30: 30 } },
  // a split footnote whose lines are taller than a body line: room for a body line is left under it
  { letter: 'T', lines: 50, notes: { 28: 12 }, noteHalfPoints: 40 },
  // two footnotes referenced from one line, with room for one line of one of them
  { letter: 'U', lines: 50, notes: { 45: 1 }, second: { 45: 1 } },
  // two 3-line footnotes referenced from one line, with room for two footnote lines
  { letter: 'V', lines: 50, notes: { 44: 3 }, second: { 44: 3 } },
  // a table row near the bottom, without and with a footnote referenced from it
  { letter: 'X', lines: 50, notes: {}, tableLines: [45] },
  { letter: 'Y', lines: 50, notes: { 45: 1 }, tableLines: [45] },
  // the document ends with a footnote longer than the room left on its page
  { letter: 'Z', lines: 3, notes: { 1: 120 } },
]

/** The body line labels of a case, in order (a joined paragraph's lines are separate labels on separate lines). */
export const bodyLabels = (c: FootnoteCase) => Array.from({ length: c.lines }, (_, i) => label(c.letter, i + 1))
/** The footnote line labels of the footnote referenced from body line `line` of a case. */
export const noteLabels = (c: FootnoteCase, line: number) => Array.from({ length: c.notes[line] }, (_, i) => `n${label(c.letter, line)}.${String(i + 1).padStart(2, '0')}`)
/** The footnote line labels of the second footnote referenced from body line `line` of a case. */
export const secondNoteLabels = (c: FootnoteCase, line: number) => Array.from({ length: c.second?.[line] ?? 0 }, (_, i) => `m${label(c.letter, line)}.${String(i + 1).padStart(2, '0')}`)

function build() {
  let nextId = 1
  const body: string[] = []
  const notes: string[] = []
  for (const c of CASES) {
    const size = c.noteHalfPoints ?? 20
    const noteRpr = `<w:rPr>${font(size)}</w:rPr>`
    const addNote = (labels: string[]) => {
      const id = nextId++
      const lines = labels.map((l) => text(` ${l} footnote line`, noteRpr))
      notes.push(`<w:footnote w:id="${id}"><w:p><w:pPr>${PPR_REST}${noteRpr}</w:pPr><w:r><w:rPr>${font(size)}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${lines.join(BR(noteRpr))}</w:p></w:footnote>`)
      return ref(id)
    }
    const lineBody = (i: number) => {
      let out = text(`${label(c.letter, i)} body line`)
      if (c.notes[i] !== undefined) out += addNote(noteLabels(c, i))
      if (c.second?.[i] !== undefined) out += addNote(secondNoteLabels(c, i))
      return out
    }
    const row = (inner: string) => `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${para(inner)}</w:tc></w:tr></w:tbl>`
    for (let i = 1; i <= c.lines; i++) {
      if (c.joined && i === c.joined[0]) {
        const parts: string[] = []
        for (let j = c.joined[0]; j <= c.joined[1]; j++) parts.push(lineBody(j))
        body.push(para(parts.join(BR(BODY_RPR)), i === 1))
        i = c.joined[1]
      } else if (c.tableLines?.includes(i)) body.push(row(lineBody(i)))
      else body.push(para(lineBody(i), i === 1))
    }
  }
  return { body: body.join(''), notes: notes.join('') }
}

const PG = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'
/** The separator notes; `halfPoints` is their paragraphs' font size. */
const separators = (halfPoints: number) => {
  const rpr = `<w:rPr>${font(halfPoints)}</w:rPr>`
  const note = (type: string, id: number, mark: string) => `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${rpr}</w:pPr><w:r>${rpr}<w:${mark}/></w:r></w:p></w:footnote>`
  return note('separator', -1, 'separator') + note('continuationSeparator', 0, 'continuationSeparator')
}
const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}"><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** The fixture .docx. `separatorHalfPoints` is the separator paragraphs' font size: 24, or 48 for the `separator48` capture. */
export async function footnoteDocx(separatorHalfPoints: 24 | 48 = 24): Promise<Uint8Array> {
  const { body, notes } = build()
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${CT}.settings+xml"/><Override PartName="/word/footnotes.xml" ContentType="${CT}.footnotes+xml"/></Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="rId3" Type="${REL}/footnotes" Target="footnotes.xml"/></Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}"><w:body>${body}<w:sectPr>${PG}</w:sectPr></w:body></w:document>`)
  zip.file('word/styles.xml', STYLES)
  zip.file('word/settings.xml', SETTINGS)
  zip.file('word/footnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}">${separators(separatorHalfPoints)}${notes}</w:footnotes>`)
  return zip.generateAsync({ type: 'uint8array' })
}
