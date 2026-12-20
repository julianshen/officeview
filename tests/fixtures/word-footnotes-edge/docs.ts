/**
 * The documents behind `measurements.json`: edge cases of the footnote and endnote flow parked by PRs #188 and #193
 * (docs/superpowers/specs/2026-12-18-footnote-parked-design.md). They are built like tests/fixtures/word-footnotes:
 * single-line body paragraphs of 12 pt Times New Roman labelled by their first word (C01, C02, ...), footnote lines of
 * 10 pt labelled `n` + the reference line + the note line (nC25.01), endnote lines labelled `e` the same way; single
 * spacing, no space around paragraphs, widow control off. A case is one or more sections; its first section starts a
 * new page, so cases don't affect each other. Body lines are numbered across a case's sections.
 */
import JSZip from 'jszip'

export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const font = (halfPoints: number) => `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="${halfPoints}"/>`
const BODY_RPR = `<w:rPr>${font(24)}</w:rPr>`
const NOTE_RPR = `<w:rPr>${font(20)}</w:rPr>`
const PPR_REST = '<w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
const text = (s: string, rpr = BODY_RPR) => `<w:r>${rpr}<w:t xml:space="preserve">${s}</w:t></w:r>`
const BR = (rpr: string) => `<w:r>${rpr}<w:br/></w:r>`
const label = (letter: string, i: number) => `${letter}${String(i).padStart(2, '0')}`
const noteLabel = (kind: 'n' | 'e', letter: string, line: number, i: number) => `${kind}${label(letter, line)}.${String(i).padStart(2, '0')}`

export interface EdgeSection {
  /** How the section starts; the case's first section always starts a new page. */
  start: 'nextPage' | 'continuous'
  lines: number
  /** Body line (1-based, counted across the case) → footnote line count. */
  notes?: Record<number, number>
  /** Body line → endnote line count (labelled `e`). */
  endnotes?: Record<number, number>
  /** Bottom margin in twips (default 1440). */
  bottomTwips?: number
  /** Lines in the default header (12 pt; 0 or absent = none). */
  headerLines?: number
  /** A title page whose first-page header has this many lines. */
  titlePgHeaderLines?: number
  /**
   * Body line → a one-line footnote whose line is this many pt tall (exact line spacing): a note unit taller than
   * some pages' note room, labelled like the first line of a footnote.
   */
  tallNotes?: Record<number, number>
  /** Body line → the footnote there ends with a second paragraph: one line this many pt tall (exact line spacing). */
  noteTails?: Record<number, number>
}
export interface EdgeCase { letter: string; sections: EdgeSection[] }
export type EdgeDoc = 'main' | 'title-one' | 'title-default' | 'endnote-fit' | 'endnote-over' | 'contsep'

// Letter pages (792 pt) with 1 in margins: 648 pt of room, 46 body lines of 13.8 pt; a header line is 13.8 pt from
// 36 pt down. Sizes were checked with a probe of our layout; the comments say what each case puts on a page boundary.
export const DOCS: Record<EdgeDoc, EdgeCase[]> = {
  main: [
    // Item 3: the first section's 40 lines end at 624 pt, under a 1-line note; then a continuous section raises the
    // bottom by 1 in (to 648 pt) on the same page, with a 3-line note of its own. The first note no longer fits
    // below the body under the raised bottom.
    { letter: 'C', sections: [
      { start: 'nextPage', lines: 40, notes: { 25: 1 } },
      { start: 'continuous', lines: 10, notes: { 45: 3 }, bottomTwips: 2880 },
    ] },
    // Item 4: under a 20-line header the first section has 408 pt of room, too little for the 560 pt note line from
    // line 5. The next section's margins leave 648 pt, but its 12-line header leaves 518 pt, also too little. Judged
    // by the next section's margins, the line waits for it; the 1-line note from line 10 waits behind it.
    { letter: 'H', sections: [
      { start: 'nextPage', lines: 30, headerLines: 20, tallNotes: { 5: 560 }, notes: { 10: 1 } },
      { start: 'nextPage', lines: 20, headerLines: 12, notes: { 35: 1 } },
    ] },
  ],
  // Item 5a: a title page whose 10-line first-page header leaves 546 pt, too little for the 580 pt note line from
  // line 10; the section's later pages have the margins' 648 pt, and the next section (a 4 in bottom margin) 432 pt.
  'title-one': [
    { letter: 'T', sections: [
      { start: 'nextPage', lines: 20, titlePgHeaderLines: 10, tallNotes: { 10: 580 }, notes: { 15: 1 } },
      { start: 'nextPage', lines: 10, bottomTwips: 5760 },
    ] },
  ],
  // Item 5b: a title page whose 2-line first-page header fits the margin (648 pt of room), while the 8-line default
  // header of the later pages leaves 574 pt: the 600 pt note line from line 10 fits no page after the first.
  'title-default': [
    { letter: 'U', sections: [{ start: 'nextPage', lines: 60, headerLines: 8, titlePgHeaderLines: 2, tallNotes: { 10: 600 }, notes: { 20: 1 } }] },
  ],
  // Item 1, control: a 3-line endnote fits between the body (ending at 624 pt) and the 2-line footnote.
  'endnote-fit': [
    { letter: 'E', sections: [{ start: 'nextPage', lines: 40, notes: { 5: 2 }, endnotes: { 10: 3 } }] },
  ],
  // Item 1: the same page, with endnotes of 3 and 20 lines: they don't fit above the footnote and continue on a new
  // page.
  'endnote-over': [
    { letter: 'F', sections: [{ start: 'nextPage', lines: 40, notes: { 5: 2 }, endnotes: { 10: 3, 20: 20 } }] },
  ],
  // Item 2a (written with a 48 pt continuation separator): a 1-line note from line 31 that ends with a 600 pt line. The
  // tall line fits a page under the 13.8 pt normal separator, but not under the continuation separator, so continued
  // on the next page it is dropped; with its reference line moved to the next page, the whole note fits there.
  contsep: [
    { letter: 'S', sections: [{ start: 'nextPage', lines: 50, notes: { 31: 1, 32: 1 }, noteTails: { 31: 600 } }] },
  ],
}

/** The body line labels of a case, in order. */
export const bodyLabels = (c: EdgeCase) => {
  const total = c.sections.reduce((sum, s) => sum + s.lines, 0)
  return Array.from({ length: total }, (_, i) => label(c.letter, i + 1))
}
/** The footnote (`n`) and endnote (`e`) line labels of a case, without its tall notes. */
export const noteLabels = (c: EdgeCase, kind: 'n' | 'e') => c.sections.flatMap(s =>
  Object.entries((kind === 'n' ? s.notes : s.endnotes) ?? {}).flatMap(([line, count]) =>
    Array.from({ length: count }, (_, i) => noteLabel(kind, c.letter, Number(line), i + 1))))
/** The labels of a case's tall note lines (tall notes, and the tall last lines of notes). */
export const tallNoteLabels = (c: EdgeCase) => c.sections.flatMap(s => [
  ...Object.keys(s.tallNotes ?? {}).map(line => noteLabel('n', c.letter, Number(line), 1)),
  ...Object.keys(s.noteTails ?? {}).map(line => noteLabel('n', c.letter, Number(line), (s.notes?.[Number(line)] ?? 0) + 1)),
])

const PG_SIZE = '<w:pgSz w:w="12240" w:h="15840"/>'
const pgMar = (bottom = 1440) => `<w:pgMar w:top="1440" w:right="1440" w:bottom="${bottom}" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>`
const SETTINGS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="${W_NS}"><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:endnotePr><w:endnote w:id="-1"/><w:endnote w:id="0"/></w:endnotePr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`
const STYLES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`
const CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

/** The separator notes of a footnotes or endnotes part; `contsepHalfPoints` sizes the continuation separator. */
const separators = (tag: 'footnote' | 'endnote', contsepHalfPoints: number) => {
  const note = (type: string, id: number, mark: string, halfPoints: number) => {
    const rpr = `<w:rPr>${font(halfPoints)}</w:rPr>`
    return `<w:${tag} w:type="${type}" w:id="${id}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>${rpr}</w:pPr><w:r>${rpr}<w:${mark}/></w:r></w:p></w:${tag}>`
  }
  return note('separator', -1, 'separator', 24) + note('continuationSeparator', 0, 'continuationSeparator', contsepHalfPoints)
}

interface Built { body: string; footnotes: string; endnotes: string; headers: string[] }

function build(cases: EdgeCase[]): Built {
  let nextFootnote = 1
  let nextEndnote = 1
  const body: string[] = []
  const footnotes: string[] = []
  const endnotes: string[] = []
  const headers: string[] = []
  const addHeader = (lines: number, what: string) => {
    const paras = Array.from({ length: lines }, (_, i) => `<w:p><w:pPr>${PPR_REST}${BODY_RPR}</w:pPr>${text(`${what} header line ${i + 1}`)}</w:p>`)
    headers.push(paras.length > 0 ? paras.join('') : `<w:p><w:pPr>${PPR_REST}${BODY_RPR}</w:pPr></w:p>`)
    return `rIdH${headers.length}`
  }
  /** A note of `labels` lines; with `exactPt`, its one line is that tall (exact line spacing). */
  const addNote = (kind: 'n' | 'e', labels: string[], exactPt?: number, tail?: { label: string; pt: number }) => {
    const tag = kind === 'n' ? 'footnote' : 'endnote'
    const id = kind === 'n' ? nextFootnote++ : nextEndnote++
    const lines = labels.map(l => text(` ${l} ${tag} line`, NOTE_RPR))
    const exact = (pt: number) => `<w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="${pt * 20}" w:lineRule="exact"/>`
    const ppr = exactPt === undefined ? PPR_REST : exact(exactPt)
    const tailXml = tail ? `<w:p><w:pPr>${exact(tail.pt)}${NOTE_RPR}</w:pPr>${text(` ${tail.label} ${tag} line`, NOTE_RPR)}</w:p>` : ''
    const xml = `<w:${tag} w:id="${id}"><w:p><w:pPr>${ppr}${NOTE_RPR}</w:pPr><w:r><w:rPr>${font(20)}<w:vertAlign w:val="superscript"/></w:rPr><w:${tag}Ref/></w:r>${lines.join(BR(NOTE_RPR))}</w:p>${tailXml}</w:${tag}>`
    ;(kind === 'n' ? footnotes : endnotes).push(xml)
    return `<w:r><w:rPr>${font(24)}<w:vertAlign w:val="superscript"/></w:rPr><w:${tag}Reference w:id="${id}"/></w:r>`
  }
  /** The sectPr that ends `s`, which is case `letter`'s `index`th section. */
  const sectPr = (s: EdgeSection, index: number) => {
    let refs = ''
    // every section names its default header (an empty one without lines), so none inherits the one before it
    refs += `<w:headerReference w:type="default" r:id="${addHeader(s.headerLines ?? 0, 'default')}"/>`
    if (s.titlePgHeaderLines !== undefined) refs += `<w:headerReference w:type="first" r:id="${addHeader(s.titlePgHeaderLines, 'first')}"/>`
    const type = index === 0 ? 'nextPage' : s.start
    return `<w:sectPr>${refs}<w:type w:val="${type}"/>${PG_SIZE}${pgMar(s.bottomTwips)}${s.titlePgHeaderLines !== undefined ? '<w:titlePg/>' : ''}</w:sectPr>`
  }
  const sectionEnds: string[] = []
  cases.forEach((c, ci) => {
    let line = 0
    c.sections.forEach((s, si) => {
      for (let k = 0; k < s.lines; k++) {
        line++
        let runs = text(`${label(c.letter, line)} body line`)
        if (s.notes?.[line] !== undefined) {
          const count = s.notes[line]
          const tailPt = s.noteTails?.[line]
          runs += addNote('n', Array.from({ length: count }, (_, i) => noteLabel('n', c.letter, line, i + 1)), undefined, tailPt === undefined ? undefined : { label: noteLabel('n', c.letter, line, count + 1), pt: tailPt })
        }
        if (s.tallNotes?.[line] !== undefined) runs += addNote('n', [noteLabel('n', c.letter, line, 1)], s.tallNotes[line])
        if (s.endnotes?.[line] !== undefined) runs += addNote('e', Array.from({ length: s.endnotes[line] }, (_, i) => noteLabel('e', c.letter, line, i + 1)))
        const last = k === s.lines - 1
        const isFinal = last && ci === cases.length - 1 && si === c.sections.length - 1
        // A section ends with the sectPr in its last paragraph; the document's last section's sectPr is the body's.
        const end = last && !isFinal ? sectPr(s, si) : ''
        if (isFinal) sectionEnds.push(sectPr(s, si))
        body.push(`<w:p><w:pPr>${PPR_REST}${BODY_RPR}${end}</w:pPr>${runs}</w:p>`)
      }
    })
  })
  return { body: body.join('') + sectionEnds.join(''), footnotes: footnotes.join(''), endnotes: endnotes.join(''), headers }
}

/** The package for `built`'s parts. */
async function pack(built: Built, contsepHalfPoints: number): Promise<Uint8Array> {
  const zip = new JSZip()
  const headerOverrides = built.headers.map((_, i) => `<Override PartName="/word/header${i + 1}.xml" ContentType="${CT}.header+xml"/>`).join('')
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${CT}.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${CT}.styles+xml"/><Override PartName="/word/settings.xml" ContentType="${CT}.settings+xml"/><Override PartName="/word/footnotes.xml" ContentType="${CT}.footnotes+xml"/><Override PartName="/word/endnotes.xml" ContentType="${CT}.endnotes+xml"/>${headerOverrides}</Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  const headerRels = built.headers.map((_, i) => `<Relationship Id="rIdH${i + 1}" Type="${REL}/header" Target="header${i + 1}.xml"/>`).join('')
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}/settings" Target="settings.xml"/><Relationship Id="rId3" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rId4" Type="${REL}/endnotes" Target="endnotes.xml"/>${headerRels}</Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:body>${built.body}</w:body></w:document>`)
  built.headers.forEach((h, i) => zip.file(`word/header${i + 1}.xml`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="${W_NS}">${h}</w:hdr>`))
  zip.file('word/styles.xml', STYLES)
  zip.file('word/settings.xml', SETTINGS)
  zip.file('word/footnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}">${separators('footnote', contsepHalfPoints)}${built.footnotes}</w:footnotes>`)
  zip.file('word/endnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="${W_NS}">${separators('endnote', 24)}${built.endnotes}</w:endnotes>`)
  return zip.generateAsync({ type: 'uint8array' })
}

/** The continuation separator paragraph's size in the 'contsep' document (half-points): 48 pt, where item 2a reaches. */
export const CONTSEP_HALF_POINTS = 96

/** `contsepHalfPoints`: the continuation separator paragraph's size; used only by 'contsep'. */
export function edgeDocx(doc: EdgeDoc, contsepHalfPoints = CONTSEP_HALF_POINTS): Promise<Uint8Array> {
  return pack(build(DOCS[doc]), doc === 'contsep' ? contsepHalfPoints : 24)
}

/**
 * Item 2's sweep document: one 50-line section with a `noteLines`-line footnote at `refLine` and a 1-line footnote at
 * the line after it, whose continuation separator paragraph is `contsepHalfPoints` in size. With `tailPt`, the first
 * footnote ends with a line that tall. With `nextBottomTwips`, a 20-line next-page section with that bottom margin
 * follows, so the note room shrinks after the first section (item 2b).
 */
export function sweepDocx(contsepHalfPoints: number, refLine: number, noteLines: number, tailPt?: number, nextBottomTwips?: number): Promise<Uint8Array> {
  const first: EdgeSection = { start: 'nextPage', lines: 50, notes: { [refLine]: noteLines, [refLine + 1]: 1 }, ...(tailPt === undefined ? {} : { noteTails: { [refLine]: tailPt } }) }
  const c: EdgeCase = { letter: 'S', sections: nextBottomTwips === undefined ? [first] : [first, { start: 'nextPage', lines: 20, bottomTwips: nextBottomTwips }] }
  return pack(build([c]), contsepHalfPoints)
}
