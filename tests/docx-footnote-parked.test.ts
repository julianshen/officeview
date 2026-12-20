// @vitest-environment node
// Parked footnote items from #188 (docs/superpowers/specs/2026-12-18-footnote-parked-design.md) that Word can't be
// compared with: a sweep for item 2, and the page of a zero-width column's warning (item 6).
import { createCanvas } from 'canvas'
import { expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { sweepDocx } from './fixtures/word-footnotes-edge/docs'

const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)

const layout = async (bytes: Uint8Array) => layoutDocx(await parseDocx(await OfficePackage.load(bytes)), measure)
const lostText = (pages: Awaited<ReturnType<typeof layout>>) => pages.some(page => page.diagnostics?.includes('footnote-overflow'))
/** The continuation separator paragraph sizes swept, in half-points: 12 to 48 pt. */
const CONTSEPS = [24, 36, 48, 60, 72, 84, 96]

/**
 * Item 2: a continuation separator taller than the normal one could drop a later part of a note (2a) or close a page to
 * body for a part then dropped on the next page (2b); both report 'footnote-overflow'. With text lines no note line
 * comes near a page's room, so this sweep over every separator size, the lower half's reference lines and notes of 1 to
 * 60 lines (every third length, to keep the run under 30 s) loses nothing.
 */
it('a taller continuation separator never loses footnote text', async () => {
  const lost: string[] = []
  for (const contsep of CONTSEPS) {
    for (let refLine = 30; refLine <= 49; refLine++) {
      for (let noteLines = 1; noteLines <= 60; noteLines += 3) {
        if (lostText(await layout(await sweepDocx(contsep, refLine, noteLines)))) lost.push(`${contsep / 2} pt, line ${refLine}, ${noteLines} lines`)
      }
    }
  }
  expect(lost).toEqual([])
}, 60_000)

/** Letter page room with 1 in margins, a 12 pt body line and a 10 pt note line, and the normal separator band (pt). */
const ROOM_PT = 648
const BODY_LINE_PT = 13.8
const NOTE_LINE_PT = 11.5
const BAND_PT = 13.8

/**
 * Item 2a reaches with a tall last note line: one that fits under the normal separator but not under a taller
 * continuation separator. A note whose whole height, with its reference line, fits a page under the normal separator
 * must not be lost. It was, with a 48 pt continuation separator and a 593–608 pt last line; Word 16.115 (case S of the
 * edge capture) keeps the reference line and continues that line on the next page under the normal separator.
 */
it('a note that fits a page whole is not lost to a taller continuation separator', async () => {
  const lost: string[] = []
  for (const contsep of [24, 48, 72, 96]) {
    for (let refLine = 30; refLine <= 49; refLine++) {
      for (const noteLines of [1, 3]) {
        for (let tailPt = 560; tailPt <= 620; tailPt += 4) {
          // 1 pt short of the room, for rounding in the summed heights
          if (BODY_LINE_PT + BAND_PT + noteLines * NOTE_LINE_PT + tailPt > ROOM_PT - 1) continue
          if (lostText(await layout(await sweepDocx(contsep, refLine, noteLines, tailPt)))) lost.push(`${contsep / 2} pt, line ${refLine}, ${noteLines} lines + ${tailPt} pt`)
        }
      }
    }
  }
  expect(lost).toEqual([])
}, 60_000)

/** Bottom margins of a next-page section after the first, in twips: 2 in and 4 in leave 576 pt and 432 pt of room. */
const SMALLER_NEXT = [2880, 5760]

/**
 * Item 2b: a page closed to body for a part of a note that the next page then drops. A carried part fits every page
 * of its own section, so it can only be dropped where the room shrinks after the section ends: both sweeps are run
 * again with a smaller next-page section after the first. Text notes (every sixth length) and tall last lines, under
 * every continuation separator size, lose nothing that fits a page of the first section; item 2b is closed by this
 * test.
 */
it('a smaller section after the note loses no footnote text', async () => {
  const lost: string[] = []
  for (const next of SMALLER_NEXT) {
    for (const contsep of CONTSEPS) {
      for (let refLine = 30; refLine <= 49; refLine++) {
        for (let noteLines = 1; noteLines <= 60; noteLines += 6) {
          if (lostText(await layout(await sweepDocx(contsep, refLine, noteLines, undefined, next)))) lost.push(`next ${next}, ${contsep / 2} pt, line ${refLine}, ${noteLines} lines`)
        }
      }
    }
    for (const contsep of [24, 48, 72, 96]) {
      for (let refLine = 30; refLine <= 49; refLine++) {
        for (const noteLines of [1, 3]) {
          for (let tailPt = 560; tailPt <= 620; tailPt += 8) {
            if (BODY_LINE_PT + BAND_PT + noteLines * NOTE_LINE_PT + tailPt > ROOM_PT - 1) continue
            if (lostText(await layout(await sweepDocx(contsep, refLine, noteLines, tailPt, next)))) lost.push(`next ${next}, ${contsep / 2} pt, line ${refLine}, ${noteLines} lines + ${tailPt} pt`)
          }
        }
      }
    }
  }
  expect(lost).toEqual([])
}, 120_000)

/**
 * Item 6: a note whose column has no width is reported ('footnote-overflow'). The report belongs on the page its
 * reference line lands on, not on a page the line was only tried on. No line reaches that: a note's column is laid out
 * only for a line or row that fits the page's body (a row that does not fit leaves an empty chunk with no references),
 * and with no column the check passes, so the line stays on that page; a new page clears the notes laid out before.
 * Asking the flow first does not change that (checked by swapping the two tests of the table row loop). Item 6 is
 * closed; this test pins the outcome at the boundary: a 3000-twip table cell in a section whose margins leave no text
 * column, 60 rows, the reference in row 47, the first row of page 2.
 */
it('a zero-width column reports its note on the page the line lands on', async () => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const FONT = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/>'
  const para = (inner: string) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr>${inner}</w:p>`
  const run = (text: string) => `<w:r><w:rPr>${FONT}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const reference = `<w:r><w:rPr>${FONT}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>`
  const row = (i: number) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(run(`R${i}`) + (i === 47 ? reference : ''))}</w:tc></w:tr>`
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${Array.from({ length: 60 }, (_, i) => row(i + 1)).join('')}</w:tbl>`
  const sectPr = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="6120" w:bottom="1440" w:left="6120" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
  const JSZip = (await import('jszip')).default
  const zip = new JSZip()
  const REL_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdFn" Type="${REL}/footnotes" Target="footnotes.xml"/></Relationships>`)
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${table}${para(run('end'))}${sectPr}</w:body></w:document>`)
  zip.file('word/footnotes.xml', `<w:footnotes xmlns:w="${W}"><w:footnote w:id="1">${para(run('note one'))}</w:footnote></w:footnotes>`)
  const pages = await layout(await zip.generateAsync({ type: 'uint8array' }))
  const rowPage = pages.findIndex(page => page.lines.some(line => line.segs.map(seg => seg.text).join('').startsWith('R47')))
  expect(rowPage).toBe(1)
  expect(pages[1].diagnostics ?? []).toContain('footnote-overflow')
  expect(pages[0].diagnostics ?? []).not.toContain('footnote-overflow')
})

/**
 * Item 2a, with two notes on one line: the first note's tall last line takes the normal separator on the next page
 * (the fallback above), so the line's notes need more room than its page has; the line moves on with its notes, and
 * each note starts on its reference's page (Codex review of #197). A 590 pt line: under the 72 pt continuation
 * separator it fits no page, under the normal one it fits a page with the reference line and both notes.
 */
it('a line whose earlier note keeps a tall part moves on with its later note', async () => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const font = (halfPoints: number) => `<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="${halfPoints}"/>`
  const exact = (pt: number) => `<w:spacing w:before="0" w:after="0" w:line="${pt * 20}" w:lineRule="exact"/>`
  const para = (inner: string, pPr = '<w:spacing w:before="0" w:after="0"/>') => `<w:p><w:pPr>${pPr}</w:pPr>${inner}</w:p>`
  const run = (text: string, halfPoints = 24) => `<w:r><w:rPr>${font(halfPoints)}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const reference = (id: number) => `<w:r><w:rPr>${font(24)}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`
  const filler = Array.from({ length: 30 }, (_, i) => para(run(`F${i + 1} filler`))).join('')
  const body = `${filler}${para(run('REF line') + reference(1) + reference(2))}${para(run('after'))}`
  const separators = `<w:footnote w:type="separator" w:id="-1">${para('<w:r><w:separator/></w:r>', exact(12))}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0">${para('<w:r><w:continuationSeparator/></w:r>', exact(72))}</w:footnote>`
  const notes = `<w:footnote w:id="1">${para(run('n1 short', 20))}${para(run('n1 tall', 20), exact(590))}</w:footnote><w:footnote w:id="2">${para(run('n2 short', 20))}</w:footnote>`
  const sectPr = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
  const JSZip = (await import('jszip')).default
  const zip = new JSZip()
  const REL_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  zip.file('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', `${REL_HEAD}<Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/_rels/document.xml.rels', `${REL_HEAD}<Relationship Id="rIdFn" Type="${REL}/footnotes" Target="footnotes.xml"/></Relationships>`)
  zip.file('word/document.xml', `<w:document xmlns:w="${W}"><w:body>${body}${sectPr}</w:body></w:document>`)
  zip.file('word/footnotes.xml', `<w:footnotes xmlns:w="${W}">${separators}${notes}</w:footnotes>`)
  const pages = await layout(await zip.generateAsync({ type: 'uint8array' }))
  const textOf = (segs: Array<{ text: string }>) => segs.map(seg => seg.text).join('')
  const refPage = pages.findIndex(page => page.lines.some(line => textOf(line.segs).startsWith('REF line')))
  const notesOn = (i: number) => (pages[i].footnotes?.lines ?? []).map(line => textOf(line.segs)).join('|')
  expect(notesOn(refPage)).toContain('n1 short')
  expect(notesOn(refPage)).toContain('n2 short')
  expect(lostText(pages)).toBe(false)
})
