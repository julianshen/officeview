// @vitest-environment node
// Lays out the Word footnote capture (tests/fixtures/word-footnotes) and checks that every body line and footnote line
// Word printed is on the same page (relative to its case's first page) and at the same height (within 0.5 pt) in ours,
// that the document has Word's page count, and that the `separator48` capture's lines are on Word's absolute pages.
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { CASES, footnoteDocx, type FootnoteCase } from './fixtures/word-footnotes/docs'
import measurements from './fixtures/word-footnotes/measurements.json'

const TOLERANCE_PT = 0.5
/** Word's text selection starts this far below the line top, except on a line that holds a reference mark (taller). */
const INSET_PT = -0.35
const MARK_INSET_PT = 0.1
const PX_TO_PT = 0.75
/**
 * A 20 pt footnote line (case T) starts its selection lower. Measured on case T, whose note area is bottom-anchored at
 * the 720 pt content bottom and whose 20 pt Times New Roman line is 23.0 pt: the last line (nT28.12, page 2 of the
 * case) has its top at 720 − 23 = 697.0 pt and Word's selection at 697.93 pt, so 0.93 pt below; the other plain lines
 * fall 0.83–1.04 pt below. The marked first line (nT28.01) has its top at 720 − 10 × 23 = 490.0 pt and Word's
 * selection at 490.29 pt, 0.29 pt below.
 */
const NOTE_20PT_INSET_PT = -0.93
const NOTE_20PT_MARK_INSET_PT = -0.29

const BODY_LABEL = /(?<![A-Za-z])[A-Z]\d\d(?![\d.])/
const NOTE_LABEL = /(?<![A-Za-z])[nm][A-Z]\d\d\.\d\d+/
/** The label a Word line starts with, after an optional footnote number. */
const WORD_LABEL = /^(?:\d+ )?([nm]?[A-Z]\d\d(?:\.\d+)?)/

interface Placed { page: number; topPt: number }

/** Our lines by label, with the 1-based page and the top in pt; and our page count. */
let ours: Map<string, Placed>
let ourPageCount: number
/** The same for the document whose separator paragraphs are 24 pt (`separator48`). */
let ours48: Map<string, Placed>

/** Lays out the fixture document and maps its labelled lines. */
async function layoutFixture(separatorHalfPoints: 24 | 48) {
  const doc = await parseDocx(await OfficePackage.load(await footnoteDocx(separatorHalfPoints)))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  const pages = layoutDocx(doc, measure)
  const placed = new Map<string, Placed>()
  pages.forEach((page, i) => {
    for (const line of [...page.lines, ...(page.footnotes?.lines ?? [])]) {
      const text = line.segs.map(seg => seg.text).join('')
      const label = (BODY_LABEL.exec(text) ?? NOTE_LABEL.exec(text))?.[0]
      if (label === undefined) continue
      expect(placed.has(label), `label ${label} appears twice in our layout`).toBe(false)
      placed.set(label, { page: i + 1, topPt: line.yPx * PX_TO_PT })
    }
  })
  return { placed, pageCount: pages.length }
}

beforeAll(async () => {
  ;({ placed: ours, pageCount: ourPageCount } = await layoutFixture(24))
  ours48 = (await layoutFixture(48)).placed
})

/** Whether the Word line labelled `label` of case `c` holds a footnote reference mark (or, in a note, its number). */
function hasMark(c: FootnoteCase, label: string): boolean {
  if (/^[nm]/.test(label)) return label.endsWith('.01')
  const i = Number(label.slice(1))
  return c.notes[i] !== undefined || c.second?.[i] !== undefined
}

/** Word's lines in `lines`, with their labels and case letters. */
const labelled = (lines: typeof measurements.lines) => lines.map(line => {
  const label = WORD_LABEL.exec(line.text)?.[1]
  if (label === undefined) throw new Error(`Word line "${line.text}" has no label`)
  return { ...line, label, letter: label.replace(/^[nm]/, '')[0] }
})
type WordLine = ReturnType<typeof labelled>[number]
const wordLines = labelled(measurements.lines)
const caseOf = (letter: string) => CASES.find(c => c.letter === letter)!

/** Checks that our line has Word's top, with the inset of Word's text selection for its kind of line. */
function expectTopMatches(c: FootnoteCase, word: WordLine, line: Placed) {
  const twentyPointNote = /^[nm]/.test(word.label) && c.noteHalfPoints === 40
  const inset = twentyPointNote
    ? (hasMark(c, word.label) ? NOTE_20PT_MARK_INSET_PT : NOTE_20PT_INSET_PT)
    : (hasMark(c, word.label) ? MARK_INSET_PT : INSET_PT)
  const wordTop = word.topPt + inset
  expect(Math.abs(line.topPt - wordTop), `${word.label}: Word top ${wordTop.toFixed(2)} pt, ours ${line.topPt.toFixed(2)}`).toBeLessThanOrEqual(TOLERANCE_PT)
}

/** Checks one Word line of case `c` against ours: the page relative to the case's first page, and the top. */
function expectLineMatches(c: FootnoteCase, wordStart: number, word: WordLine) {
  const line = ours.get(word.label)
  expect(line, `no line of ours labelled ${word.label}`).toBeDefined()
  const ourStart = ours.get(`${c.letter}01`)?.page ?? 0
  expect(line!.page - ourStart, `${word.label}: Word page ${word.page - wordStart} of the case, ours ${line!.page - ourStart}`).toBe(word.page - wordStart)
  expectTopMatches(c, word, line!)
}

describe('footnote layout matches Word 16.115', () => {
  it('has as many pages as Word', () => {
    expect(ourPageCount).toBe(measurements.pages)
  })

  for (const c of CASES) {
    const lines = wordLines.filter(line => line.letter === c.letter)
    const wordStart = lines.find(line => line.label === `${c.letter}01`)?.page ?? 0
    for (const word of lines) it(`${c.letter}: ${word.text}`, () => expectLineMatches(c, wordStart, word))
  }
})

describe('separator48: 24 pt separator paragraphs, first eight pages', () => {
  for (const word of labelled(measurements.separator48.lines)) {
    it(`${word.letter}: ${word.text}`, () => {
      const line = ours48.get(word.label)
      expect(line, `no line of ours labelled ${word.label}`).toBeDefined()
      expect(line!.page, `${word.label}: Word page ${word.page}, ours ${line!.page}`).toBe(word.page)
      expectTopMatches(caseOf(word.letter), word, line!)
    })
  }
})
