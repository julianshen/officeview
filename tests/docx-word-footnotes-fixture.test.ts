// @vitest-environment node
// Lays out the Word footnote capture (tests/fixtures/word-footnotes) and checks that every body line and footnote line
// Word printed is on the same page (relative to its case's first page) and at the same height (within 0.5 pt) in ours.
// A case not yet met is one `it.fails` over all its lines: it still runs, and must fail until its letter joins DONE.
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

/** The cases whose every line matches Word today. */
const DONE = new Set<string>(['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N', 'O', 'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'X', 'Y', 'Z'])

const BODY_LABEL = /(?<![A-Za-z])[A-Z]\d\d(?![\d.])/
const NOTE_LABEL = /(?<![A-Za-z])[nm][A-Z]\d\d\.\d\d+/
/** The label a Word line starts with, after an optional footnote number. */
const WORD_LABEL = /^(?:\d+ )?([nm]?[A-Z]\d\d(?:\.\d+)?)/

interface Placed { page: number; topPt: number }

/** Our lines by label, with the 1-based page and the top in pt. */
let ours: Map<string, Placed>

beforeAll(async () => {
  const doc = await parseDocx(await OfficePackage.load(await footnoteDocx()))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  const pages = layoutDocx(doc, measure)
  ours = new Map()
  pages.forEach((page, i) => {
    for (const line of [...page.lines, ...(page.footnotes?.lines ?? [])]) {
      const text = line.segs.map(seg => seg.text).join('')
      const label = (BODY_LABEL.exec(text) ?? NOTE_LABEL.exec(text))?.[0]
      if (label === undefined) continue
      expect(ours.has(label), `label ${label} appears twice in our layout`).toBe(false)
      ours.set(label, { page: i + 1, topPt: line.yPx * PX_TO_PT })
    }
  })
})

/** Whether the Word line labelled `label` of case `c` holds a footnote reference mark (or, in a note, its number). */
function hasMark(c: FootnoteCase, label: string): boolean {
  if (/^[nm]/.test(label)) return label.endsWith('.01')
  const i = Number(label.slice(1))
  return c.notes[i] !== undefined || c.second?.[i] !== undefined
}

const wordLines = measurements.lines.map(line => {
  const label = WORD_LABEL.exec(line.text)?.[1]
  if (label === undefined) throw new Error(`Word line "${line.text}" has no label`)
  return { ...line, label, letter: label.replace(/^[nm]/, '')[0] }
})

/** Checks one Word line of case `c` against ours: the page relative to the case's first page, and the top. */
function expectLineMatches(c: FootnoteCase, wordStart: number, word: (typeof wordLines)[number]) {
  const line = ours.get(word.label)
  expect(line, `no line of ours labelled ${word.label}`).toBeDefined()
  const ourStart = ours.get(`${c.letter}01`)?.page ?? 0
  expect(line!.page - ourStart, `${word.label}: Word page ${word.page - wordStart} of the case, ours ${line!.page - ourStart}`).toBe(word.page - wordStart)
  const twentyPointNote = /^[nm]/.test(word.label) && c.noteHalfPoints === 40
  const inset = twentyPointNote
    ? (hasMark(c, word.label) ? NOTE_20PT_MARK_INSET_PT : NOTE_20PT_INSET_PT)
    : (hasMark(c, word.label) ? MARK_INSET_PT : INSET_PT)
  const wordTop = word.topPt + inset
  expect(Math.abs(line!.topPt - wordTop), `${word.label}: Word top ${wordTop.toFixed(2)} pt, ours ${line!.topPt.toFixed(2)}`).toBeLessThanOrEqual(TOLERANCE_PT)
}

describe('footnote layout matches Word 16.115', () => {
  for (const c of CASES) {
    const lines = wordLines.filter(line => line.letter === c.letter)
    const wordStart = lines.find(line => line.label === `${c.letter}01`)?.page ?? 0
    if (DONE.has(c.letter)) {
      for (const word of lines) it(`${c.letter}: ${word.text}`, () => expectLineMatches(c, wordStart, word))
    } else {
      // A case not yet met has lines that already match, so it is checked as a whole: it must fail until it joins DONE.
      it.fails(`${c.letter}: every line (${lines.length}) matches`, () => {
        for (const word of lines) expectLineMatches(c, wordStart, word)
      })
    }
  }
})
