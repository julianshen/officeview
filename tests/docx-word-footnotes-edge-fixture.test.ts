// @vitest-environment node
// Lays out the edge-case footnote and endnote documents (tests/fixtures/word-footnotes-edge) and checks each labelled
// line against Word's capture of the same bytes.
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { bodyLabels, DOCS, edgeDocx, noteLabels, tallNoteLabels, type EdgeCase, type EdgeDoc } from './fixtures/word-footnotes-edge/docs'
import measurements from './fixtures/word-footnotes-edge/measurements.json'

const PX_TO_PT = 0.75
const LABEL = /(?<![A-Za-z])[ne]?[A-Z]\d{2,3}(?:\.\d\d)?(?![\d.])/

interface Placed { page: number; topPt: number; kind: 'body' | 'n' | 'e' }

/** Our lines of `doc` by label (1-based page, top in pt), every label seen (with repeats), and the page count. */
async function layoutEdge(doc: EdgeDoc) {
  const parsed = await parseDocx(await OfficePackage.load(await edgeDocx(doc)))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  const pages = layoutDocx(parsed, measure)
  const placed = new Map<string, Placed>()
  const seen: string[] = []
  pages.forEach((page, i) => {
    const groups = [['body', page.lines], ['n', page.footnotes?.lines ?? []], ['e', page.endnotes?.lines ?? []]] as const
    for (const [kind, lines] of groups) {
      for (const line of lines) {
        const label = LABEL.exec(line.segs.map(seg => seg.text).join(''))?.[0]
        if (label === undefined) continue
        seen.push(label)
        placed.set(label, { page: i + 1, topPt: line.yPx * PX_TO_PT, kind })
      }
    }
  })
  return { placed, seen, pages }
}

const docsWithCases = (Object.keys(DOCS) as EdgeDoc[]).filter(doc => DOCS[doc].length > 0)

describe('edge-case fixture layout', () => {
  for (const doc of docsWithCases) {
    // A tall note line may fit no page's note room: whether it is shown is for the comparison with Word.
    const expected = DOCS[doc].flatMap(c => [...bodyLabels(c), ...noteLabels(c, 'n'), ...noteLabels(c, 'e')])
    const check = async () => {
      const { seen } = await layoutEdge(doc)
      const tall = DOCS[doc].flatMap(tallNoteLabels)
      expect(seen.filter(label => !expected.includes(label) && !tall.includes(label)), `${doc}: unknown labels`).toEqual([])
      const missing = expected.filter(label => !seen.includes(label))
      const twice = seen.filter((label, i) => seen.indexOf(label) !== i)
      expect(missing, `${doc}: labels missing from our layout`).toEqual([])
      expect(twice, `${doc}: labels laid out more than once`).toEqual([])
    }
    it(`${doc}: every labelled line is laid out once`, check)
  }
})

const TOLERANCE_PT = 0.5
/** Word's text selection starts this far below the line top, except on a line that holds a reference mark (#188). */
const INSET_PT = -0.35
const MARK_INSET_PT = 0.1
/** A 10 pt Times New Roman note line at single spacing. */
const NOTE_LINE_PT = 11.5
/**
 * In a note line with an exact height taller than its text, Word puts this share of the extra height above the text.
 * Measured on the three tall notes, each alone at the 720 pt content bottom, so their tops are 720 − height: nT10.01
 * (580 pt, top 140) has Word's selection at 594.71 pt, nH05.01 (560 pt, top 160) at 598.79 and nU10.01 (600 pt, top 120)
 * at 590.63. Text top − line top = 0.8 × (height − 11.5) + 0.1 (the mark inset) within 0.2 pt for all three.
 */
const EXACT_EXTRA_ABOVE = 0.8
/** The label a Word line starts with, after an optional note number (arabic for footnotes, roman for endnotes). */
const WORD_LABEL = /^(?:[0-9ivx]+ )?([ne]?[A-Z]\d{2,3}(?:\.\d+)?)(?![\d.])/

type Capture = typeof measurements.main
const captures = measurements as Record<EdgeDoc, Capture>

/** Word's labelled lines of a capture (header lines have no label), with their case letters. */
const wordLines = (capture: Capture) => capture.lines.flatMap(line => {
  const label = WORD_LABEL.exec(line.text)?.[1]
  return label === undefined ? [] : [{ ...line, label, letter: label.replace(/^[ne]/, '')[0] }]
})
type WordLine = ReturnType<typeof wordLines>[number]

/** Whether the body line labelled `label` of case `c` holds a reference mark, or the note line is a note's first. */
function hasMark(c: EdgeCase, label: string): boolean {
  if (/^[ne]/.test(label)) return label.endsWith('.01')
  const i = Number(label.slice(1))
  return c.sections.some(s => [s.notes, s.endnotes, s.tallNotes].some(marks => marks?.[i] !== undefined))
}

/** The exact height of the note line labelled `label` of case `c`, when it is a tall note or a note's tall tail. */
function exactHeightPt(c: EdgeCase, label: string): number | undefined {
  const m = /^n[A-Z](\d{2,3})\.(\d\d)$/.exec(label)
  if (m === null) return undefined
  const line = Number(m[1])
  for (const s of c.sections) {
    if (m[2] === '01' && s.tallNotes?.[line] !== undefined) return s.tallNotes[line]
    if (s.noteTails?.[line] !== undefined && Number(m[2]) === (s.notes?.[line] ?? 0) + 1) return s.noteTails[line]
  }
  return undefined
}

/**
 * How our line differs from Word's, or undefined when it matches: the page counted from the case's first page, and
 * for body and footnote lines the top within 0.5 pt (endnote lines are stacked by design, #184, so only their page).
 */
function mismatch(c: EdgeCase, word: WordLine, wordStart: number, placed: Map<string, Placed>): string | undefined {
  const line = placed.get(word.label)
  if (line === undefined) return `${word.label}: not in our layout`
  const ourStart = placed.get(`${c.letter}01`)?.page ?? 0
  if (line.page - ourStart !== word.page - wordStart) return `${word.label}: Word page ${word.page - wordStart} of the case, ours ${line.page - ourStart}`
  if (line.kind === 'e') return undefined
  const above = (exactHeightPt(c, word.label) ?? NOTE_LINE_PT) - NOTE_LINE_PT
  const wordTop = word.topPt + (hasMark(c, word.label) ? MARK_INSET_PT : INSET_PT) - EXACT_EXTRA_ABOVE * above
  if (Math.abs(line.topPt - wordTop) > TOLERANCE_PT) return `${word.label}: Word top ${wordTop.toFixed(2)} pt, ours ${line.topPt.toFixed(2)}`
  return undefined
}

/**
 * Cases whose layout differs from Word's, left documented with Word's capture as evidence; a fix removes its letter, and
 * the ratchet test below enforces that:
 * - C (item 3): Word applies a continuous section's larger bottom margin from the next page, keeping the old bottom on
 *   the page it starts on; we apply it at once, in documents without footnotes too (owner, 2026-12-19: a page-geometry
 *   follow-up, outside the footnote flow).
 * - H (item 4) and U (item 5b): Word places a note taller than the room under the page's header on a page of its own and
 *   draws its separator through the header text (main p5, title-default p3); matching that would overlap text.
 */
const OPEN = new Set<string>(['C', 'H', 'U'])

describe('edge-case layout matches Word 16.115', () => {
  for (const doc of docsWithCases) {
    const capture = captures[doc]
    const layout = layoutEdge(doc)
    // A case in OPEN may change the page count, so the count is checked once none of the document's cases is open.
    if (!DOCS[doc].some(c => OPEN.has(c.letter))) {
      it(`${doc}: has as many pages as Word`, async () => {
        expect((await layout).pages.length).toBe(capture.pages)
      })
    }
    for (const c of DOCS[doc]) {
      const lines = wordLines(capture).filter(line => line.letter === c.letter)
      const wordStart = lines.find(line => line.label === `${c.letter}01`)?.page ?? 0
      const differences = async () => {
        const { placed } = await layout
        return lines.flatMap(word => mismatch(c, word, wordStart, placed) ?? [])
      }
      if (OPEN.has(c.letter)) {
        it(`${c.letter} still differs from Word (remove from OPEN when fixed)`, async () => {
          expect(await differences()).not.toEqual([])
        })
      } else {
        for (const word of lines) {
          it(`${c.letter}: ${word.text}`, async () => {
            expect(mismatch(c, word, wordStart, (await layout).placed)).toBeUndefined()
          })
        }
      }
    }
  }
})
