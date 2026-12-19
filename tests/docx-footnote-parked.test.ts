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
