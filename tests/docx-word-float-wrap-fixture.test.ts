// @vitest-environment node
// Lays out the Word float-wrap capture (tests/fixtures/word-float-wrap: one floating picture per page, in every wrap
// mode and side) and checks every line Word printed: same page, same top (within 0.5 pt), same left edge (within
// 0.5 pt) and the same words on that row.
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type PageLayout } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { FLOAT_CASES, floatWrapDocx } from './fixtures/word-float-wrap/docs'
import measurements from './fixtures/word-float-wrap/measurements.json'

const TOLERANCE_PT = 0.5
/** Word's text selection starts this far below the line top (its first line on a page sits at 72.35 pt). */
const WORD_SELECTION_INSET_PT = 0.35

let laidOut: Promise<PageLayout[]> | undefined
const layout = () => laidOut ??= (async () => {
  const doc = await parseDocx(await OfficePackage.load(await floatWrapDocx()))
  return layoutDocx(doc, createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D))
})()

/** Our text lines on a page: their words, top and left edge in pt. */
const ourLines = (page: PageLayout) => page.lines
  .map(line => ({ words: line.segs.map(seg => seg.text).join('').trim().split(/\s+/).filter(Boolean), topPt: line.yPx * 0.75, leftPt: line.xPx * 0.75 }))
  .filter(line => line.words.length)

describe('text wraps around floating pictures as in Word 16.115', () => {
  it('lays out one page per case, as Word does', async () => {
    expect(await layout()).toHaveLength(FLOAT_CASES.length)
  })

  describe.each(FLOAT_CASES.map((c, i) => [c.name, i] as const))('%s', (name, index) => {
    const word = measurements.cases[name as keyof typeof measurements.cases]
    it.each(word.map(line => [`${line.text.split(' ')[0]} at ${line.leftPt}`, line] as const))('%s', async (_, wordLine) => {
      const page = (await layout())[index]
      const top = wordLine.topPt - WORD_SELECTION_INSET_PT
      const row = ourLines(page).filter(line => Math.abs(line.topPt - top) <= TOLERANCE_PT)
      const words = wordLine.text.split(/\s+/).filter(Boolean)
      // the piece of ours that starts Word's line: at Word's left edge
      const start = row.find(line => line.words[0] === words[0])
      expect(start, `no line of ours at ${top.toFixed(2)} pt starts with ${words[0]}; ours there: ${row.map(l => l.words[0]).join(', ')}`).toBeDefined()
      expect(Math.abs(start!.leftPt - wordLine.leftPt), `${words[0]}: Word left ${wordLine.leftPt}, ours ${start!.leftPt.toFixed(2)}`).toBeLessThanOrEqual(TOLERANCE_PT)
      // Word joins the pieces of a row it prints as one selection; every word it shows is on our row
      const ours = new Set(row.flatMap(line => line.words))
      for (const w of words) expect(ours.has(w), `${w} not on our row at ${top.toFixed(2)} pt`).toBe(true)
    })
  })
})

describe('no line of ours runs past where Word ends it', () => {
  it.each(FLOAT_CASES.map((c, i) => [c.name, i] as const))('%s', async (name, index) => {
    const page = (await layout())[index]
    for (const wordLine of measurements.cases[name as keyof typeof measurements.cases]) {
      const top = wordLine.topPt - WORD_SELECTION_INSET_PT
      const words = wordLine.text.split(/\s+/).filter(Boolean)
      // the piece of ours holding Word's last word on that row ends no further right than Word's selection does
      const end = page.lines.find(line => Math.abs(line.yPx * 0.75 - top) <= TOLERANCE_PT && line.segs.map(seg => seg.text).join('').trim().split(/\s+/).includes(words[words.length - 1]))
      expect(end, `${words[words.length - 1]} at ${top.toFixed(2)} pt`).toBeDefined()
      // where its last word's ink ends (a space after it is part of the line's width, not of Word's selection)
      const last = [...end!.segs].reverse().find(seg => seg.text.trim())!
      const right = (end!.xPx + (last.penOffset ?? 0) + last.widthPx) * 0.75
      expect(right, `${name} ${words[words.length - 1]}: Word right ${wordLine.rightPt}, ours ${right.toFixed(2)}`).toBeLessThanOrEqual(wordLine.rightPt + TOLERANCE_PT)
    }
  })
})
