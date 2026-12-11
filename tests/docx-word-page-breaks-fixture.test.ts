// @vitest-environment node
// Lays out the Word page-break capture (tests/fixtures/word-page-breaks) in both compatibility modes and checks that
// every line Word printed is on the same page and at the same height (within 0.5 pt) in ours.
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type PageLayout } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { pageBreakDocx, TOP_MARGIN_TWIPS, type CompatMode } from './fixtures/word-page-breaks/docs'
import measurements from './fixtures/word-page-breaks/measurements.json'

const TOLERANCE_PT = 0.5
/** Word's text selection starts this far below the line top (its first line on a page sits at 72.35 pt). */
const WORD_SELECTION_INSET_PT = 0.35

async function layout(mode: CompatMode): Promise<PageLayout[]> {
  const doc = await parseDocx(await OfficePackage.load(await pageBreakDocx(mode)))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  return layoutDocx(doc, measure)
}

/** Every text line of ours: its text, 1-based page and top in pt below the top margin. */
function ourLines(pages: PageLayout[]) {
  return pages.flatMap((page, i) => page.lines
    .map(line => ({ text: line.segs.map(seg => seg.text).join('').trim(), page: i + 1, topPt: line.yPx * 0.75 - TOP_MARGIN_TWIPS / 20 }))
    .filter(line => line.text))
}

describe.each(['legacy', 'modern'] as const)('forced page breaks match Word 16.115 (%s compatibility)', mode => {
  const word = measurements[mode]

  it('has as many pages as Word', async () => {
    // Word's own count, so a blank page (which has no lines) is counted too
    expect((await layout(mode)).length).toBe(measurements.pages[mode])
  })

  it.each(word.map(line => [line.text, line] as const))('%s', async (text, wordLine) => {
    // Word prints a table row as one line; each of our cell lines whose text starts it stands for it.
    const ours = ourLines(await layout(mode)).filter(line => text.startsWith(line.text))
    expect(ours.length, `no line of ours starts "${text}"`).toBeGreaterThan(0)
    const wordTop = wordLine.topPt - WORD_SELECTION_INSET_PT - TOP_MARGIN_TWIPS / 20
    expect(ours.some(line => line.page === wordLine.page), `"${text}": Word page ${wordLine.page}, ours ${ours.map(l => l.page).join(', ')}`).toBe(true)
    const onPage = ours.filter(line => line.page === wordLine.page)
    expect(Math.min(...onPage.map(line => Math.abs(line.topPt - wordTop))), `"${text}": Word top ${wordTop.toFixed(2)} pt, ours ${onPage.map(l => l.topPt.toFixed(2)).join(', ')}`).toBeLessThanOrEqual(TOLERANCE_PT)
  })
})
