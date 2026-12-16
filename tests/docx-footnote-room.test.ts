// @vitest-environment node
// The room the body leaves for footnotes: the separator band is one line of the document's separator note paragraph.
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, footnoteSeparatorHeightPx } from '../src/docx/layout'
import { singleLineHeightPx } from '../src/docx/line-metrics'
import { parseDocx } from '../src/docx/parse'
import { footnoteDocx } from './fixtures/word-footnotes/docs'

const PX_TOLERANCE = 0.05
const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)

async function parsed(separatorHalfPoints: 24 | 48) {
  const doc = await parseDocx(await OfficePackage.load(await footnoteDocx(separatorHalfPoints)))
  return { doc, defaults: { fontFamily: doc.defaultFontFamily, fontSizePt: doc.defaultFontSizePt } }
}

describe('footnote separator height', () => {
  it.each([[24, 18.4], [48, 36.8]] as const)('separator band is one line of the separator paragraph (%i half-points)', async (halfPoints, expectedPx) => {
    const { doc, defaults } = await parsed(halfPoints)
    expect(Math.abs(footnoteSeparatorHeightPx(doc, measure, defaults, false) - expectedPx)).toBeLessThanOrEqual(PX_TOLERANCE)
    expect(Math.abs(footnoteSeparatorHeightPx(doc, measure, defaults, true) - expectedPx)).toBeLessThanOrEqual(PX_TOLERANCE)
  })

  it('without a separator note the band is one default line', async () => {
    const { doc, defaults } = await parsed(24)
    const bare = { ...doc, footnotes: (doc.footnotes ?? []).filter(note => note.type !== 'separator' && note.type !== 'continuationSeparator') }
    const defaultLine = singleLineHeightPx({ fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, bold: false, italic: false }, measure)
    expect(footnoteSeparatorHeightPx(bare, measure, defaults, false)).toBe(defaultLine)
    expect(footnoteSeparatorHeightPx(bare, measure, defaults, true)).toBe(defaultLine)
  })
})
