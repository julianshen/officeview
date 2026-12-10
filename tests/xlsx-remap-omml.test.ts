// @vitest-environment node
/**
 * Resizing a column or row moves a cell-anchored drawing; the shapes of an equation Choice, painted in place of the
 * saved picture, move and stretch with it.
 */
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { buildChartDocument } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'
import { remapDrawings } from '../src/xlsx/view/axisSizes'
import { createAxisMetrics } from '../src/xlsx/view/axes'

const PNG = new Uint8Array(createCanvas(1, 1).toBuffer('image/png'))

describe('remapDrawings and an equation', () => {
  it('moves the equation Choice with its saved picture when the first column widens', async () => {
    const doc = await parseXlsx(await OfficePackage.load(await buildChartDocument('xlsx', [{ name: 'eq', choice: 'omml', fallback: PNG }])))
    const parsed = doc.sheets[0].drawings!.find(d => d.mathAlternate)!
    // The test workbook anchors it absolutely; a cell anchor is what follows a resize.
    const picture = { ...parsed, source: { ...parsed.source!, treePath: parsed.source!.treePath!.replace('absoluteAnchor', 'oneCellAnchor') } }
    const choice = picture.mathAlternate!.choice[0]
    const rows = createAxisMetrics({ logicalCount: 100, defaultSizeCss: 20 })
    const axes = (first: number) => ({ rows, cols: createAxisMetrics({ logicalCount: 100, defaultSizeCss: 64, overrides: [{ start: 0, end: 0, sizeCss: first }] }) })
    const [moved] = remapDrawings([picture], axes(64), axes(164))
    expect(moved).not.toBe(picture)
    const dx = moved.xEmu - picture.xEmu, dy = moved.yEmu - picture.yEmu
    expect(dx).toBeGreaterThan(0)
    const movedChoice = moved.mathAlternate!.choice[0]
    expect(movedChoice.xEmu - choice.xEmu).toBeCloseTo(dx, 6)
    expect(movedChoice.yEmu - choice.yEmu).toBeCloseTo(dy, 6)
    // the original is left as it was
    expect(picture.mathAlternate!.choice[0]).toBe(choice)
  })
})
