/** A broken display equation's lines are laid out line by line, so a page break can fall between them. */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { createCanvas } from 'canvas'
import { beforeAll, describe, expect, it } from 'vitest'
import type { MathFont } from '@officeview/omml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type PageLayout } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'
import { WRAPPED_TEXT, wrappedEquationDocx } from '../server/test/fixtures/equation-docx'

let font: MathFont
beforeAll(async () => { font = await loadMathFont(async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))) })

async function pages(o: { pageTwips?: number }): Promise<PageLayout[]> {
  const doc = await parseDocx(await OfficePackage.load(await wrappedEquationDocx(o)))
  return layoutDocx(doc, createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D), { math: mathContextOf(doc, font) })
}
const mathSegs = (page: PageLayout) => page.lines.flatMap(line => line.segs).filter(seg => seg.math !== undefined)

describe('a broken display equation and page breaks', () => {
  it('on a tall page all its lines share one page; line 0 alone carries the linear text', async () => {
    const laid = await pages({})
    const segs = laid.flatMap(mathSegs)
    expect(segs.length).toBeGreaterThanOrEqual(2)
    expect(mathSegs(laid[0]!).length).toBe(segs.length)
    expect(segs.map(seg => seg.text)).toEqual([WRAPPED_TEXT, ...segs.slice(1).map(() => '')])
    const key = segs[0]!.mathLine!.equation
    expect(segs.map(seg => seg.mathLine)).toEqual(segs.map((_, line) => ({ equation: key, line, lines: segs.length })))
  })

  it('on a short page its lines split across pages: the text stays on line 0, continuations go on later pages', async () => {
    const laid = await pages({ pageTwips: 4320 })
    const perPage = laid.map(page => mathSegs(page).length)
    expect(perPage.filter(n => n > 0).length).toBeGreaterThanOrEqual(2)
    const segs = laid.flatMap(mathSegs)
    expect(segs[0]!.text).toBe(WRAPPED_TEXT)
    expect(segs.slice(1).every(seg => seg.text === '')).toBe(true)
    expect(new Set(segs.map(seg => seg.mathLine!.equation)).size).toBe(1)
    expect(segs.map(seg => seg.mathLine!.line)).toEqual(segs.map((_, i) => i))
  })
})
