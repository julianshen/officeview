// @vitest-environment node
/**
 * The real Office files (tests/fixtures/omml-office/, see PROVENANCE.md): with `officeMath`, the inline and display
 * equations draw natively, and the long one that Office wraps in its box keeps Office's own fallback (a picture in
 * PowerPoint, linear text in Excel) with one `math-picture-fallback` diagnostic per file.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { loadImage } from 'canvas'
import { describe, expect, it } from 'vitest'
import { buildTextIndex } from '../src/core/search'
import { OfficePackage } from '../src/core/zip'
import { parsePptx } from '../src/pptx/parse'
import { getPaintables, type PaintOptions } from '../src/render/paint'
import { parseXlsx } from '../src/xlsx/parse'

const DIR = join(process.cwd(), 'tests/fixtures/omml-office')
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const ON: PaintOptions = { officeMath: true, mathFont: fontBytes, decodeImage: async bytes => loadImage(Buffer.from(bytes)) as never }
const PAINT_MS = 120_000
const load = async (name: string) => OfficePackage.load(new Uint8Array(readFileSync(join(DIR, name))))

/** Paints with the flag on and returns the diagnostics and the text the unit records. */
async function recorded(doc: Parameters<typeof getPaintables>[0]) {
  const pages = await getPaintables(doc, ON)
  try {
    const text = (await buildTextIndex(pages)).pages[0].lines.map(line => line.text).join('\n')
    return { diagnostics: pages.mathDiagnostics, text }
  } finally { pages.dispose() }
}

describe('the real Office slide and sheet', () => {
  it("the Office-authored slide and sheet draw boxA and boxB natively and keep boxC as Office's fallback", async () => {
    const slide = await recorded(await parsePptx(await load('slide-equations.pptx')))
    const sheet = await recorded(await parseXlsx(await load('drawing-equations.xlsx')))
    for (const file of [slide, sheet]) {
      // One diagnostic per file, from boxC (the equation Office wraps in its box).
      expect(file.diagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
      // boxA and boxB record the equations' own linear text, math letters folded to ASCII (drawing-omml-search-text).
      expect(file.text).toContain('Area = πr^2cm')
      expect(file.text).toContain('x=(−b±√(b^2−4ac))/(2a)')
    }
    // Excel's own fallback text writes these two differently ("𝜋𝑟^2 𝑐𝑚", "/2𝑎"): they were not read from it.
    expect(sheet.text).not.toContain('𝜋𝑟^2 𝑐𝑚')
    expect(sheet.text).not.toContain('/2𝑎')
    // boxC keeps Office's fallback: a picture on the slide (no text), Excel's linear text on the sheet.
    expect(slide.text).not.toContain('𝑎_9')
    expect(sheet.text).toContain('𝑎_9 𝑥^9')
  }, PAINT_MS)
})
