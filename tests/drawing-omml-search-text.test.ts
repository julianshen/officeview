// @vitest-environment node
/**
 * PowerPoint and Excel write an equation's letters as Mathematical Alphanumeric Symbols (𝑐𝑚, 𝑥; Word writes ASCII).
 * With `officeMath`, the text recorded for an equation drawn as paths (search, copy, screen readers) folds them to
 * plain letters and digits, so Cmd+F "cm" or "4ac" finds the equation. Only the recorded text: the drawing reads the
 * equation itself (the goldens in tests/goldens/omml-drawing hold it).
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { loadImage } from 'canvas'
import { describe, expect, it } from 'vitest'
import { buildTextIndex } from '../src/core/search'
import { OfficePackage } from '../src/core/zip'
import { parseXml } from '../src/core/xml'
import { drawnEquationText, ommlLinearText } from '../src/docx/math-text'
import { parsePptx } from '../src/pptx/parse'
import { getPaintables, type PaintOptions } from '../src/render/paint'
import { parseXlsx } from '../src/xlsx/parse'

const DIR = join(process.cwd(), 'tests/fixtures/omml-office')
const fontBytes = async () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const ON: PaintOptions = { officeMath: true, mathFont: fontBytes, decodeImage: async bytes => loadImage(Buffer.from(bytes)) as never }
const load = async (name: string) => OfficePackage.load(new Uint8Array(readFileSync(join(DIR, name))))

async function recorded(doc: Parameters<typeof getPaintables>[0]) {
  const pages = await getPaintables(doc, ON)
  try {
    return { diagnostics: pages.mathDiagnostics, text: (await buildTextIndex(pages)).pages[0].lines.map(line => line.text).join('\n') }
  } finally { pages.dispose() }
}

describe('the recorded text of Office-authored equations drawn as paths', () => {
  it('folds math-italic letters to ASCII in boxA and boxB of the real slide and sheet', async () => {
    const slide = await recorded(await parsePptx(await load('slide-equations.pptx')))
    const sheet = await recorded(await parseXlsx(await load('drawing-equations.xlsx')))
    for (const file of [slide, sheet]) {
      // boxC keeps its fallback (one diagnostic); boxA and boxB are drawn natively and record folded text.
      expect(file.diagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
      expect(file.text).toContain('Area = πr^2cm')
      expect(file.text).toContain('x=(−b±√(b^2−4ac))/(2a)')
      expect(file.text).not.toContain('𝑐𝑚')
    }
    // Excel's own fallback text for boxC is drawn as text: it keeps the code points Excel wrote.
    expect(sheet.text).toContain('𝑎_9 𝑥^9')
  }, 120_000)
})

const M = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const equation = (inner: string) => parseXml(`<m:oMath ${M}>${inner}</m:oMath>`)
const run = (text: string) => `<m:r><m:t>${text}</m:t></m:r>`

describe('drawnEquationText folding', () => {
  it('maps Mathematical Alphanumeric Symbols and their letterlike holes to plain letters and digits', () => {
    // Italic, bold, script, fraktur, double-struck, monospace letters; bold digits; the holes ℎ ℬ ℰ ℱ ℋ ℐ ℒ ℳ ℛ ℯ ℊ ℴ ℭ ℌ ℑ ℜ ℨ ℂ ℍ ℕ ℙ ℚ ℝ ℤ.
    const node = equation(run('𝑎𝐛𝒸𝔡𝕖𝚏𝟒𝟗ℎℬℰℱℋℐℒℳℛℯℊℴℭℌℑℜℨℂℍℕℙℚℝℤ'))
    expect(drawnEquationText(node)).toBe('abcdef49hBEFHILMRegoCHIRZCHNPQRZ')
  })

  it('leaves everything else as written: other letterlike symbols, operators, superscripts, plain Greek', () => {
    const node = equation(run('ℓℏ∑²½ﬁπ𝛼'))
    expect(drawnEquationText(node)).toBe('ℓℏ∑²½ﬁπα')
  })

  it("Word's linear text is unchanged by the fold", () => {
    const node = equation(run('𝑐𝑚') + run('4ac'))
    expect(ommlLinearText(node)).toBe('𝑐𝑚4ac')
  })
})
