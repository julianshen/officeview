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
import { parseXml, parseXmlOrdered } from '../src/core/xml'
import { OMML_TEXT_DEPTH_LIMIT, drawnEquationText, ommlLinearText } from '../src/docx/math-text'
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
  it('maps only the automatic math italic (and its ℎ hole) to plain letters, keeping other styles as written', () => {
    // Italic 𝑎 and the hole ℎ fold; bold, script, fraktur, double-struck, monospace letters, bold digits and the other holes ℬ ℰ ℱ ℋ ℐ ℒ ℳ ℛ ℯ ℊ ℴ ℭ ℌ ℑ ℜ ℨ ℂ ℍ ℕ ℙ ℚ ℝ ℤ stay.
    const node = equation(run('𝑎𝐛𝒸𝔡𝕖𝚏𝟒𝟗ℎℬℰℱℋℐℒℳℛℯℊℴℭℌℑℜℨℂℍℕℙℚℝℤ'))
    expect(drawnEquationText(node)).toBe('a𝐛𝒸𝔡𝕖𝚏𝟒𝟗hℬℰℱℋℐℒℳℛℯℊℴℭℌℑℜℨℂℍℕℙℚℝℤ')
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

describe('drawnEquationText past the nesting depth it reads structurally', () => {
  it('drops a hidden n-ary limit and radical degree at every depth, the first flat-read element included', () => {
    const nary = '<m:nary><m:naryPr><m:chr m:val="∑"/><m:subHide/></m:naryPr><m:sub><m:r><m:t>HIDDENLIM</m:t></m:r></m:sub><m:sup><m:r><m:t>n</m:t></m:r></m:sup><m:e><m:r><m:t>k</m:t></m:r></m:e></m:nary>'
    const rad = '<m:rad><m:radPr><m:degHide/></m:radPr><m:deg><m:r><m:t>HIDDENDEG</m:t></m:r></m:deg><m:e><m:r><m:t>q</m:t></m:r></m:e></m:rad>'
    // box/e nesting counts one text level per tag: n pairs put the n-ary and radical at level 2n + 1, so n = 32 makes
    // them the first elements read flat (OMML_TEXT_DEPTH_LIMIT 64). The XML parser accepts about 100 nested tags.
    expect(2 * 32 + 1).toBe(OMML_TEXT_DEPTH_LIMIT + 1)
    for (let levels = 28; levels <= 40; levels++) {
      const nested = '<m:box><m:e>'.repeat(levels) + nary + rad + '</m:e></m:box>'.repeat(levels)
      const text = drawnEquationText(parseXmlOrdered(`<m:oMath ${M}>${nested}</m:oMath>`))
      expect(text, `${levels} levels`).toContain('k')
      expect(text, `${levels} levels`).toContain('q')
      expect(text, `${levels} levels`).not.toContain('HIDDENLIM')
      expect(text, `${levels} levels`).not.toContain('HIDDENDEG')
    }
  })
})
