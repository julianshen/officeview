// @vitest-environment node
/**
 * Native Word equations: the real Word fixture and three golden pages (tests/goldens/omml-docx/). Goldens follow
 * tests/golden.test.ts: a missing one is recorded on the first run, OFFICEVIEW_STRICT_GOLDEN=1 fails instead.
 */
import { existsSync, mkdirSync, readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx, type Segment } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'
import { getPaintables } from '../src/render/paint'
import { diffBitmaps, loadPng, renderPaintables, savePng } from '../src/test/pixel-diff'

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const GOLDEN_DIR = join(ROOT, 'tests/goldens/omml-docx')
const THRESHOLD = 8 // per-channel AA forgiveness, as tests/golden.test.ts
const MAX_RATIO = 0.005
const strict = process.env.OFFICEVIEW_STRICT_GOLDEN === '1'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const wr = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const mr = (t: string) => `<m:r><m:t>${t}</m:t></m:r>`
const jcPr = (jc: string) => `<m:oMathParaPr><m:jc m:val="${jc}"/></m:oMathParaPr>`
const frac = (num: string, den: string) => `<m:f><m:num>${mr(num)}</m:num><m:den>${mr(den)}</m:den></m:f>`
const sup = (base: string, exp: string) => `<m:sSup><m:e>${mr(base)}</m:e><m:sup>${mr(exp)}</m:sup></m:sSup>`
/** A 1-inch-margin page, `widthPx` by `heightPx` outside the margins' 96 px: small pages keep the goldens small. */
const section = (widthPx: number, heightPx: number) => `<w:sectPr><w:pgSz w:w="${widthPx * 15}" w:h="${heightPx * 15}"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="360" w:footer="360"/></w:sectPr>`

async function docxOf(documentXml: string) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', ROOT_RELS)
  zip.file('word/document.xml', documentXml)
  return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}
const bodyDoc = (body: string) => docxOf(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}</w:body></w:document>`)
const fontBytes = () => new Uint8Array(readFileSync(join(ROOT, 'packages/omml/fonts/STIXTwoMath-Regular.otf')))

describe('the real Word equations fixture', () => {
  it('lays out with officeMath: no linear fallback, and every equation is a math segment', async () => {
    const doc = await docxOf(readFileSync(join(ROOT, 'packages/omml/tests/fixtures/word-equations.document.xml'), 'utf8'))
    const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
    const pages = layoutDocx(doc, measure, { math: mathContextOf(doc, await loadMathFont(async () => fontBytes())) })
    expect(pages.flatMap(page => page.diagnostics ?? [])).not.toContain('math-linear-fallback')
    expect(pages.flatMap(page => page.diagnostics ?? [])).toEqual([])
    const segs = pages.flatMap(page => page.lines.flatMap(line => line.segs))
    const math = segs.filter((seg): seg is Segment => seg.math !== undefined)
    // Seven inline equations (each after its label) and the display sin θ.
    expect(math.length).toBe(8)
    expect(math.every(seg => seg.math!.width > 0 && seg.text.length > 0)).toBe(true)
    // Every equation of the file is drawn: none is left as a text segment carrying its linear text.
    const linear = ['E=mc^2', '∑_(i=1)^n i', '∫_0^1 f(x)dx', '√(3&x)']
    for (const text of linear) expect(math.some(seg => seg.text === text), text).toBe(true)
    expect(segs.filter(seg => seg.math === undefined).map(seg => seg.text).join('')).not.toMatch(/E=mc/)
  })
})

interface Golden { name: string; body: string }
const goldens: Golden[] = [
  {
    name: 'inline-in-a-sentence',
    body: `<w:p>${wr('The energy ')}<m:oMath>${mr('E=m')}${sup('c', '2')}</m:oMath>${wr(' and the root ')}<m:oMath>${mr('x=')}<m:f><m:num>${mr('-b±')}<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${sup('b', '2')}${mr('-4ac')}</m:e></m:rad></m:num><m:den>${mr('2a')}</m:den></m:f></m:oMath>${wr(' sit inside one sentence, followed by a sum ')}<m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>${mr('i=1')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('i')}</m:e></m:nary></m:oMath>${wr(' that stays on the line.')}</w:p>${section(480, 200)}`,
  },
  {
    name: 'display-centred',
    body: `<w:p>${wr('Centred, then a group of two:')}</w:p>` +
      `<w:p><m:oMathPara>${jcPr('center')}<m:oMath>${mr('x+y=z')}</m:oMath></m:oMathPara></w:p>` +
      `<w:p><m:oMathPara>${jcPr('centerGroup')}<m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b+c+d+e=')}${frac('p', 'q')}</m:oMath></m:oMathPara></w:p>${section(480, 280)}`,
  },
  {
    name: 'display-broken-across-lines',
    body: `<w:p>${wr('A long sum wraps at its operators:')}</w:p><w:p><m:oMathPara><m:oMath>${mr('abcdefghijklmnopqrstuvwxyz'.split('').join('+'))}</m:oMath></m:oMathPara></w:p>${section(360, 260)}`,
  },
]

describe('golden pages for native Word equations', () => {
  for (const { name, body } of goldens) {
    it(`${name} matches golden`, async () => {
      const doc = await bodyDoc(body)
      const paintables = await getPaintables(doc, { officeMath: true, mathFont: async () => fontBytes() })
      expect(paintables.length).toBe(1)
      const [actual] = await renderPaintables(paintables as never)
      const goldenPath = join(GOLDEN_DIR, `${name}.0.png`)
      if (!existsSync(goldenPath)) {
        if (strict) throw new Error(`missing golden ${goldenPath} (strict mode): record it first`)
        mkdirSync(GOLDEN_DIR, { recursive: true })
        await savePng(actual, goldenPath)
        console.warn(`[golden] auto-recorded ${goldenPath}`)
        return
      }
      const d = diffBitmaps(await loadPng(goldenPath), actual, THRESHOLD)
      expect(d.ratio, `${d.changedPixels.toLocaleString()} px changed: inspect ${goldenPath} against the actual`).toBeLessThanOrEqual(MAX_RATIO)
    })
  }
})
