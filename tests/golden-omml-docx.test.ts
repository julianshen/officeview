// @vitest-environment node
/**
 * Native Word equations: three golden pages (tests/goldens/omml-docx/). The name starts with `golden` so CI's Linux
 * run excludes it with the other Mac-recorded goldens (tests/golden*.test.ts). Goldens follow tests/golden.test.ts:
 * a missing one is recorded on the first run, OFFICEVIEW_STRICT_GOLDEN=1 fails instead. The real Word fixture lives in
 * tests/docx-omml-word-fixture.test.ts, which runs everywhere.
 */
import { existsSync, mkdirSync, readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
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

interface Golden { name: string; body: string; equations: number }
const goldens: Golden[] = [
  {
    name: 'inline-in-a-sentence',
    body: `<w:p>${wr('The energy ')}<m:oMath>${mr('E=m')}${sup('c', '2')}</m:oMath>${wr(' and the root ')}<m:oMath>${mr('x=')}<m:f><m:num>${mr('-b±')}<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/><m:e>${sup('b', '2')}${mr('-4ac')}</m:e></m:rad></m:num><m:den>${mr('2a')}</m:den></m:f></m:oMath>${wr(' sit inside one sentence, followed by a sum ')}<m:oMath><m:nary><m:naryPr><m:chr m:val="∑"/></m:naryPr><m:sub>${mr('i=1')}</m:sub><m:sup>${mr('n')}</m:sup><m:e>${mr('i')}</m:e></m:nary></m:oMath>${wr(' that stays on the line.')}</w:p>${section(480, 200)}`,
    equations: 3,
  },
  {
    name: 'display-centred',
    body: `<w:p>${wr('Centred, then a group of two:')}</w:p>` +
      `<w:p><m:oMathPara>${jcPr('center')}<m:oMath>${mr('x+y=z')}</m:oMath></m:oMathPara></w:p>` +
      `<w:p><m:oMathPara>${jcPr('centerGroup')}<m:oMath>${mr('a=1')}</m:oMath><m:oMath>${mr('b+c+d+e=')}${frac('p', 'q')}</m:oMath></m:oMathPara></w:p>${section(480, 280)}`,
    equations: 3,
  },
  {
    name: 'display-broken-across-lines',
    body: `<w:p>${wr('A long sum wraps at its operators:')}</w:p><w:p><m:oMathPara><m:oMath>${mr('abcdefghijklmnopqrstuvwxyz'.split('').join('+'))}</m:oMath></m:oMathPara></w:p>${section(360, 260)}`,
    equations: 1,
  },
]

describe('golden pages for native Word equations', () => {
  for (const { name, body, equations } of goldens) {
    it(`${name} matches golden`, async () => {
      const doc = await bodyDoc(body)
      // The page must really draw its equations: a font fallback or a refusal can never be recorded as a golden.
      const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
      const pages = layoutDocx(doc, measure, { math: mathContextOf(doc, await loadMathFont(async () => fontBytes())) })
      expect(pages.length).toBe(1)
      expect(pages[0].diagnostics ?? []).toEqual([])
      const segs = pages[0].lines.flatMap(line => line.segs)
      expect(segs.filter(seg => seg.run.math !== undefined && seg.math === undefined)).toEqual([])
      expect(segs.filter(seg => seg.math !== undefined && seg.text.length > 0).length).toBe(equations)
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
