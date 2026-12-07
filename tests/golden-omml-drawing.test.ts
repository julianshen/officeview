// @vitest-environment node
/**
 * Native PowerPoint equations: three goldens (tests/goldens/omml-drawing/). The name starts with `golden` so CI's Linux
 * run excludes it with the other Mac-recorded goldens (tests/golden*.test.ts). Goldens follow tests/golden.test.ts:
 * a missing one is recorded on the first run, OFFICEVIEW_STRICT_GOLDEN=1 fails instead. The first two crop the boxes
 * of the Office-authored slide (tests/fixtures/omml-office/); the real-file diagnostics are checked everywhere by
 * tests/drawing-omml-office-fixture.test.ts.
 */
import { existsSync, mkdirSync, readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { loadImage } from 'canvas'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { parsePptx } from '../src/pptx/parse'
import type { PptxDocument } from '../src/pptx/types'
import { getPaintables, type PaintOptions } from '../src/render/paint'
import { diffBitmaps, loadPng, renderPaintables, savePng, type Bitmap } from '../src/test/pixel-diff'

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const GOLDEN_DIR = join(ROOT, 'tests/goldens/omml-drawing')
const THRESHOLD = 8 // per-channel AA forgiveness, as tests/golden.test.ts
const MAX_RATIO = 0.005
const strict = process.env.OFFICEVIEW_STRICT_GOLDEN === '1'
const EMU = 9525
const MARGIN = 12 // px around a cropped box
const PAINT_MS = 120_000

const fontBytes = async () => new Uint8Array(readFileSync(join(ROOT, 'packages/omml/fonts/STIXTwoMath-Regular.otf')))
const OPTIONS: PaintOptions = { officeMath: true, mathFont: fontBytes, decodeImage: async bytes => loadImage(Buffer.from(bytes)) as never }
const officePptx = () => new Uint8Array(readFileSync(join(ROOT, 'tests/fixtures/omml-office/slide-equations.pptx')))

/** A slide the way PowerPoint writes an equation text box with "shrink text on overflow": the 28 pt runs are scaled by `fontScale`. */
const AUTOFIT_SLIDE = (() => {
  const rPr = '<a:rPr lang="en-US" sz="2800" i="1"><a:latin typeface="Cambria Math"/></a:rPr>'
  const run = (t: string) => `<m:r>${rPr}<m:t>${t}</m:t></m:r>`
  const sub = (base: string, s: string) => `<m:sSub><m:e>${run(base)}</m:e><m:sub>${run(s)}</m:sub></m:sSub>`
  const sup = (base: string, s: string) => `<m:sSup><m:e>${run(base)}</m:e><m:sup>${run(s)}</m:sup></m:sSup>`
  const equation = `<m:oMath>${run('𝑦=')}${sub('𝑎', '0')}${run('+')}${sub('𝑎', '1')}${run('𝑥+')}${sub('𝑎', '2')}${sup('𝑥', '2')}${run('+')}${sub('𝑎', '3')}${sup('𝑥', '3')}</m:oMath>`
  const xfrm = '<a:xfrm><a:off x="508000" y="508000"/><a:ext cx="3302000" cy="889000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><p:sp><p:nvSpPr><p:cNvPr id="2" name="shrunk"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}<a:noFill/></p:spPr><p:txBody><a:bodyPr vert="horz" rtlCol="0"><a:normAutofit fontScale="62500" lnSpcReduction="10000"/></a:bodyPr><a:lstStyle/><a:p><a14:m><m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">${equation}</m:oMathPara></a14:m></a:p></p:txBody></p:sp></mc:Choice>` +
    `<mc:Fallback><p:sp><p:nvSpPr><p:cNvPr id="2" name="shrunk"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm}<a:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t> </a:t></a:r></a:p></p:txBody></p:sp></mc:Fallback></mc:AlternateContent></p:spTree></p:cSld></p:sld>`
})()

async function autofitDeck(): Promise<PptxDocument> {
  const zip = await JSZip.loadAsync(officePptx())
  zip.file('ppt/slides/slide1.xml', AUTOFIT_SLIDE)
  return parsePptx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
}

/** The part of a bitmap inside `box` (slide pixels), grown by MARGIN and clipped to the bitmap. */
function crop(bitmap: Bitmap, box: { x0: number; y0: number; x1: number; y1: number }): Bitmap {
  const x0 = Math.max(0, box.x0 - MARGIN), y0 = Math.max(0, box.y0 - MARGIN)
  const x1 = Math.min(bitmap.width, box.x1 + MARGIN), y1 = Math.min(bitmap.height, box.y1 + MARGIN)
  const data = new Uint8ClampedArray((x1 - x0) * (y1 - y0) * 4)
  for (let y = y0; y < y1; y++) data.set(bitmap.data.subarray((y * bitmap.width + x0) * 4, (y * bitmap.width + x1) * 4), (y - y0) * (x1 - x0) * 4)
  return { width: x1 - x0, height: y1 - y0, data }
}

/**
 * Renders unit 0 with the flag on and crops the boxes of the shapes at `indexes` (a shape is the saved picture of its
 * equation box; the parser keeps no names). A refused equation can never be recorded as a golden: `refused` is how
 * many shapes of the slide are expected to keep their picture (the Office slide's boxC), none for the others.
 */
async function render(doc: PptxDocument, indexes: number[], refused = 0): Promise<Bitmap[]> {
  const pages = await getPaintables(doc, OPTIONS)
  try {
    expect(pages.mathDiagnostics ?? []).toHaveLength(refused)
    const [bitmap] = await renderPaintables(pages)
    const scale = bitmap.width / (doc.slideWidthEmu / EMU)
    return indexes.map(index => {
      const shape = doc.slides[0].shapes[index]
      return crop(bitmap, { x0: Math.floor(shape.xEmu / EMU * scale), y0: Math.floor(shape.yEmu / EMU * scale), x1: Math.ceil((shape.xEmu + shape.widthEmu) / EMU * scale), y1: Math.ceil((shape.yEmu + shape.heightEmu) / EMU * scale) })
    })
  } finally { pages.dispose() }
}

async function matchGolden(name: string, actual: Bitmap) {
  const goldenPath = join(GOLDEN_DIR, `${name}.png`)
  if (!existsSync(goldenPath)) {
    if (strict) throw new Error(`missing golden ${goldenPath} (strict mode): record it first`)
    mkdirSync(GOLDEN_DIR, { recursive: true })
    await savePng(actual, goldenPath)
    console.warn(`[golden] auto-recorded ${goldenPath}`)
    return
  }
  const golden = await loadPng(goldenPath)
  expect([actual.width, actual.height], `size of ${goldenPath}`).toEqual([golden.width, golden.height])
  const d = diffBitmaps(golden, actual, THRESHOLD)
  expect(d.ratio, `${d.changedPixels.toLocaleString()} px changed: inspect ${goldenPath} against the actual`).toBeLessThanOrEqual(MAX_RATIO)
}

describe('golden slides for native PowerPoint equations', () => {
  it('text-and-equation matches golden (Office boxA: a sentence with an inline equation)', async () => {
    const doc = await parsePptx(await OfficePackage.load(officePptx()))
    const [actual] = await render(doc, [0], 1)
    await matchGolden('text-and-equation', actual)
  }, PAINT_MS)

  it('display-equation matches golden (Office boxB: a display equation, centred as Office centres it)', async () => {
    const doc = await parsePptx(await OfficePackage.load(officePptx()))
    const [actual] = await render(doc, [1], 1)
    await matchGolden('display-equation', actual)
  }, PAINT_MS)

  it('autofit-equation matches golden (normAutofit fontScale 62500, the equation fits at that scale)', async () => {
    const [actual] = await render(await autofitDeck(), [0])
    await matchGolden('autofit-equation', actual)
  }, PAINT_MS)
})
