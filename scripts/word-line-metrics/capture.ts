/**
 * Word line placement capture for tests/fixtures/word-line-metrics.
 *   bun scripts/word-line-metrics/capture.ts docx <out.docx>        the cases, one per page, for Word
 *   (open in Word, save as PDF, rasterise each page at 720 dpi: raster <pdf> <prefix> 10)
 *   bun scripts/word-line-metrics/capture.ts measure <prefix> <word version>   prints measurements.json
 * A line's baseline is the bottom of its ink (capital H only), in pt below the top margin. pitchPt averages the
 * paragraph's line pitch; mixed and empty-mark cases are checked line by line from baselinesPt instead.
 */
import JSZip from 'jszip'
import { createCanvas, loadImage } from 'canvas'
import { writeFileSync } from 'node:fs'
import { documentXml, LINE_CASES, TOP_MARGIN_TWIPS } from '../../tests/fixtures/word-line-metrics/docs'

const DPI = 720
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`

async function inkBands(path: string): Promise<Array<[number, number]>> {
  const img = await loadImage(path)
  const c = createCanvas(img.width, img.height)
  const ctx = c.getContext('2d')
  ctx.drawImage(img, 0, 0)
  const d = ctx.getImageData(0, 0, img.width, img.height).data
  const bands: Array<[number, number]> = []
  let start = -1
  for (let y = 0; y < img.height; y++) {
    let ink = false
    for (let x = 0; x < img.width && !ink; x++) { const i = (y * img.width + x) * 4; if (d[i] < 128) ink = true }
    if (ink && start < 0) start = y
    if (!ink && start >= 0) { bands.push([start, y]); start = -1 }
  }
  return bands
}

const [mode, arg, version] = process.argv.slice(2)
if (mode === 'docx') {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', RELS)
  zip.file('word/document.xml', documentXml(LINE_CASES))
  writeFileSync(arg, await zip.generateAsync({ type: 'uint8array' }))
} else if (mode === 'measure') {
  const pt = (px: number) => +(px * 72 / DPI).toFixed(3)
  const top = TOP_MARGIN_TWIPS / 20
  const cases = []
  for (const [i, c] of LINE_CASES.entries()) {
    // band bottoms are the first ink-free row: the baseline
    const baselines = (await inkBands(`${arg}-${i + 1}.png`)).map(b => pt(b[1]))
    const rel = baselines.map(b => +(b - top).toFixed(3))
    // every line of a uniform case shares one pitch; averaging over the paragraph beats the 0.1 pt pixel step
    const pitch = (rel[rel.length - 1] - rel[0]) / (rel.length - 1)
    cases.push({ name: c.name, pitchPt: +pitch.toFixed(3), firstBaselinePt: rel[0], baselinesPt: rel })
  }
  const by = (n: string) => cases.find(c => c.name === n)!
  const single = by('single-calibri')
  const frac = (n: string) => +((by(n).firstBaselinePt - single.firstBaselinePt) / (by(n).pitchPt - single.pitchPt)).toFixed(3)
  console.log(JSON.stringify({
    word: version, date: new Date().toISOString().slice(0, 10), dpi: DPI,
    autoExtraAbove: frac('auto-200'), autoExtraAboveCheck: frac('auto-150'), atLeastExtraAbove: frac('atleast-high'),
    cases,
  }, null, 2))
} else throw new Error('usage: capture.ts docx <out> | measure <png prefix> <word version>')
