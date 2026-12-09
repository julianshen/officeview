// @vitest-environment node
// Lays out the Word capture's cases (tests/fixtures/word-line-metrics) and checks every line's baseline against
// Word 16.115's, within 0.3 pt. Word wraps the H words at its own widths, so only the lines both have are compared.
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { documentXml, LINE_CASES, TOP_MARGIN_TWIPS } from './fixtures/word-line-metrics/docs'
import measurements from './fixtures/word-line-metrics/measurements.json'

const TOLERANCE_PT = 0.3
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`

async function baselinesPt(name: string): Promise<number[]> {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', TYPES)
  zip.file('_rels/.rels', RELS)
  zip.file('word/document.xml', documentXml([LINE_CASES.find(c => c.name === name)!]))
  const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  // lines without text (the empty paragraph) leave no ink in Word's capture
  return layoutDocx(doc, measure)[0].lines.filter(line => line.segs.length > 0).map(line => line.baselinePx! * 0.75 - TOP_MARGIN_TWIPS / 20)
}

describe('line baselines match Word 16.115', () => {
  it('captures every case', () => {
    expect(measurements.cases.map(c => c.name).sort()).toEqual(LINE_CASES.map(c => c.name).sort())
  })

  it.each(measurements.cases.map(c => [c.name, c] as const))('%s', async (name, word) => {
    const ours = await baselinesPt(name)
    const n = Math.min(ours.length, word.baselinesPt.length)
    expect(n).toBeGreaterThanOrEqual(2)
    for (let i = 0; i < n; i++) expect(Math.abs(ours[i] - word.baselinesPt[i]), `${name} line ${i + 1}: ours ${ours[i].toFixed(2)} pt, Word ${word.baselinesPt[i]} pt`).toBeLessThanOrEqual(TOLERANCE_PT)
  })
})
