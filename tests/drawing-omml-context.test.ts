// @vitest-environment node
/**
 * The math context for PowerPoint and Excel drawings: loaded only with `officeMath` and an equation alternate, once,
 * and a failed load becomes one diagnostic per slide or sheet while every saved picture stays.
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { DEFAULT_MATH_SETTINGS, parseMathSettings } from '@officeview/omml'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { hasMathAlternates } from '../src/drawing/math-alternates'
import { loadMathFont, mathContextFor, mathContextOf } from '../src/docx/math-font'
import { ommlNode } from '../src/docx/omml'
import { parseDocx } from '../src/docx/parse'
import { parsePptx } from '../src/pptx/parse'
import type { PptxDocument } from '../src/pptx/types'
import { getPaintables } from '../src/render/paint'
import { buildChartDocument, type ChartDocFormat, type ChartDocObject } from '../src/testdata/chart-gallery'
import { parseXlsx } from '../src/xlsx/parse'
import type { XlsxDocument } from '../src/xlsx/types'

const PNG = Uint8Array.from(Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==', 'base64'))
const equation = (name: string): ChartDocObject => ({ name, choice: 'omml', fallback: PNG })
const bytes = () => new Uint8Array(readFileSync(join(process.cwd(), 'packages/omml/fonts/STIXTwoMath-Regular.otf')))

/** A font reader that counts its reads (and can fail). */
function counting(fail = false) {
  const reader = Object.assign(async (): Promise<Uint8Array> => {
    reader.reads++
    if (fail) throw new Error('offline')
    return bytes()
  }, { reads: 0 })
  return reader
}

async function open(format: 'pptx', objects: ChartDocObject[]): Promise<PptxDocument>
async function open(format: 'xlsx', objects: ChartDocObject[]): Promise<XlsxDocument>
async function open(format: ChartDocFormat, objects: ChartDocObject[]): Promise<PptxDocument | XlsxDocument> {
  const pkg = await OfficePackage.load(await buildChartDocument(format, objects))
  return format === 'pptx' ? parsePptx(pkg) : parseXlsx(pkg)
}
/** Five equations at four a slide: two slides, the second with one. */
const FIVE = ['a', 'b', 'c', 'd', 'e'].map(equation)
/** A paint prepares fonts, appearance and charts on first use: slow on a loaded machine. */
const PAINT_MS = 120_000
const chartFree = (): ChartDocObject => ({ name: 'plain', choice: 'model3D' })

describe('the math context is loaded only when it is needed', () => {
  it('loads nothing without the flag or without an equation', async () => {
    const withEquation = await open('pptx', [equation('eq')])
    const noFlag = counting()
    ;(await getPaintables(withEquation, { mathFont: noFlag })).dispose()
    expect(noFlag.reads).toBe(0)

    const none = await open('pptx', [])
    const noEquation = counting()
    ;(await getPaintables(none, { officeMath: true, mathFont: noEquation })).dispose()
    expect(noEquation.reads).toBe(0)

    const sheet = await open('xlsx', [equation('eq')])
    const noFlagSheet = counting()
    ;(await getPaintables(sheet, { mathFont: noFlagSheet })).dispose()
    expect(noFlagSheet.reads).toBe(0)
  }, PAINT_MS)

  it('loads the font once for a flag-on slide deck with equations', async () => {
    const doc = await open('pptx', FIVE)
    expect(doc.slides.length).toBe(2)
    const reader = counting()
    const pages = await getPaintables(doc, { officeMath: true, mathFont: reader })
    expect(pages).toHaveLength(2)
    expect(reader.reads).toBe(1)
    expect('mathDiagnostics' in pages).toBe(false)
    pages.dispose()
  }, PAINT_MS)

  it('loads the font once for a flag-on workbook with equations', async () => {
    const doc = await open('xlsx', [equation('eq')])
    const reader = counting()
    const pages = await getPaintables(doc, { officeMath: true, mathFont: reader })
    expect(reader.reads).toBe(1)
    expect('mathDiagnostics' in pages).toBe(false)
    pages.dispose()
  }, PAINT_MS)
})

describe('a font that cannot load', () => {
  it('turns a failed font load into one diagnostic per unit and keeps every picture', async () => {
    const doc = await open('pptx', FIVE)
    const reader = counting(true)
    const pages = await getPaintables(doc, { officeMath: true, mathFont: reader })
    expect(pages).toHaveLength(2)
    expect(pages.mathDiagnostics).toEqual([
      { unit: 0, kind: 'math-picture-fallback', message: expect.stringMatching(/^Equations shown as Office's saved picture: .*offline/) },
      { unit: 1, kind: 'math-picture-fallback', message: expect.stringMatching(/^Equations shown as Office's saved picture: .*offline/) },
    ])
    pages.dispose()
  }, PAINT_MS)

  it('names only the units that hold an equation', async () => {
    const doc = await open('pptx', [chartFree(), chartFree(), chartFree(), chartFree(), equation('late')])
    expect(doc.slides.length).toBe(2)
    const pages = await getPaintables(doc, { officeMath: true, mathFont: counting(true) })
    expect(pages.mathDiagnostics?.map(d => d.unit)).toEqual([1])
    pages.dispose()
  }, PAINT_MS)

  it('reports a workbook sheet once however many equations it holds', async () => {
    const doc = await open('xlsx', [equation('a'), equation('b')])
    const pages = await getPaintables(doc, { officeMath: true, mathFont: counting(true) })
    expect(pages.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.stringContaining('offline') }])
    pages.dispose()
  }, PAINT_MS)
})

describe('hasMathAlternates', () => {
  it('sees an alternate on a shape, inside a group, and none otherwise', () => {
    const alternate = { choice: [], fallbackCount: 1 }
    expect(hasMathAlternates([])).toBe(false)
    expect(hasMathAlternates([{}, { children: [{}] }])).toBe(false)
    expect(hasMathAlternates([{}, { mathAlternate: alternate }])).toBe(true)
    expect(hasMathAlternates([{ children: [{}, { children: [{ mathAlternate: alternate }] }] }])).toBe(true)
  })
})

describe('the Word math context', () => {
  const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
  const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
  const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
  async function load(settingsXml?: string) {
    const zip = new JSZip()
    zip.file('[Content_Types].xml', TYPES)
    zip.file('_rels/.rels', ROOT_RELS)
    zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body><w:p/></w:body></w:document>`)
    if (settingsXml) zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}>${settingsXml}</w:settings>`)
    return parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
  }

  it('keeps the Word math context unchanged', async () => {
    const font = await loadMathFont(async () => bytes())
    const plain = await load()
    expect(mathContextOf(plain, font).settings).toBe(DEFAULT_MATH_SETTINGS)
    const set = await load('<m:mathPr><m:brkBin m:val="after"/></m:mathPr>')
    expect(set.mathPr).toBeDefined()
    expect(mathContextOf(set, font).settings).toEqual(parseMathSettings(ommlNode(set.mathPr!, 'mathPr')))
    expect(mathContextOf(set, font).settings).not.toEqual(DEFAULT_MATH_SETTINGS)
    // PowerPoint and Excel have no m:mathPr: the package's defaults.
    expect(mathContextFor(font).settings).toBe(DEFAULT_MATH_SETTINGS)
  })
})
