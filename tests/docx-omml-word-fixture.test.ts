// @vitest-environment node
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { parse, toLinearText } from '@officeview/omml'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { loadMathFont, mathContextOf } from '../src/docx/math-font'
import { parseDocx } from '../src/docx/parse'

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
const TYPES = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
const ROOT_RELS = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
const ROOT = process.cwd()

describe('the real Word equations fixture (word/document.xml authored in Word for the web)', () => {
  it('lays out with officeMath: no fallback, and every equation of the file is a math segment', async () => {
    const xml = readFileSync(join(ROOT, 'packages/omml/tests/fixtures/word-equations.document.xml'), 'utf8')
    // Each m:oMath element, whether inline or inside an m:oMathPara (the pattern does not match m:oMathPara itself).
    const equations = [...xml.matchAll(/<m:oMath[ >][\s\S]*?<\/m:oMath>/g)].map(match => match[0].replace('<m:oMath', `<m:oMath ${NS}`))
    expect(equations.length).toBe(8)
    const expected = equations.map(source => {
      const tree = parse(source)
      if ('refused' in tree) throw new Error(`the package refuses a fixture equation: ${tree.reason}`)
      return toLinearText(tree)
    })

    const zip = new JSZip()
    zip.file('[Content_Types].xml', TYPES)
    zip.file('_rels/.rels', ROOT_RELS)
    zip.file('word/document.xml', xml)
    const doc = await parseDocx(await OfficePackage.load(await zip.generateAsync({ type: 'uint8array' })))
    const font = await loadMathFont(async () => new Uint8Array(readFileSync(join(ROOT, 'packages/omml/fonts/STIXTwoMath-Regular.otf'))))
    const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
    const pages = layoutDocx(doc, measure, { math: mathContextOf(doc, font) })

    expect(pages.flatMap(page => page.diagnostics ?? [])).toEqual([])
    const segs = pages.flatMap(page => page.lines.flatMap(line => line.segs))
    expect(segs.filter(seg => seg.run.math !== undefined && seg.math === undefined)).toEqual([])
    const math = segs.filter(seg => seg.math !== undefined)
    expect(math.every(seg => seg.math!.width > 0)).toBe(true)
    // In document order, one segment per equation, each carrying the package's linear text.
    expect(math.map(seg => seg.text)).toEqual(expected)
  })
})
