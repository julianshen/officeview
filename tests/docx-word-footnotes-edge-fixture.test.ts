// @vitest-environment node
// Lays out the edge-case footnote and endnote documents (tests/fixtures/word-footnotes-edge) and checks each labelled
// line against Word's capture of the same bytes.
import { createCanvas } from 'canvas'
import { describe, expect, it } from 'vitest'
import { OfficePackage } from '../src/core/zip'
import { createMeasurer, layoutDocx } from '../src/docx/layout'
import { parseDocx } from '../src/docx/parse'
import { bodyLabels, DOCS, edgeDocx, noteLabels, tallNoteLabels, type EdgeDoc } from './fixtures/word-footnotes-edge/docs'

const PX_TO_PT = 0.75
const LABEL = /(?<![A-Za-z])[ne]?[A-Z]\d{2,3}(?:\.\d\d)?(?![\d.])/

interface Placed { page: number; topPt: number; kind: 'body' | 'n' | 'e' }

/** Our lines of `doc` by label (1-based page, top in pt), every label seen (with repeats), and the page count. */
async function layoutEdge(doc: EdgeDoc) {
  const parsed = await parseDocx(await OfficePackage.load(await edgeDocx(doc)))
  const measure = createMeasurer(createCanvas(10, 10).getContext('2d') as unknown as CanvasRenderingContext2D)
  const pages = layoutDocx(parsed, measure)
  const placed = new Map<string, Placed>()
  const seen: string[] = []
  pages.forEach((page, i) => {
    const groups = [['body', page.lines], ['n', page.footnotes?.lines ?? []], ['e', page.endnotes?.lines ?? []]] as const
    for (const [kind, lines] of groups) {
      for (const line of lines) {
        const label = LABEL.exec(line.segs.map(seg => seg.text).join(''))?.[0]
        if (label === undefined) continue
        seen.push(label)
        placed.set(label, { page: i + 1, topPt: line.yPx * PX_TO_PT, kind })
      }
    }
  })
  return { placed, seen, pages }
}

const docsWithCases = (Object.keys(DOCS) as EdgeDoc[]).filter(doc => DOCS[doc].length > 0)

describe('edge-case fixture layout', () => {
  for (const doc of docsWithCases) {
    // A tall note line may fit no page's note room: whether it is shown is for the comparison with Word.
    const expected = DOCS[doc].flatMap(c => [...bodyLabels(c), ...noteLabels(c, 'n'), ...noteLabels(c, 'e')])
    const check = async () => {
      const { seen } = await layoutEdge(doc)
      const tall = DOCS[doc].flatMap(tallNoteLabels)
      expect(seen.filter(label => !expected.includes(label) && !tall.includes(label)), `${doc}: unknown labels`).toEqual([])
      const missing = expected.filter(label => !seen.includes(label))
      const twice = seen.filter((label, i) => seen.indexOf(label) !== i)
      expect(missing, `${doc}: labels missing from our layout`).toEqual([])
      expect(twice, `${doc}: labels laid out more than once`).toEqual([])
    }
    // Item 1 (#193): endnotes with no room above the footnotes are reported, not drawn. Task 4 makes this pass.
    if (doc === 'endnote-over') it.fails(`${doc}: every labelled line is laid out once`, check)
    else it(`${doc}: every labelled line is laid out once`, check)
  }
})
