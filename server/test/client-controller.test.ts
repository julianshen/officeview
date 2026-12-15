/**
 * LLM assistant Stage 2b Task 1: the streamed controller reads a page's text through the server copy op with the
 * page's corner points (controller/remoteText.ts pageRange), against the real server. Pins the spike's findings: a
 * page's text exactly, a paragraph crossing a page break split at the break, a slide's boxes top to bottom, a table's
 * cells in reading order; and the error mapping of the copy op's refusals.
 *
 * Task 3 (tiles-mode sheets): a `cells` read is one `sheet-copy` of the clipped rectangle (clipSheetArea), its TSV
 * mapped back to source cells (sheetCellsOf) by the visible rows and columns: a hidden row, a hidden column, a merged
 * range and a field holding a tab and a newline.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { buildDocx, buildPptx, buildXlsx } from '../../src/testdata/ooxml-builders'
import { openRemoteDocument } from '../../src/stream/remote/open'
import type { RemoteOfficeDoc } from '../../src/stream/remote/remote-doc'
import { clipSheetArea, pageRange, sheetCellsOf, viewerErrorOf } from '../../src/components/controller/remoteText'
import { CELLS_MAX } from '../../src/components/controller/cells'
import type { StreamSheetLayout } from '../../src/stream/sheet-wire'
import type { AuthDecision } from '../src/hooks'
import { serverBackend } from '../src/backend'
import { ORIGIN, disposePool, start } from './harness'
import { patchSheetXml, patchXlsx, setRowAttrs } from './sheet-fixtures'

afterAll(async () => { await disposePool() })
const backend = serverBackend()
const client = (s: { url: string }) => new WebSocket(s.url, { headers: { Origin: ORIGIN } } as never)

async function open(o: Parameters<typeof start>[0]) {
  const h = await start(o)
  const doc = await openRemoteDocument({ kind: 'stream', url: h.url }, { client, backend })
  return { doc, stop: () => { doc.close(); h.stop() } }
}
const pageText = (doc: RemoteOfficeDoc, n: number) => doc.copy(pageRange(doc.manifest.units.list, n))

/** Paragraph p holds words `p.000` … `p.119`: every word is unique and says which paragraph it belongs to. */
const WORDS = 120
const longParas = (count: number) => Array.from({ length: count }, (_, p) => ({
  runs: [{ text: Array.from({ length: WORDS }, (_, w) => `w${p}.${String(w).padStart(3, '0')}`).join(' ') }],
}))
const words = (text: string) => text.split(/\s+/).filter(Boolean)
const NAMES = ['Alfa', 'Bravo', 'Charlie', 'Delta', 'Echo']
const paragraphsDoc = () => buildDocx(NAMES.map((n) => ({ runs: [{ text: `Item ${n} sits here.` }] })))
const FULL: AuthDecision['policy'] = { copy: 'full' }
const capped = (maxParagraphs: number): AuthDecision['policy'] => ({ copy: { maxParagraphs } })

describe('a page read through the server copy op (pageRange)', () => {
  test('each page of a multi-page docx returns exactly its own text; a paragraph crossing a break is split at it', async () => {
    const { doc, stop } = await open({ doc: await buildDocx(longParas(12)), policy: FULL })
    const count = doc.manifest.units.list.length
    expect(count).toBeGreaterThan(1)
    const pages: string[][] = []
    for (let n = 0; n < count; n++) pages.push(words(await pageText(doc, n)))
    // Every word once, in order, across the pages: no page repeats or loses another's text.
    expect(pages.flat()).toEqual(longParas(12).flatMap((p) => words(p.runs[0]!.text)))
    for (const page of pages) expect(page.length).toBeGreaterThan(0)
    // The break after page 0 falls inside a paragraph: its last word and page 1's first word are neighbours in one paragraph.
    const last = pages[0]![pages[0]!.length - 1]!, first = pages[1]![0]!
    const [lp, lw] = last.slice(1).split('.').map(Number), [fp, fw] = first.slice(1).split('.').map(Number)
    expect([fp, fw]).toEqual([lp, lw! + 1])
    stop()
  }, 60_000)

  test("a slide's text boxes come back top to bottom, not in XML order", async () => {
    const { doc, stop } = await open({
      policy: FULL,
      doc: await buildPptx([
        { off: ['457200', '4114800'], ext: ['8229600', '914400'], paragraphs: [{ runs: [{ text: 'Lower box' }] }] },
        { off: ['457200', '457200'], ext: ['8229600', '914400'], paragraphs: [{ runs: [{ text: 'Upper box' }] }] },
      ]),
    })
    const text = await pageText(doc, 0)
    expect(text).toContain('Upper box')
    expect(text.indexOf('Upper box')).toBeLessThan(text.indexOf('Lower box'))
    stop()
  }, 60_000)

  test("a docx table's cells come back in reading order", async () => {
    const cell = (text: string) => ({ paragraphs: [{ runs: [{ text }] }] })
    const { doc, stop } = await open({
      policy: FULL,
      doc: await buildDocx([{ runs: [{ text: 'Before the table' }] }], [{
        gridCols: ['2400', '2400'],
        rows: [{ cells: [cell('North west'), cell('North east')] }, { cells: [cell('South west'), cell('South east')] }],
      }]),
    })
    const text = await pageText(doc, 0)
    const at = ['Before the table', 'North west', 'North east', 'South west', 'South east'].map((s) => text.indexOf(s))
    expect(at.every((i) => i >= 0)).toBe(true)
    expect(at).toEqual([...at].sort((a, b) => a - b))
    stop()
  }, 60_000)
})

describe('viewerErrorOf over the real refusals', () => {
  test('a page over the copy cap is too-large', async () => {
    const { doc, stop } = await open({ doc: await paragraphsDoc(), policy: capped(1) })
    const e = await pageText(doc, 0).then(() => undefined, viewerErrorOf)
    expect(e?.error).toBe('too-large')
    expect(e?.message).toContain('1')
    stop()
  }, 60_000)

  test('copy off by policy is text-unavailable', async () => {
    const { doc, stop } = await open({ doc: await paragraphsDoc(), policy: { copy: false } })
    expect(doc.manifest.can.copy).toBe(false)
    const e = await pageText(doc, 0).then(() => undefined, viewerErrorOf)
    expect(e?.error).toBe('text-unavailable')
    stop()
  }, 60_000)
})

describe('a tiles-mode cells read through the server copy op (clipSheetArea, sheetCellsOf)', () => {
  /**
   * Sheet "Data", A1:E4: row 2 hidden, column B hidden (zero width), C1:D1 merged. A3 holds a tab, C3 a newline, D3
   * quotes; A4 a number.
   */
  async function workbook() {
    const strings = ['alpha', 'secret-b1', 'merged', 'e1', 'secret-a2', 'secret-c2', 'tab\there', 'secret-b3', 'line\nbreak', 'quote "q"', 'end']
    const s = (text: string) => ({ t: 's' as const, v: strings.indexOf(text) })
    const bytes = await buildXlsx([{
      name: 'Data',
      cols: '<col min="2" max="2" width="12" hidden="1" customWidth="1"/>',
      merges: ['C1:D1'],
      rows: [
        { r: 1, cells: [{ ref: 'A1', ...s('alpha') }, { ref: 'B1', ...s('secret-b1') }, { ref: 'C1', ...s('merged') }, { ref: 'E1', ...s('e1') }] },
        { r: 2, cells: [{ ref: 'A2', ...s('secret-a2') }, { ref: 'C2', ...s('secret-c2') }] },
        { r: 3, cells: [{ ref: 'A3', ...s('tab\there') }, { ref: 'B3', ...s('secret-b3') }, { ref: 'C3', ...s('line\nbreak') }, { ref: 'D3', ...s('quote "q"') }] },
        { r: 4, cells: [{ ref: 'A4', v: 42 }, { ref: 'E4', ...s('end') }] },
      ],
    }], strings)
    return patchXlsx(bytes, (zip) => patchSheetXml(zip, 0, (xml) => setRowAttrs(xml, [2], { hidden: '1' })))
  }
  const inRuns = (runs: StreamSheetLayout['collapsedRows'], i: number) => runs.some((r) => i >= r.start && i <= r.end)

  test('the mapped cells are the visible cells the person would copy, by source ref', async () => {
    const { doc, stop } = await open({ doc: await workbook(), policy: FULL })
    const sheets = doc.sheets!
    expect(doc.manifest.sheetView).toBe(1)
    const sheetId = sheets.list[0]!.sheetId
    const layout = await sheets.layout(sheetId)
    const area = clipSheetArea({ top: 0, left: 0, bottom: 9, right: 9 }, layout.used, (r) => !inRuns(layout.collapsedRows, r), (c) => !inRuns(layout.collapsedCols, c), CELLS_MAX)
    expect(area).toEqual({ rows: [0, 2, 3], cols: [0, 2, 3, 4], truncated: false })
    // The person's copy of the same rectangle: one range, the hidden row and column inside it.
    const tsv = await sheets.view!.copy(sheetId, layout.viewGen, { active: [0, 0], anchor: [0, 0], ranges: [{ rows: [[0, 3]], cols: [[0, 4]] }] })
    const cells = sheetCellsOf(tsv, area.rows, area.cols)
    expect(cells).toEqual([
      { row: 0, col: 0, text: 'alpha' }, { row: 0, col: 2, text: 'merged' }, { row: 0, col: 4, text: 'e1' },
      { row: 2, col: 0, text: 'tab\there' }, { row: 2, col: 2, text: 'line\nbreak' }, { row: 2, col: 3, text: 'quote "q"' },
      { row: 3, col: 0, text: '42' }, { row: 3, col: 4, text: 'end' },
    ])
    stop()
  }, 60_000)
})
