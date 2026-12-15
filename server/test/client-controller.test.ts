/**
 * LLM assistant Stage 2b Task 1: the streamed controller reads a page's text through the server copy op with the
 * page's corner points (controller/remoteText.ts pageRange), against the real server. Pins the spike's findings: a
 * page's text exactly, a paragraph crossing a page break split at the break, a slide's boxes top to bottom, a table's
 * cells in reading order; and the error mapping of the copy op's refusals.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { buildDocx, buildPptx } from '../../src/testdata/ooxml-builders'
import { openRemoteDocument } from '../../src/stream/remote/open'
import type { RemoteOfficeDoc } from '../../src/stream/remote/remote-doc'
import { pageRange, viewerErrorOf } from '../../src/components/controller/remoteText'
import type { AuthDecision } from '../src/hooks'
import { serverBackend } from '../src/backend'
import { ORIGIN, disposePool, start } from './harness'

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
