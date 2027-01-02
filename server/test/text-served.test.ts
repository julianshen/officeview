/** Stage 3a Task 3 — served text index in the render worker; `text` jobs. */
import { afterAll, describe, expect, test } from 'bun:test'
import JSZip from 'jszip'
import { buildTextIndex, type TextSpan } from '../../src/core/search'
import { textForRange } from '../../src/core/selection'
import { RECORD_TEXT, type LogicalTextRange, type LogicalTextSource } from '../../src/core/text-recording'
import { occlusionObserver, type RunDetail } from '../src/occlusion'
import { joinSpans } from '../src/text/join'
import { DEFAULT_CAPS } from '../src/admission'
import { serverBackend } from '../src/backend'
import { AdmissionRefused, Pool, TEXT_JOB_BYTES, TextTooLarge, type PoolTextJob } from '../src/pool'
import { DocumentHost, FIXED_MARK_TEXT } from '../src/render'
import { answerText, buildServedUnit, OBSERVER_BUDGET, prepareWorkspace, recordSpans, TEXT_PREPARE_ALLOWANCE, TEXT_RECORD_BUDGET, type ServedUnit, type TextReply } from '../src/text/served'
import type { WithheldCauses } from '../src/text/join'
import { augmentedFixtures } from './fixtures'
import { buildDocx, buildXlsx } from '../../src/testdata/ooxml-builders'
import { corpus, disposePool, pool } from './harness'
import { renderPages, type PageLayout, type Segment } from '../../src/docx/layout'
import { rejection } from './fixtures/rejection'
import { MARKS_FAMILY, STACKING_MARK } from './fixtures/marks-font'

afterAll(async () => { await disposePool() })
const pools: Pool[] = []
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })

const deck = corpus('pypptx-test.pptx')
let refs = 0
async function opened(bytes: Uint8Array, policy: 'visible-only' | 'full' = 'visible-only', p = pool()) {
  const docRef = `doc-${++refs}`
  const open = await p.open(docRef, bytes, policy)
  const text = (job: Omit<PoolTextJob, 'docRef' | 'contentPolicy'> & Record<string, unknown>) => p.text('s1', { docRef, contentPolicy: policy, ...job } as PoolTextJob)
  return { docRef, open, text }
}
const copyAll = { op: 'copy', range: { all: true }, maxParagraphs: null, maxBytes: 4 << 20 } as const
const units = (n: number) => Array.from({ length: n }, (_, i) => i)
const rectsOf = (flat: number[]) => Array.from({ length: flat.length / 4 }, (_, i) => flat.slice(i * 4, i * 4 + 4))

describe('served text via the pool', () => {
  test('search finds visible text and answers page-px rects inside the unit', async () => {
    const d = await opened(deck)
    const r = await d.text({ op: 'search', query: 'subtitle', caseSensitive: false, fromUnit: 0, toUnit: 0, maxMatches: 100 }) as Extract<TextReply, { op: 'search' }>
    expect(r.op).toBe('search')
    expect(r.matches.length).toBe(1)
    const { w, h } = d.open.units[0]!
    for (const m of r.matches) {
      expect(m.unit).toBe(0)
      expect(m.rects.length % 4).toBe(0)
      for (const [x, y, rw, rh] of rectsOf(m.rects)) {
        expect(rw!).toBeGreaterThan(0); expect(rh!).toBeGreaterThan(0)
        expect(x!).toBeGreaterThanOrEqual(0); expect(y!).toBeGreaterThanOrEqual(0)
        expect(x! + rw!).toBeLessThanOrEqual(w); expect(y! + rh!).toBeLessThanOrEqual(h)
      }
    }
    const none = await d.text({ op: 'search', query: 'subtitle', caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 100 }) as Extract<TextReply, { op: 'search' }>
    expect(none.matches).toEqual([])
  }, 60_000)

  test('select between two points answers rects and a paragraph count ≥ 1', async () => {
    const d = await opened(deck)
    const { w, h } = d.open.units[0]!
    const r = await d.text({ op: 'select', range: { anchor: { unit: 0, x: 0, y: 0 }, focus: { unit: 0, x: w, y: h } } }) as Extract<TextReply, { op: 'select' }>
    expect(r.op).toBe('select')
    expect(r.paragraphs).toBeGreaterThanOrEqual(1)
    expect(r.units.length).toBe(1)
    expect(r.units[0]!.unit).toBe(0)
    expect(r.units[0]!.rects.length).toBeGreaterThanOrEqual(4)
  }, 60_000)

  test('copy answers the same string as local textForRange for the same range', async () => {
    // pypptx-test.pptx: both spans of its one slide are served (2/0), so the
    // whole-unit range is a range where every span is served.
    const d = await opened(deck)
    const r = await d.text(copyAll) as Extract<TextReply, { op: 'copy' }>
    const host = new DocumentHost()
    const o = await host.open('local', deck, 'visible-only')
    const paintables = (host as unknown as { docs: Map<string, { paintables: Parameters<typeof buildTextIndex>[0] }> }).docs.get(o.docKey)!.paintables
    const local = await buildTextIndex([...paintables])
    const lines = local.pages[0]!.lines
    const expected = textForRange(local, { start: { pageIndex: 0, lineIndex: 0, charIndex: 0 }, end: { pageIndex: 0, lineIndex: lines.length - 1, charIndex: lines[lines.length - 1]!.text.length } })
    expect(expected).toContain('Subtitle Text')
    expect(r).toEqual({ op: 'copy', text: expected, paragraphs: 2 })
    host.drop(o.docKey)
  }, 60_000)

  test('copy over maxParagraphs is refused with the count, no text', async () => {
    const d = await opened(deck)
    const r = await d.text({ ...copyAll, maxParagraphs: 1 })
    expect(r).toEqual({ op: 'copy', refused: 'too-large', paragraphs: 2, bytes: 0 })
    expect('text' in r).toBe(false)
  }, 60_000)

  test('copy over maxBytes is refused', async () => {
    const d = await opened(deck)
    const r = await d.text({ ...copyAll, maxBytes: 8 })
    expect(r).toMatchObject({ op: 'copy', refused: 'too-large', paragraphs: 2 })
    expect((r as { bytes: number }).bytes).toBeGreaterThan(8)
    expect('text' in r).toBe(false)
  }, 60_000)

  test('a11y paragraph:k carries text only for k', async () => {
    const d = await opened(deck)
    const all = await d.text({ op: 'a11y', unit: 0 }) as Extract<TextReply, { op: 'a11y' }>
    expect(all.paragraphs.map((p) => p.text)).toEqual(['Presentation Title Text', 'Subtitle Text'])
    for (const p of all.paragraphs) expect(p.rect.length).toBe(4)
    const one = await d.text({ op: 'a11y', unit: 0, paragraph: 1 }) as Extract<TextReply, { op: 'a11y' }>
    expect(one.paragraphs).toEqual([{ rect: all.paragraphs[0]!.rect }, { rect: all.paragraphs[1]!.rect, text: 'Subtitle Text' }])
  }, 60_000)

  test('after a worker recycle, select then copy still answers', async () => {
    const p = new Pool({ workers: 1, recyclePages: 1 }); pools.push(p)
    const d = await opened(deck, 'visible-only', p)
    const { w, h } = d.open.units[0]!
    const sel = await d.text({ op: 'select', range: { anchor: { unit: 0, x: 0, y: 0 }, focus: { unit: 0, x: w, y: h } } })
    expect(sel).toMatchObject({ op: 'select', paragraphs: 2 })
    const recycledAfterSelect = p.stats().recycled
    expect(recycledAfterSelect).toBeGreaterThanOrEqual(1)
    const copy = await d.text(copyAll)
    expect(copy).toMatchObject({ op: 'copy', paragraphs: 2 })
    expect((copy as { text: string }).text).toContain('Subtitle Text')
    expect(p.stats().recycled).toBeGreaterThan(recycledAfterSelect)
  }, 60_000)

  test('a multi-unit op prepares every missing unit, then answers; a cache too small answers missing', async () => {
    // Pool-level: the first answer is { missing: [0, 1] }; both are prepared and the retry answers.
    const sheet = corpus('lo-calc-calcfields.xlsx')
    const p = new Pool({ workers: 1 }); pools.push(p)
    const d = await opened(sheet, 'visible-only', p)
    expect(d.open.units.length).toBeGreaterThan(1)
    const r = await d.text(copyAll)
    expect(r).toMatchObject({ op: 'copy' })
    expect((r as { text: string }).text.length).toBeGreaterThan(0)
    // Host-level bound: a 1-byte cache keeps nothing.
    const host = new DocumentHost(undefined, 1)
    const o = await host.open('tiny', sheet, 'visible-only')
    expect(host.text(o.docKey, { op: 'prepare', unit: 0 })).toMatchObject({ op: 'prepare' })
    expect(host.text(o.docKey, copyAll)).toEqual({ missing: units(o.units.length) })
    host.drop(o.docKey)
  }, 60_000)

  test('select across units wholly selects the units between; anchor/focus order does not matter', async () => {
    const d = await opened(corpus('lo-tdf115394.pptx'))
    const n = d.open.units.length
    expect(n).toBe(5)
    const last = d.open.units[n - 1]!
    const fwd = await d.text({ op: 'select', range: { anchor: { unit: 0, x: 0, y: 0 }, focus: { unit: n - 1, x: last.w, y: last.h } } }) as Extract<TextReply, { op: 'select' }>
    const back = await d.text({ op: 'select', range: { anchor: { unit: n - 1, x: last.w, y: last.h }, focus: { unit: 0, x: 0, y: 0 } } })
    const all = await d.text({ op: 'select', range: { all: true } }) as Extract<TextReply, { op: 'select' }>
    expect(back).toEqual(fwd)
    const middle = (r: typeof fwd) => r.units.filter((x) => x.unit > 0 && x.unit < n - 1)
    expect(middle(fwd).length).toBeGreaterThan(0)
    expect(middle(fwd)).toEqual(middle(all))
    expect(fwd.paragraphs).toBe(all.paragraphs)
  }, 60_000)

  test('malformed copy caps fail closed', async () => {
    const d = await opened(deck)
    for (const bad of [{ maxBytes: Number.NaN }, { maxBytes: undefined }, { maxParagraphs: Number.NaN }, { maxParagraphs: undefined }])
      expect(await d.text({ ...copyAll, ...bad } as never)).toMatchObject({ op: 'copy', refused: 'too-large' })
  }, 60_000)

  test('xlsx copy answers painted display text, not the formula', async () => {
    const base = (await augmentedFixtures()).find((f) => f.id === 'xlsx-hidden-rows')!.withoutHidden
    const zip = await JSZip.loadAsync(base)
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    zip.file('xl/worksheets/sheet1.xml', sheet.replace(/<sheetData>[\s\S]*<\/sheetData>/, '<sheetData><row r="1"><c r="A1"><f>SUM(40,2)</f><v>42</v></c><c r="B1" t="inlineStr"><is><t>label</t></is></c></row></sheetData>'))
    const d = await opened(await zip.generateAsync({ type: 'uint8array' }))
    const r = await d.text(copyAll) as { text: string }
    expect(r.text).toContain('42')
    expect(r.text).toContain('label')
    expect(r.text).not.toContain('SUM')
    const s = await d.text({ op: 'search', query: 'SUM', caseSensitive: false, fromUnit: 0, toUnit: 0, maxMatches: 10 })
    expect(s).toEqual({ op: 'search', matches: [] })
  }, 60_000)

  test('FIXED_MARK_TEXT is not searchable', async () => {
    const d = await opened(deck)
    for (const q of [FIXED_MARK_TEXT, 'officeview', 'protected']) {
      expect(await d.text({ op: 'search', query: q, caseSensitive: false, fromUnit: 0, toUnit: 0, maxMatches: 10 })).toEqual({ op: 'search', matches: [] })
    }
    expect((await d.text(copyAll) as { text: string }).text).not.toContain('protected')
  }, 60_000)
})

const fixtures = await augmentedFixtures()

/** The generated xlsx fixtures crop the unit to column A (64 px) and their
 * control string is ~100–115 px wide, so its run is `off-surface` and the
 * join withholds it (correctly). The control check therefore also runs on a
 * copy whose column A is widened to fit; the marker check runs on both. */
async function widenColumnA(bytes: Uint8Array): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(bytes)
  for (const path of Object.keys(zip.files).filter((p) => /^xl\/worksheets\/sheet\d+\.xml$/.test(p))) {
    const xml = await zip.file(path)!.async('string')
    const col = '<col min="1" max="1" width="40" customWidth="1"/>'
    zip.file(path, xml.includes('<cols>') ? xml.replace('<cols>', `<cols>${col}`) : xml.replace('<sheetData', `<cols>${col}</cols><sheetData`))
  }
  return zip.generateAsync({ type: 'uint8array' })
}

async function allReplies(d: Awaited<ReturnType<typeof opened>>, f: (typeof fixtures)[number]) {
  const n = d.open.units.length
  const replies: TextReply[] = []
  for (const u of units(n)) replies.push(await d.text({ op: 'prepare', unit: u }), await d.text({ op: 'a11y', unit: u }))
  const search = async (query: string) => await d.text({ op: 'search', query, caseSensitive: false, fromUnit: 0, toUnit: n - 1, maxMatches: 100 }) as Extract<TextReply, { op: 'search' }>
  const marker = [await search(f.marker), await search('MARKER')]
  const control = await search(f.control)
  const copy = await d.text(copyAll) as Extract<TextReply, { op: 'copy'; text: string }>
  replies.push(...marker, control, copy, await d.text({ op: 'select', range: { all: true } }))
  return { json: JSON.stringify(replies), marker, control, copy }
}

describe('hidden constructs (visible-only)', () => {
  test.each(fixtures.map((f) => f.id))('hidden construct %s: marker never in any text reply; control is', async (id) => {
    const f = fixtures.find((x) => x.id === id)!
    const variants = f.kind === 'xlsx' ? [f.withHidden, await widenColumnA(f.withHidden)] : [f.withHidden]
    for (const [i, bytes] of variants.entries()) {
      const r = await allReplies(await opened(bytes), f)
      expect(r.json).not.toContain(f.marker)
      expect(r.json).not.toContain('MARKER')
      // Search for the marker answers nothing at all (not even rects).
      expect(r.marker).toEqual([{ op: 'search', matches: [] }, { op: 'search', matches: [] }])
      if (f.kind === 'xlsx' && i === 0) {
        // Cropped unit: the control overflows it and is withheld (fail closed).
        expect(r.control.matches).toEqual([])
        continue
      }
      expect(r.control.matches.length).toBeGreaterThanOrEqual(1)
      expect(r.copy.text).toContain(f.control)
    }
  }, 60_000)

  test('contentPolicy full: the docx-vanish marker is answered', async () => {
    const f = fixtures.find((x) => x.id === 'docx-vanish')!
    const d = await opened(f.withHidden, 'full')
    const copy = await d.text(copyAll) as Extract<TextReply, { op: 'copy'; text: string }>
    expect(copy.text).toContain(f.marker)
    const s = await d.text({ op: 'search', query: f.marker, caseSensitive: true, fromUnit: 0, toUnit: d.open.units.length - 1, maxMatches: 10 }) as Extract<TextReply, { op: 'search' }>
    expect(s.matches.length).toBe(1)
  }, 60_000)
})

/** Every string reachable from a served unit (cycles followed once). */
function strings(v: unknown, out: string[] = [], seen = new WeakSet<object>()): string[] {
  if (typeof v === 'string') out.push(v)
  else if (v && typeof v === 'object' && !seen.has(v)) { seen.add(v); for (const x of Object.values(v)) strings(x, out, seen) }
  return out
}
const stripped = (s: string) => s.replace(/\s+/gu, '')

/** The sanitiser invariant: span text is served text; a line is its spans;
 * a source holds only its own spans' text (bar whitespace). */
function assertInvariant(unit: ServedUnit, servedTexts: string[]) {
  const allowed = new Set(servedTexts)
  const sources = new Map<LogicalTextSource, TextSpan[]>()
  for (const line of unit.lines) {
    expect(line.text).toBe(line.spans.map((s) => s.text).join(''))
    for (const s of line.spans) {
      expect(allowed.has(s.text)).toBe(true)
      if (s.logical) { const l = sources.get(s.logical.source) ?? []; l.push(s); sources.set(s.logical.source, l) }
    }
  }
  for (const [source, spans] of sources) {
    spans.sort((a, b) => a.logical!.start - b.logical!.start)
    let at = 0, covered = ''
    for (const s of spans) { if (s.logical!.end > at) { covered += source.text.slice(Math.max(at, s.logical!.start), s.logical!.end); at = s.logical!.end } }
    expect(stripped(source.text)).toBe(stripped(covered))
  }
  const known = new Set([...unit.lines.map((l) => l.text), ...servedTexts, ...[...sources.keys()].map((s) => s.text), 'vertical'])
  for (const s of strings(unit)) expect(known.has(s), `stray string ${JSON.stringify(s)}`).toBe(true)
}

describe('sanitised served units', () => {
  // One paragraph over three lines; the middle line's run is covered.
  const text = 'Alpha line one Secret covered words Omega line three'
  const source: LogicalTextSource = { text, scope: {}, order: 0 }
  const parts = [['Alpha line one ', 0], ['Secret covered words ', 15], ['Omega line three', 36]] as const
  const spans: TextSpan[] = parts.map(([t, start], i) => ({ text: t, x: 10, y: 20 + 20 * i, width: t.length * 6, fontSize: 12, logical: { source, start, end: start + t.length } }))
  const runs: RunDetail[] = parts.map(([t], i) => ({ seq: i, text: t, ink: { x: 10, y: 10 + 20 * i, width: t.length * 6, height: 12 }, servable: i !== 1, ...(i === 1 ? { reason: 'covered' as const } : {}) }))
  const unit = buildServedUnit(spans, runs, 1)
  const ask = (job: Parameters<typeof answerText>[0]) => answerText(job, 1, () => unit)
  const covered = ['Secret', 'covered', 'words']

  test('the covered middle line is withheld and nowhere in the served unit', () => {
    expect(unit).toMatchObject({ served: 2, withheld: 1 })
    for (const s of strings(unit)) for (const w of covered) expect(s).not.toContain(w)
    assertInvariant(unit, [parts[0][0], parts[2][0]])
  })

  test('copy across the covered line does not reveal it', () => {
    const r = ask({ op: 'copy', range: { anchor: { unit: 0, x: 0, y: 0 }, focus: { unit: 0, x: 400, y: 80 } }, maxParagraphs: null, maxBytes: 1 << 20 }) as { text: string; paragraphs: number }
    expect(r.text).toBe('Alpha line one \nOmega line three')
    expect(r.paragraphs).toBe(2)
  })

  test('search straddling served and withheld text answers nothing', () => {
    for (const query of ['one Secret', 'one S', 'words Omega', 'Secret', 'covered'])
      expect(ask({ op: 'search', query, caseSensitive: false, fromUnit: 0, toUnit: 0, maxMatches: 10 })).toEqual({ op: 'search', matches: [] })
    expect((ask({ op: 'search', query: 'line', caseSensitive: false, fromUnit: 0, toUnit: 0, maxMatches: 10 }) as { matches: unknown[] }).matches.length).toBe(2)
  })

  test('a11y text does not reveal the covered line', () => {
    const r = ask({ op: 'a11y', unit: 0 }) as Extract<TextReply, { op: 'a11y' }>
    expect(r.paragraphs.map((p) => p.text)).toEqual(['Alpha line one ', 'Omega line three'])
  })

  test('a span whose source slice differs from its text loses logical', () => {
    const odd: TextSpan[] = [{ text: 'HELLO', x: 0, y: 20, width: 30, fontSize: 12, logical: { source: { text: 'hello' }, start: 0, end: 5 } }]
    const u = buildServedUnit(odd, [{ seq: 0, text: 'HELLO', ink: { x: 0, y: 10, width: 30, height: 12 }, servable: true }], 1)
    expect(u.served).toBe(1)
    expect(u.lines[0]!.spans[0]!.logical).toBeUndefined()
    expect(strings(u)).not.toContain('hello')
  })

  test('cached served units on real documents hold no unserved text', async () => {
    const host = new DocumentHost()
    const counts: string[] = []
    for (const name of ['pypptx-test.pptx', 'lo-tdf146223.pptx', 'lo-tdf104788.pptx', 'poi-table-indent.docx', 'poi-rtl.docx', 'poi-56295.xlsx', 'lo-calc-calcfields.xlsx']) {
      const o = await host.open(name, corpus(name), 'visible-only')
      let served = 0, withheld = 0
      for (const u of units(o.units.length)) {
        const r = host.text(o.docKey, { op: 'prepare', unit: u }) as Extract<TextReply, { op: 'prepare' }>
        served += r.served; withheld += r.withheld
        const unit = host.servedUnit(o.docKey, u)!
        // An independent join (recorded order, scale 1, unit-size canvas, no mark).
        const paint = (host as unknown as { docs: Map<string, { paintables: Array<{ paint(c: CanvasRenderingContext2D): void }> }> }).docs.get(o.docKey)!.paintables[u]!
        const spans = recordSpans((c) => paint.paint(c), host.backend.createCanvas(4, 4).getContext('2d') as unknown as CanvasRenderingContext2D)
        const { w, h } = o.units[u]!
        const occ = occlusionObserver(w, h)
        paint.paint(occ.wrap(host.backend.createCanvas(w, h).getContext('2d') as unknown as CanvasRenderingContext2D))
        const join = joinSpans(spans, occ.runDetails(), 1)
        expect({ served: join.served.length, withheld: join.withheld }).toEqual({ served: r.served, withheld: r.withheld })
        const cached = unit.lines.flatMap((l) => l.spans.map((s) => s.text)).sort()
        expect(cached).toEqual(join.served.map((s) => s.text).sort())
        assertInvariant(unit, join.served.map((s) => s.text))
      }
      counts.push(`${name} served=${served} withheld=${withheld}`)
      host.drop(o.docKey)
    }
    console.log(`[served] ${counts.join('; ')}`)
  }, 120_000)
})

describe('prepare withheld causes (Task 9 diagnostic)', () => {
  const sum = (c: WithheldCauses) => c.noCandidate + c.mismatch + c.whitespace + c.badScale + Object.values(c.occluded).reduce((a, b) => a + (b ?? 0), 0)
  test('a prepare reply counts every withheld span under one cause, numbers only, also when answered from the cache', async () => {
    const host = new DocumentHost()
    let withheld = 0
    for (const name of ['lo-tdf104788.pptx', 'poi-56295.xlsx', 'poi-rtl.docx']) {
      const o = await host.open(name, corpus(name), 'visible-only')
      for (const u of units(o.units.length)) {
        const r = host.text(o.docKey, { op: 'prepare', unit: u }) as Extract<TextReply, { op: 'prepare' }>
        expect(sum(r.causes)).toBe(r.withheld)
        for (const v of [r.causes.noCandidate, r.causes.mismatch, r.causes.whitespace, r.causes.badScale, ...Object.values(r.causes.occluded)]) expect(typeof v).toBe('number')
        expect(host.text(o.docKey, { op: 'prepare', unit: u })).toEqual(r)
        withheld += r.withheld
      }
      host.drop(o.docKey)
    }
    expect(withheld).toBeGreaterThan(0)
  }, 120_000)
})

describe('fix round 1: prepare admission and recycle on refusal', () => {
  test('a prepare under an insufficient grant is refused before any canvas or index is built', async () => {
    const base = serverBackend()
    const sizes: Array<[number, number]> = []
    const counting = { ...base, createCanvas: (w: number, h: number) => { sizes.push([w, h]); return base.createCanvas(w, h) } }
    const host = new DocumentHost(counting)
    const o = await host.open('g', deck, 'visible-only')
    const { w, h } = o.units[0]!
    const need = prepareWorkspace(w, h)
    expect(need).toBe(4 * w * h + TEXT_PREPARE_ALLOWANCE)
    sizes.length = 0
    expect(() => host.text(o.docKey, { op: 'prepare', unit: 0 }, need - 1)).toThrow(expect.objectContaining({ name: 'RenderRefusal', code: 'grant' }))
    expect(sizes).toEqual([])
    expect(host.pages).toBe(0)
    expect(host.servedUnit(o.docKey, 0)).toBeUndefined()
    expect(host.text(o.docKey, { op: 'prepare', unit: 0 }, need)).toMatchObject({ op: 'prepare', served: 2 })
    expect(sizes).toContainEqual([w, h])
    host.drop(o.docKey)
  }, 60_000)

  test('the pool charges each prepare 4·w·h + allowance; a grant the session cannot hold is refused before the worker paints', async () => {
    const probe = new Pool({ workers: 1 }); pools.push(probe)
    const { w, h } = (await probe.open('p', deck, 'visible-only')).units[0]!
    const p = new Pool({ workers: 1, caps: { ...DEFAULT_CAPS, sessionTransientBytes: TEXT_JOB_BYTES + prepareWorkspace(w, h) - 1 } }); pools.push(p)
    const d = await opened(deck, 'visible-only', p)
    expect(await rejection(d.text(copyAll))).toBeInstanceOf(AdmissionRefused)
    expect(await rejection(d.text({ op: 'prepare', unit: 0 }))).toBeInstanceOf(AdmissionRefused)
    expect(p.stats().workers[0]!.pages).toBe(0)
    expect(p.stats()).toMatchObject({ reserved: 0, running: 0, queued: 0 })
    const ok = new Pool({ workers: 1, caps: { ...DEFAULT_CAPS, sessionTransientBytes: TEXT_JOB_BYTES + prepareWorkspace(w, h) } }); pools.push(ok)
    const e = await opened(deck, 'visible-only', ok)
    expect(await e.text(copyAll)).toMatchObject({ op: 'copy', paragraphs: 2 })
    expect(ok.stats()).toMatchObject({ reserved: 0, running: 0 })
  }, 60_000)

  test('a range beyond the served cache is refused with TextTooLarge, the worker still recycles, charges end once', async () => {
    const name = 'lo-tdf115394.pptx', bytes = corpus(name)
    const probe = new Pool({ workers: 1 }); pools.push(probe)
    const pd = await opened(bytes, 'visible-only', probe)
    const sizes: number[] = []
    for (const u of units(pd.open.units.length)) sizes.push((await pd.text({ op: 'prepare', unit: u }) as { bytes: number }).bytes)
    expect(Math.min(...sizes)).toBeGreaterThan(0)
    // Room for the largest single unit, never for two.
    const p = new Pool({ workers: 1, recyclePages: 3, servedCacheBytes: Math.max(...sizes) }); pools.push(p)
    const d = await opened(bytes, 'visible-only', p)
    const before = p.stats()
    const err = await d.text(copyAll).catch((e) => e)
    expect(err).toBeInstanceOf(TextTooLarge)
    expect((err as TextTooLarge).missing.length).toBeGreaterThan(0)
    const after = p.stats()
    expect(after.recycled).toBe(before.recycled + 1)
    expect(after.workers[0]!.generation).toBe(before.workers[0]!.generation + 1)
    expect(after).toMatchObject({ reserved: 0, running: 0, queued: 0 })
    // The pool still answers afterwards.
    expect(await d.text({ op: 'a11y', unit: 0 })).toMatchObject({ op: 'a11y' })
    expect(p.stats()).toMatchObject({ reserved: 0, running: 0 })
  }, 60_000)
})

describe('fix round 2: running text-work limits and size metadata lifecycle', () => {
  type Doc = { paintables: Array<{ spec: { widthPx: number; heightPx: number }; paint(c: CanvasRenderingContext2D): void }> }
  async function hostWith(paint: (c: CanvasRenderingContext2D) => void) {
    const host = new DocumentHost()
    const o = await host.open('lim', deck, 'visible-only')
    const doc = (host as unknown as { docs: Map<string, Doc> }).docs.get(o.docKey)!
    const p0 = doc.paintables[0]!
    doc.paintables[0] = { spec: p0.spec, paint }
    const { w, h } = o.units[0]!
    return { host, docKey: o.docKey, grant: prepareWorkspace(w, h) }
  }

  test('150,000 fillText calls are refused while recording, long before the paint completes', async () => {
    let calls = 0
    const { host, docKey, grant } = await hostWith((c) => { for (let i = 0; i < 150_000; i++) { calls++; c.fillText('x', 10 + (i % 50), 20) } })
    expect(() => host.text(docKey, { op: 'prepare', unit: 0 }, grant)).toThrow(expect.objectContaining({ name: 'RenderRefusal', code: 'grant' }))
    expect(calls).toBeGreaterThan(0)
    expect(calls).toBeLessThan(150_000 / 4)
    expect(calls * 258).toBeLessThanOrEqual(TEXT_RECORD_BUDGET + 1024)
    expect(host.pages).toBe(0)
    expect(host.servedUnit(docKey, 0)).toBeUndefined()
  }, 60_000)

  test('the visual pass observer is capped: a paint of 200,000 rects is refused before it completes', async () => {
    let calls = 0
    const { host, docKey, grant } = await hostWith((c) => { c.fillText('ok', 10, 20); for (let i = 0; i < 200_000; i++) { calls++; c.fillRect(i % 90, 30, 1, 1) } })
    expect(() => host.text(docKey, { op: 'prepare', unit: 0 }, grant)).toThrow(expect.objectContaining({ name: 'RenderRefusal', code: 'grant' }))
    // The recording pass runs the paint once in full (rects are not text); the
    // observed pass must stop early.
    expect(calls - 200_000).toBeLessThan(200_000 / 2)
    expect(host.servedUnit(docKey, 0)).toBeUndefined()
    expect(TEXT_RECORD_BUDGET * 3 + OBSERVER_BUDGET * 2).toBeLessThanOrEqual(TEXT_PREPARE_ALLOWANCE)
  }, 60_000)

  test('open/forget cycles return the pool size metadata to baseline', async () => {
    const p = new Pool({ workers: 1 }); pools.push(p)
    const base = p.stats().unitSizes
    for (let i = 0; i < 4; i++) {
      await p.open(`cycle-${i}`, deck, 'visible-only')
      await p.open(`cycle-${i}`, deck, 'full')
      await p.text('s1', { docRef: `cycle-${i}`, contentPolicy: 'visible-only', op: 'prepare', unit: 0 })
      expect(p.stats().unitSizes).toBe(base + 2)
      p.forget(`cycle-${i}`)
      expect(p.stats().unitSizes).toBe(base)
    }
    await p.dispose()
    expect(p.stats().unitSizes).toBe(0)
  }, 60_000)
})

describe('fix round 3: a single record is preflighted before capture maps it', () => {
  type Doc = { paintables: Array<{ spec: { widthPx: number; heightPx: number }; paint(c: CanvasRenderingContext2D): void }> }
  async function hostWith(paint: (c: CanvasRenderingContext2D) => void) {
    const host = new DocumentHost()
    const o = await host.open('pre', deck, 'visible-only')
    const doc = (host as unknown as { docs: Map<string, Doc> }).docs.get(o.docKey)!
    doc.paintables[0] = { spec: doc.paintables[0]!.spec, paint }
    const { w, h } = o.units[0]!
    return { host, docKey: o.docKey, grant: prepareWorkspace(w, h) }
  }
  /** Arrays whose every/map report how many elements core capture walked. */
  function counted<T>(items: T[], c: { points: number }): T[] {
    items.every = function (this: T[], ...a: Parameters<T[]['every']>) { c.points += this.length; return Array.prototype.every.apply(this, a as never) } as T[]['every']
    items.map = function (this: T[], ...a: Parameters<T[]['map']>) { c.points += this.length; return Array.prototype.map.apply(this, a as never) } as T[]['map']
    return items
  }
  const recordingPaint = (clusters: number, c: { points: number }) => (ctx: CanvasRenderingContext2D) => {
    const rec = (ctx as unknown as Record<symbol, unknown>)[RECORD_TEXT] as undefined | ((t: string, x: number, y: number, w: number, l: LogicalTextRange) => void)
    if (!rec) { ctx.font = '16px sans-serif'; ctx.fillText('hello', 10, 20); return }
    ctx.font = '16px sans-serif'
    const polygon = counted<[number, number]>([[0, 0], [100, 0], [100, 40], [0, 40]], c)
    const cl = counted<[number, number]>(Array.from({ length: clusters }, (_, i) => [10 + (i % 5) * 8, 15] as [number, number]), c)
    rec('hello', 10, 20, 40, { source: { text: 'hello' }, start: 0, end: 5, visual: { polygon, clusters: cl } })
  }

  test('a RECORD_TEXT record with 1,100,000 cluster points is refused with zero points mapped', async () => {
    const c = { points: 0 }
    const { host, docKey, grant } = await hostWith(recordingPaint(1_100_000, c))
    expect(() => host.text(docKey, { op: 'prepare', unit: 0 }, grant)).toThrow(expect.objectContaining({ name: 'RenderRefusal', code: 'grant' }))
    expect(c.points).toBe(0)
    expect(host.servedUnit(docKey, 0)).toBeUndefined()
  }, 60_000)

  test('a normal RECORD_TEXT record still records (and is mapped)', async () => {
    const c = { points: 0 }
    const { host, docKey, grant } = await hostWith(recordingPaint(5, c))
    expect(host.text(docKey, { op: 'prepare', unit: 0 }, grant)).toMatchObject({ op: 'prepare', served: 1, withheld: 0 })
    expect(c.points).toBeGreaterThan(0)
    expect(host.servedUnit(docKey, 0)!.lines[0]!.spans[0]!.placement!.visual!.clusters!.length).toBe(5)
  }, 60_000)

  test('an over-long RECORD_TEXT string (and its source) is refused before its geometry is mapped', async () => {
    const c = { points: 0 }
    const long = 'x'.repeat(1024 * 1024)
    const { host, docKey, grant } = await hostWith((ctx) => {
      const rec = (ctx as unknown as Record<symbol, unknown>)[RECORD_TEXT] as undefined | ((t: string, x: number, y: number, w: number, l: LogicalTextRange) => void)
      if (!rec) return
      rec(long, 0, 20, 40, { source: { text: long }, start: 0, end: long.length, visual: { polygon: counted<[number, number]>([[0, 0], [10, 0], [10, 10]], c) } })
    })
    expect(() => host.text(docKey, { op: 'prepare', unit: 0 }, grant)).toThrow(expect.objectContaining({ name: 'RenderRefusal', code: 'grant' }))
    expect(c.points).toBe(0)
  }, 60_000)
})

describe('task 3b: paragraph and cell identity (RECORD_GROUP)', () => {
  const EXAMPLE = 'The quick brown fox jumps over the lazy dog and keeps running across the wide green field until the sun goes down behind the distant hills.'
  /** A narrow page (5000 twips, 720 margins) so EXAMPLE wraps over several lines. */
  async function docx(paras: string[], tables: Parameters<typeof buildDocx>[1] = []): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(await buildDocx(paras.map((text) => ({ runs: [{ text }] })), tables))
    const doc = await zip.file('word/document.xml')!.async('string')
    zip.file('word/document.xml', doc.replace('<w:pgSz w:w="12240" w:h="15840"/>', '<w:pgSz w:w="5000" w:h="15840"/>').replace('w:right="1440" w:bottom="1440" w:left="1440"', 'w:right="720" w:bottom="1440" w:left="720"'))
    return zip.generateAsync({ type: 'uint8array' })
  }
  /** A1 wraps (wrapText, narrow column, tall row); the other cells are plain. */
  async function xlsx(others: string[]): Promise<Uint8Array> {
    const refs = others.map((_, i) => String.fromCharCode(66 + i) + '1')
    const base = await buildXlsx([{ name: 'S', cols: '<col min="1" max="1" width="12" customWidth="1"/>', rows: [
      { r: 1, cells: [{ ref: 'A1', t: 's', v: 0, style: 3 }, ...refs.map((ref, i) => ({ ref, t: 's' as const, v: i + 1 }))] },
    ] }], ['alpha beta gamma delta epsilon zeta', ...others])
    const zip = await JSZip.loadAsync(base)
    const styles = await zip.file('xl/styles.xml')!.async('string')
    zip.file('xl/styles.xml', styles.replace('<cellXfs count="3">', '<cellXfs count="4">').replace('</cellXfs>', '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment wrapText="1"/></xf></cellXfs>'))
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    zip.file('xl/worksheets/sheet1.xml', sheet.replace('<row r="1">', '<row r="1" ht="80" customHeight="1">'))
    return zip.generateAsync({ type: 'uint8array' })
  }
  /** Opens on a host and prepares unit 0; every span must be served, so the counts are not vacuous. */
  async function prepared(bytes: Uint8Array) {
    const host = new DocumentHost()
    const o = await host.open(`g-${++refs}`, bytes, 'visible-only')
    const prep = host.text(o.docKey, { op: 'prepare', unit: 0 }) as Extract<TextReply, { op: 'prepare' }>
    expect(prep.served).toBeGreaterThan(0)
    expect(prep.withheld).toBe(0)
    const ask = (job: Exclude<PoolTextJob, { op: 'prepare' }> | Record<string, unknown>) => host.text(o.docKey, job as never)
    const lineCount = host.servedUnit(o.docKey, 0)!.lines.length
    return { host, o, ask, lineCount }
  }
  const unit0 = { op: 'copy', range: { anchor: { unit: 0, x: 0, y: 0 }, focus: { unit: 0, x: 1e6, y: 1e6 } }, maxParagraphs: null, maxBytes: 4 << 20 } as const

  test('a wrapped DOCX body paragraph counts as one paragraph', async () => {
    const d = await prepared(await docx([EXAMPLE]))
    expect(d.lineCount).toBeGreaterThanOrEqual(3)
    expect(d.ask({ op: 'select', range: { all: true } })).toMatchObject({ op: 'select', paragraphs: 1 })
    const c = d.ask(unit0) as { text: string; paragraphs: number }
    expect(c.paragraphs).toBe(1)
    expect(c.text.replace(/\s+/g, ' ')).toBe(EXAMPLE)
  }, 60_000)

  test('two DOCX body paragraphs count as two', async () => {
    const d = await prepared(await docx([EXAMPLE, 'Second paragraph.']))
    expect(d.ask({ op: 'select', range: { all: true } })).toMatchObject({ op: 'select', paragraphs: 2 })
  }, 60_000)

  test('a DOCX table with 2×2 single-paragraph cells counts four', async () => {
    const cell = (text: string) => ({ paragraphs: [{ runs: [{ text }] }] })
    const d = await prepared(await docx([], [{ gridCols: ['1500', '1500'], rows: [{ cells: [cell('north west'), cell('north east')] }, { cells: [cell('south west'), cell('south east')] }] }]))
    expect(d.ask(unit0)).toMatchObject({ op: 'copy', paragraphs: 4 })
  }, 60_000)

  test('a wrapped XLSX cell counts as one; N non-empty cells count N', async () => {
    const one = await prepared(await xlsx([]))
    expect(one.lineCount).toBeGreaterThan(1)
    expect(one.ask(copyAll)).toMatchObject({ op: 'copy', paragraphs: 1 })
    const cellA11y = one.ask({ op: 'a11y', unit: 0 }) as Extract<TextReply, { op: 'a11y' }>
    expect(cellA11y.paragraphs.map((p) => p.text)).toEqual([(one.ask(copyAll) as { text: string }).text])
    const three = await prepared(await xlsx(['bee', 'sea']))
    expect(three.ask(copyAll)).toMatchObject({ op: 'copy', paragraphs: 3 })
  }, 60_000)

  test('copy maxParagraphs: 1 allows one whole wrapped paragraph and refuses two', async () => {
    const one = await prepared(await docx([EXAMPLE]))
    const ok = one.ask({ ...unit0, maxParagraphs: 1 }) as { text: string; paragraphs: number }
    expect(ok.paragraphs).toBe(1)
    expect(ok.text.replace(/\s+/g, ' ')).toBe(EXAMPLE)
    const two = await prepared(await docx([EXAMPLE, 'Second paragraph.']))
    expect(two.ask({ ...unit0, maxParagraphs: 1 })).toEqual({ op: 'copy', refused: 'too-large', paragraphs: 2, bytes: 0 })
  }, 60_000)

  test('a11y returns one entry per DOCX paragraph, not per word', async () => {
    const d = await prepared(await docx([EXAMPLE, 'Second paragraph.']))
    const r = d.ask({ op: 'a11y', unit: 0 }) as Extract<TextReply, { op: 'a11y' }>
    expect(r.paragraphs.length).toBe(2)
    expect(r.paragraphs[0]!.text!.replace(/\s+/g, ' ')).toBe(EXAMPLE)
    expect(r.paragraphs[1]!.text).toBe('Second paragraph.')
    for (const p of r.paragraphs) expect(p.rect.length).toBe(4)
    // Lines are joined as textForRange joins them: the whole-unit copy is the paragraphs joined.
    expect(r.paragraphs.map((p) => p.text).join('\n')).toBe((d.ask(copyAll) as { text: string }).text)
    const k = d.ask({ op: 'a11y', unit: 0, paragraph: 1 }) as Extract<TextReply, { op: 'a11y' }>
    expect(k.paragraphs).toEqual([{ rect: r.paragraphs[0]!.rect }, { rect: r.paragraphs[1]!.rect, text: 'Second paragraph.' }])
  }, 60_000)

  test('served units hold no painter group objects (tokens only)', async () => {
    const d = await prepared(await docx([EXAMPLE, 'Second paragraph.']))
    const unit = d.host.servedUnit(d.o.docKey, 0)!
    assertInvariant(unit, unit.lines.flatMap((l) => l.spans.map((s) => s.text)))
  }, 60_000)
})

describe('text decorations do not withhold the decorated word (Task 3c)', () => {
  /** One paragraph: an underlined hyperlink (words with descenders, so the
   * underline overlaps their ink) and a struck word, between plain words. */
  async function decorated(): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'Visit the ' }, { text: 'typing guide' }, { text: ' today, not ' }, { text: 'gone' }, { text: ' tomorrow.' }] }]))
    let xml = await zip.file('word/document.xml')!.async('string')
    const run = (t: string) => new RegExp(`<w:r><w:rPr>([^<]*?)</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`)
    xml = xml.replace(run('typing guide'), '<w:hyperlink w:anchor="target"><w:r><w:rPr>$1<w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t xml:space="preserve">typing guide</w:t></w:r></w:hyperlink>')
    xml = xml.replace(run('gone'), '<w:r><w:rPr>$1<w:strike/></w:rPr><w:t xml:space="preserve">gone</w:t></w:r>')
    expect(xml).toContain('<w:u w:val="single"/>')
    expect(xml).toContain('<w:strike/>')
    zip.file('word/document.xml', xml)
    return zip.generateAsync({ type: 'uint8array' })
  }

  test('real DOCX with an underlined hyperlink: the link text is searchable and copy returns it with its neighbouring spaces', async () => {
    const d = await opened(await decorated())
    expect(await d.text({ op: 'prepare', unit: 0 })).toMatchObject({ op: 'prepare', withheld: 0 })
    const s = await d.text({ op: 'search', query: 'typing guide', caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }) as Extract<TextReply, { op: 'search' }>
    expect(s.matches.length).toBe(1)
    const g = await d.text({ op: 'search', query: 'not gone tomorrow', caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }) as Extract<TextReply, { op: 'search' }>
    expect(g.matches.length).toBe(1)
    const copy = await d.text(copyAll) as Extract<TextReply, { op: 'copy'; text: string }>
    expect(copy.text).toBe('Visit the typing guide today, not gone tomorrow.')
  }, 60_000)

  // Final fix, item 1: the tightened continuation rule (exact collinearity, beside the own line) on parsed
  // documents. Each decorated phrase is several runs (word, space, words), as Word writes edited text,
  // so the phrase is a stretch of segments whose lines continue one another across the spaces.
  /** Two paragraphs, at `sizes` half-points: an underlined multi-word hyperlink and a struck multi-word phrase between plain words. */
  async function decoratedPhrases(sizes: number[]): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'x' }] }]))
    let xml = await zip.file('word/document.xml')!.async('string')
    const r = (rpr: string, t: string) => `<w:r><w:rPr>${rpr}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
    const para = (sz: number) => {
      const size = `<w:sz w:val="${sz}"/>`, link = `${size}<w:color w:val="0563C1"/><w:u w:val="single"/>`, struck = `${size}<w:strike/>`
      return `<w:p>${r(size, 'See ')}<w:hyperlink w:anchor="target">${r(link, 'typing')}${r(link, ' ')}${r(link, 'guide pages')}</w:hyperlink>${r(size, ' not ')}${r(struck, 'some')}${r(struck, ' ')}${r(struck, 'more words')}${r(size, ' now.')}</w:p>`
    }
    xml = xml.replace(/<w:p>[^]*?<\/w:p>/, sizes.map(para).join(''))
    expect(xml.match(/<w:u w:val="single"\/>/g)).toHaveLength(3 * sizes.length)
    expect(xml.match(/<w:strike\/>/g)).toHaveLength(3 * sizes.length)
    zip.file('word/document.xml', xml)
    return zip.generateAsync({ type: 'uint8array' })
  }
  const PHRASES = 'See typing guide pages not some more words now.'

  test('parsed DOCX, open → prepare: an underlined multi-word hyperlink and a struck multi-word phrase are served with their spaces at 11 pt and 18 pt', async () => {
    const d = await opened(await decoratedPhrases([22, 36]))
    expect(d.open.units.length).toBe(1)
    const prep = await d.text({ op: 'prepare', unit: 0 }) as Extract<TextReply, { op: 'prepare' }>
    expect(prep.served).toBeGreaterThan(0)
    expect(prep.withheld).toBe(0)
    const copy = await d.text(copyAll) as Extract<TextReply, { op: 'copy'; text: string }>
    expect(copy.text).toBe(`${PHRASES}\n${PHRASES}`)
    for (const query of ['typing guide pages', 'some more words', 'See typing guide pages not', 'not some more words now']) {
      const s = await d.text({ op: 'search', query, caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }) as Extract<TextReply, { op: 'search' }>
      expect({ query, matches: s.matches.length }).toEqual({ query, matches: 2 })
    }
  }, 60_000)

  test('parsed DOCX: the decorated phrases really are stretches of several segments whose lines reach the neighbouring words', async () => {
    // The guard above is not vacuous: every decorated word is a run of its own with its own line, the
    // stretch draws more lines than it has word runs (the spaces' lines), and a neighbour's line box
    // reaches each word's ink edge region (the cap allowance) — the continuation rule is what serves them.
    const host = new DocumentHost()
    const o = await host.open(`deco-${++refs}`, await decoratedPhrases([22, 36]), 'visible-only')
    const paint = (host as unknown as { docs: Map<string, { paintables: Array<{ paint(c: CanvasRenderingContext2D): void }> }> }).docs.get(o.docKey)!.paintables[0]!
    const { w, h } = o.units[0]!
    const occ = occlusionObserver(w, h)
    let lines = 0
    const ctx = host.backend.createCanvas(w, h).getContext('2d') as unknown as CanvasRenderingContext2D
    const wrapped = occ.wrap(ctx)
    const counting = new Proxy(wrapped, { get(t, k) { const v = Reflect.get(t, k, t); return k === 'stroke' && typeof v === 'function' ? (...a: unknown[]) => { lines++; return (v as (...a: unknown[]) => unknown)(...a) } : v }, set(t, k, v) { return Reflect.set(t, k, v, t) } })
    paint.paint(counting)
    host.drop(o.docKey)
    const runs = occ.runDetails()
    const texts = runs.map((r) => r.text)
    for (const word of ['typing', 'guide', 'pages', 'some', 'more', 'words']) expect({ word, runs: texts.filter((t) => t.trim() === word).length }).toEqual({ word, runs: 2 })
    expect(runs.every((r) => r.servable)).toBe(true)
    expect(lines).toBeGreaterThan(12) // 12 decorated word runs + the spaces between them
  }, 60_000)

  /** `words` struck or underlined at `sz` half-points, between plain words; via the body painter or a text box. */
  async function single(words: string, sz: number, deco: 'strike' | 'u', where: 'body' | 'textbox'): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'x' }] }]))
    let xml = await zip.file('word/document.xml')!.async('string')
    const rpr = `<w:rPr><w:sz w:val="${sz}"/>${deco === 'u' ? '<w:u w:val="single"/>' : '<w:strike/>'}</w:rPr>`
    const plain = `<w:rPr><w:sz w:val="${sz}"/></w:rPr>`
    const para = `<w:p><w:r>${plain}<w:t xml:space="preserve">x </w:t></w:r><w:r>${rpr}<w:t xml:space="preserve">${words}</w:t></w:r><w:r>${plain}<w:t xml:space="preserve"> x</w:t></w:r></w:p>`
    const emu = (px: number) => Math.round(px * 9525)
    const box = `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${emu(500)}" cy="${emu(200)}"/><wp:docPr id="1" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(500)}" cy="${emu(200)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${para}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    xml = xml.replace(/<w:p>[^]*?<\/w:p>/, where === 'body' ? para : box)
      .replace('<w:document ', '<w:document xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ')
    zip.file('word/document.xml', xml)
    return zip.generateAsync({ type: 'uint8array' })
  }
  async function servedCopy(bytes: Uint8Array) {
    const host = new DocumentHost()
    const o = await host.open(`deco-${++refs}`, bytes, 'visible-only')
    const prep = host.text(o.docKey, { op: 'prepare', unit: 0 }) as Extract<TextReply, { op: 'prepare' }>
    const copy = host.text(o.docKey, copyAll) as { text: string }
    host.drop(o.docKey)
    return { withheld: prep.withheld, served: prep.served, text: copy.text }
  }

  test('struck words without ascenders or descenders are served at 8, 11, 18, 24 and 36 pt; struck I and a too', async () => {
    const cases: Array<[string, number]> = [[16, 22, 36, 48, 72].map((sz) => ['some more', sz] as [string, number]), [['I', 22], ['I', 48], ['a', 48]] as Array<[string, number]>].flat()
    for (const [words, sz] of cases) {
      const r = await servedCopy(await single(words, sz, 'strike', 'body'))
      expect({ words, sz, withheld: r.withheld, text: r.text }).toEqual({ words, sz, withheld: 0, text: `x ${words} x` })
    }
  }, 60_000)

  test('a decorated stretch followed by undecorated text: another stretch\'s line over the plain word is ordinary cover', async () => {
    // Struck "so", plain "me", struck "more", no spaces, 8 pt: the first
    // stretch closes before "me"; the second stretch's strike (its cap
    // allowance reaches back 0.7 px) overlaps the right edge of "me".
    // Control: nothing struck leaves "me" servable, so the strike is what covers it.
    const runsOf = async (strike: boolean) => {
      const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'x' }] }]))
      let xml = await zip.file('word/document.xml')!.async('string')
      const plain = '<w:rPr><w:sz w:val="16"/></w:rPr>', struck = strike ? '<w:rPr><w:sz w:val="16"/><w:strike/></w:rPr>' : plain
      const r = (rpr: string, t: string) => `<w:r>${rpr}<w:t xml:space="preserve">${t}</w:t></w:r>`
      xml = xml.replace(/<w:p>[^]*?<\/w:p>/, `<w:p>${r(plain, 'x ')}${r(struck, 'so')}${r(plain, 'me')}${r(struck, 'more')}${r(plain, ' x')}</w:p>`)
      zip.file('word/document.xml', xml)
      const host = new DocumentHost()
      const o = await host.open(`deco-${++refs}`, await zip.generateAsync({ type: 'uint8array' }), 'visible-only')
      const paint = (host as unknown as { docs: Map<string, { paintables: Array<{ paint(c: CanvasRenderingContext2D): void }> }> }).docs.get(o.docKey)!.paintables[0]!
      const { w, h } = o.units[0]!
      const occ = occlusionObserver(w, h)
      paint.paint(occ.wrap(host.backend.createCanvas(w, h).getContext('2d') as unknown as CanvasRenderingContext2D))
      host.drop(o.docKey)
      return Object.fromEntries(occ.runDetails().map((d) => [d.text, d]))
    }
    const control = await runsOf(false)
    expect(control['me']).toMatchObject({ servable: true })
    const struck = await runsOf(true)
    expect(struck['me']).toMatchObject({ servable: false, reason: 'covered' })
    expect(struck['more']).toMatchObject({ servable: true })
  }, 60_000)

  // Re-review minor: pins the documented fail-closed cost of exact collinearity. Two struck runs with
  // no space between them: at slightly different sizes the strikes sit at different heights (0.3 × size),
  // so the second run's line is not a continuation and its cap allowance covers the end of the first word.
  test('adjacent struck runs of slightly different sizes withhold the first word; equal sizes and underlines are served', async () => {
    const runsOf = async (first: number, second: number, deco: string) => {
      const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'x' }] }]))
      let xml = await zip.file('word/document.xml')!.async('string')
      const r = (sz: number, d: string, t: string) => `<w:r><w:rPr><w:sz w:val="${sz}"/>${d}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`
      xml = xml.replace(/<w:p>[^]*?<\/w:p>/, `<w:p>${r(22, '', 'x ')}${r(first, deco, 'some')}${r(second, deco, 'more')}${r(22, '', ' x')}</w:p>`)
      zip.file('word/document.xml', xml)
      const host = new DocumentHost()
      const o = await host.open(`deco-${++refs}`, await zip.generateAsync({ type: 'uint8array' }), 'visible-only')
      const paint = (host as unknown as { docs: Map<string, { paintables: Array<{ paint(c: CanvasRenderingContext2D): void }> }> }).docs.get(o.docKey)!.paintables[0]!
      const { w, h } = o.units[0]!
      const occ = occlusionObserver(w, h)
      paint.paint(occ.wrap(host.backend.createCanvas(w, h).getContext('2d') as unknown as CanvasRenderingContext2D))
      host.drop(o.docKey)
      return Object.fromEntries(occ.runDetails().map((d) => [d.text, d.servable ? 'served' : d.reason]))
    }
    for (const first of [24, 21]) expect({ first, ...(await runsOf(first, 22, '<w:strike/>')) }).toMatchObject({ first, some: 'covered', more: 'served' })
    expect(await runsOf(22, 22, '<w:strike/>')).toMatchObject({ some: 'served', more: 'served' })
    expect(await runsOf(24, 22, '<w:u w:val="single"/>')).toMatchObject({ some: 'served', more: 'served' })
  }, 60_000)

  test('XLSX: underlined and struck cells are served through the real painter', async () => {
    const base = await buildXlsx([{ name: 'S', cols: '<col min="1" max="2" width="30" customWidth="1"/>', rows: [
      { r: 1, cells: [{ ref: 'A1', t: 's', v: 0, style: 3 }, { ref: 'B1', t: 's', v: 1, style: 4 }] },
    ] }], ['typing guide', 'some more'])
    const zip = await JSZip.loadAsync(base)
    const styles = await zip.file('xl/styles.xml')!.async('string')
    zip.file('xl/styles.xml', styles
      .replace('<fonts count="2">', '<fonts count="4">')
      .replace('</fonts>', '<font><u/><sz val="11"/><name val="Calibri"/></font><font><strike/><sz val="11"/><name val="Calibri"/></font></fonts>')
      .replace('<cellXfs count="3">', '<cellXfs count="5">')
      .replace('</cellXfs>', '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'))
    const r = await servedCopy(await zip.generateAsync({ type: 'uint8array' }))
    expect(r.withheld).toBe(0)
    expect(r.text).toContain('typing guide')
    expect(r.text).toContain('some more')
  }, 60_000)

  // Fix round 5: a wrapped cell is one text phase and one line phase, so every line's decoration is the cell's own.
  test('XLSX: wrapped struck and underlined cells are served on every line', async () => {
    const base = await buildXlsx([{ name: 'S', cols: '<col min="1" max="2" width="14" customWidth="1"/>', rows: [
      { r: 1, cells: [{ ref: 'A1', t: 's', v: 0, style: 3 }, { ref: 'B1', t: 's', v: 1, style: 4 }] },
    ] }], ['typing guide pages that wrap over lines', 'some more words that wrap over lines'])
    const zip = await JSZip.loadAsync(base)
    const styles = await zip.file('xl/styles.xml')!.async('string')
    const xf = (font: number) => `<xf numFmtId="0" fontId="${font}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment wrapText="1"/></xf>`
    zip.file('xl/styles.xml', styles
      .replace('<fonts count="2">', '<fonts count="4">')
      .replace('</fonts>', '<font><u/><sz val="11"/><name val="Calibri"/></font><font><strike/><sz val="11"/><name val="Calibri"/></font></fonts>')
      .replace('<cellXfs count="3">', '<cellXfs count="5">')
      .replace('</cellXfs>', `${xf(2)}${xf(3)}</cellXfs>`))
    const sheet = Object.keys(zip.files).find((f) => /worksheets\/sheet1\.xml$/.test(f))!
    const xml = await zip.file(sheet)!.async('string')
    expect(xml).toContain('<row r="1"')
    zip.file(sheet, xml.replace('<row r="1"', '<row r="1" ht="75" customHeight="1"'))
    const r = await servedCopy(await zip.generateAsync({ type: 'uint8array' }))
    expect(r.served).toBeGreaterThanOrEqual(6) // three painted lines per cell
    expect(r.withheld).toBe(0)
    // Copy orders the painted lines by position, so the two cells' lines interleave.
    expect(r.text.split('\n').map((l) => l.trim()).sort()).toEqual(['pages that', 'some more', 'typing guide', 'words that', 'wrap over lines', 'wrap over lines'])
  }, 60_000)

  // The text-box painter (src/docx/drawing.ts) strokes decorations BEFORE the
  // glyphs, so they never cover them; this guards that path end to end.
  test('the DOCX text-box painter: struck and underlined words are served', async () => {
    for (const deco of ['strike', 'u'] as const) for (const [words, sz] of [['some more', 22], ['some more', 48], ['typing guide', 22], ['typing guide', 48], ['I', 48]] as Array<[string, number]>) {
      const r = await servedCopy(await single(words, sz, deco, 'textbox'))
      expect({ deco, words, sz, served: r.served > 0, withheld: r.withheld, text: r.text }).toEqual({ deco, words, sz, served: true, withheld: 0, text: `x ${words} x` })
    }
  }, 60_000)

  // Fix round 4: the thresholds are bounded by the run's font size, so ink
  // inflated by stacked combining marks does not widen them.
  describe('review probe through the real DOCX renderPages: a thick same-scope strike over a word with stacked combining marks', () => {
    const W = 500, H = 600
    const seg = (text: string, pt: number, color: string, deco: 'underline' | 'strike', e: number, f: number, widthPx: number): Segment =>
      ({ text, run: { text, color, [deco]: true }, style: { fontFamily: MARKS_FAMILY, fontSizePt: pt, bold: false, italic: false }, widthPx, transform: { a: 1, b: 0, c: 0, d: 1, e, f } }) as Segment
    /** Black underlined 18 pt `word` at (40, 500), then a white struck space at 1000/3 pt whose 20 px strike is centred on y = 490. */
    const probe = (word: string, strike = true) => {
      const canvas = serverBackend().createCanvas(W, H)
      const ctx = canvas.getContext('2d') as unknown as CanvasRenderingContext2D
      ctx.font = `18pt "${MARKS_FAMILY}"`
      const width = ctx.measureText(word).width
      const segs = [seg(word, 18, '000000', 'underline', 40, 500, width), ...(strike ? [seg(' ', 1000 / 3, 'FFFFFF', 'strike', 20, 590, 150)] : [])]
      const page = { widthPx: W, heightPx: H, tables: [], images: [], lines: [{ yPx: 0, xPx: 0, widthPx: W, align: 'left', isParagraphEnd: true, heightPx: H, contentWidthPx: W, segs }] } as unknown as PageLayout
      const paint = (c: CanvasRenderingContext2D) => { c.fillStyle = '#fff'; c.fillRect(0, 0, W, H); renderPages([page], c) }
      const o = occlusionObserver(W, H)
      paint(o.wrap(ctx))
      const spans = recordSpans(paint, serverBackend().createCanvas(4, 4).getContext('2d') as unknown as CanvasRenderingContext2D)
      const unit = buildServedUnit(spans, o.runDetails(), 1)
      const copy = answerText(copyAll, 1, () => unit) as Extract<TextReply, { op: 'copy'; text: string }>
      // Non-white pixels in the base word's band (the ink of plain 'secret' in the pinned face: y 484..500).
      const px = ctx.getImageData(0, 482, W, 18).data
      let dark = 0
      for (let i = 0; i < px.length; i += 4) if (px[i]! < 250 || px[i + 1]! < 250 || px[i + 2]! < 250) dark++
      return { run: o.runDetails().find((r) => r.text === word)!, copy, dark }
    }
    // The pinned face stacks the marks on every platform (fixtures/marks-font); sans-serif did only on macOS.
    const stacked = 'secret' + STACKING_MARK.repeat(40)

    test('the combining marks inflate the ink far past the font size, and the strike erases every base-letter pixel', () => {
      const r = probe(stacked)
      expect(r.run.ink.height).toBeGreaterThan(200)
      expect(r.dark).toBe(0)
      expect(probe(stacked, false).dark).toBeGreaterThan(100)
    })
    test('the hidden word is covered and copy returns nothing', () => {
      const r = probe(stacked)
      expect(r.run).toMatchObject({ servable: false, reason: 'covered' })
      expect(r.copy).toMatchObject({ text: '', paragraphs: 0 })
    })
    test('control: without the combining marks it is covered too; without the strike both are served', () => {
      expect(probe('secret')).toMatchObject({ run: { servable: false, reason: 'covered' }, copy: { text: '', paragraphs: 0 }, dark: 0 })
      expect(probe(stacked, false)).toMatchObject({ run: { servable: true }, copy: { text: stacked, paragraphs: 1 } })
      expect(probe('secret', false)).toMatchObject({ run: { servable: true }, copy: { text: 'secret', paragraphs: 1 } })
    })
  })
})

describe('a list item on the served text path', () => {
  const list = () => buildDocx([{ runs: [{ text: 'one two' }], numId: 1 }, { runs: [{ text: 'plain' }] }])

  test('copy glues the marker to its item as the local index does', async () => {
    const d = await opened(await list())
    const r = await d.text(copyAll) as Extract<TextReply, { op: 'copy'; text: string }>
    expect(r.text).toBe('1.one two\nplain')
  }, 60_000)

  test('a11y paragraph text keeps the marker with its item', async () => {
    const d = await opened(await list())
    const r = await d.text({ op: 'a11y', unit: 0 }) as Extract<TextReply, { op: 'a11y' }>
    expect(r.paragraphs.map((p) => p.text)).toEqual(['1.one two', 'plain'])
  }, 60_000)

  // A marker line, then the item's two lines (the second is covered in the second unit).
  const source: LogicalTextSource = { text: 'one two', scope: {}, order: 0 }
  const marker: TextSpan = { text: '1.', x: 0, y: 20, width: 12, fontSize: 12, prefixOf: source }
  const item = (t: string, start: number, y: number): TextSpan => ({ text: t, x: 20, y, width: t.length * 6, fontSize: 12, logical: { source, start, end: start + t.length } })
  const run = (seq: number, t: string, y: number, servable = true): RunDetail => ({ seq, text: t, ink: { x: seq === 0 ? 0 : 20, y: y - 10, width: t.length * 6, height: 12 }, servable, ...(servable ? {} : { reason: 'covered' as const }) })

  test('a served marker names the fresh source of the segment that starts the paragraph', () => {
    const u = buildServedUnit([marker, item('one ', 0, 20), item('two', 4, 40)], [run(0, '1.', 20), run(1, 'one ', 20), run(2, 'two', 40)], 1)
    const spans = u.lines.flatMap((l) => l.spans)
    const fresh = spans.find((s) => s.logical)!.logical!.source
    expect(fresh).not.toBe(source)
    expect(spans.find((s) => s.text === '1.')!.prefixOf).toBe(fresh)
  })

  test('a marker whose item start is withheld names no source, and the stale source is not retained', () => {
    const u = buildServedUnit([marker, item('one ', 0, 20), item('two', 4, 40)], [run(0, '1.', 20), run(1, 'one ', 20, false), run(2, 'two', 40)], 1)
    const spans = u.lines.flatMap((l) => l.spans)
    expect(spans.find((s) => s.text === '1.')!.prefixOf).toBeUndefined()
    expect(strings(u)).not.toContain('one two')
  })
})


describe('a paragraph with a withheld word keeps its reading order', () => {
  // Words of one paragraph at their painted places; `hidden` ones are covered.
  type Word = { t: string; start: number; x: number; y: number; hidden?: boolean }
  const word = (source: LogicalTextSource, t: string, x: number, y: number, hidden = false): Word => ({ t, start: source.text.indexOf(t), x, y, hidden })
  const unitOf = (paragraphs: Array<[LogicalTextSource, Word[]]>): ServedUnit => {
    const words = paragraphs.flatMap(([source, list]) => list.map((w) => ({ ...w, source })))
    const spans: TextSpan[] = words.map(({ source, t, start, x, y }) => ({
      text: t, x, y, width: t.length * 6, fontSize: 12, logical: { source, start, end: start + t.length },
      placement: { x, y, width: t.length * 6, top: y - 10, bottom: y + 3, transform: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } },
    }))
    const runs: RunDetail[] = words.map(({ t, x, y, hidden }, seq) => ({ seq, text: t, ink: { x, y: y - 10, width: t.length * 6, height: 12 }, servable: !hidden, ...(hidden ? { reason: 'covered' as const } : {}) }))
    return buildServedUnit(spans, runs, 1)
  }
  const copyOf = (unit: ServedUnit) => (answerText(copyAll, 1, () => unit) as { text: string }).text
  /** Copies what a drag along the line at y = 20 selects, from one x to another. */
  const dragOf = (unit: ServedUnit, from: number, to: number) => (answerText({ op: 'copy', range: { anchor: { unit: 0, x: from, y: 17 }, focus: { unit: 0, x: to, y: 17 } }, maxParagraphs: null, maxBytes: 1 << 20 }, 1, () => unit) as { text: string }).text
  const a11yOf = (unit: ServedUnit) => (answerText({ op: 'a11y', unit: 0 }, 1, () => unit) as Extract<TextReply, { op: 'a11y' }>).paragraphs.map((p) => p.text)

  test('a right-to-left line is copied and read out from its right end', () => {
    const source: LogicalTextSource = { text: 'אחת שתיים שלוש ארבע חמש' }
    const unit = unitOf([[source, [word(source, 'אחת', 300, 20), word(source, 'שתיים', 240, 20, true), word(source, 'שלוש', 180, 20), word(source, 'ארבע', 120, 20, true), word(source, 'חמש', 60, 20)]]])
    expect(copyOf(unit)).toBe('אחת\nשלוש\nחמש')
    expect(a11yOf(unit)).toEqual(['אחת', 'שלוש', 'חמש'])
  })

  test('a right-to-left phrase that opens a left-to-right line is copied before what follows it', () => {
    const source: LogicalTextSource = { text: 'אחת שתיים שלוש end' }
    const unit = unitOf([[source, [word(source, 'אחת', 130, 20), word(source, 'שתיים', 70, 20, true), word(source, 'שלוש', 10, 20), word(source, 'end', 190, 20)]]])
    expect(copyOf(unit).split(/\s+/)).toEqual(['אחת', 'שלוש', 'end'])
  })

  test('a drag over a right-to-left line copies the lone words at both of its ends, in either drag direction', () => {
    const source: LogicalTextSource = { text: 'אחת שתיים שלוש ארבע 123' }
    const unit = unitOf([[source, [word(source, 'אחת', 300, 20), word(source, 'שתיים', 240, 20, true), word(source, 'שלוש', 180, 20), word(source, 'ארבע', 120, 20, true), word(source, '123', 60, 20)]]])
    for (const [from, to] of [[400, 0], [0, 400], [317, 0], [0, 317]] as const) expect(dragOf(unit, from, to)).toBe('אחת\nשלוש\n123')
    // From the middle of the first word: its later letters are the ones to the left.
    expect(dragOf(unit, 311, 0)).toBe('חת\nשלוש\n123')
  })

  test('a lone Latin word or number on a right-to-left line keeps its own letter order', () => {
    // Its band is x 10 to 40, six wide a unit, its first letter on the left.
    for (const lone of ['ABCDE', '12.50', '١٢٫٥٠']) {
      const source: LogicalTextSource = { text: `אחת שתיים ${lone}` }
      const unit = unitOf([[source, [word(source, 'אחת', 130, 20), word(source, 'שתיים', 70, 20, true), word(source, lone, 10, 20)]]])
      const found = answerText({ op: 'search', query: lone.slice(0, 2), caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }, 1, () => unit) as Extract<TextReply, { op: 'search' }>
      expect(found.matches.map((m) => [m.rects[0], m.rects[2]])).toEqual([[10, 12]])
      expect(dragOf(unit, 10, 22)).toBe(lone.slice(0, 2))
      expect(dragOf(unit, 22, 10)).toBe(lone.slice(0, 2))
      // Past either end it is the line that says where the word starts.
      for (const [from, to] of [[400, 0], [0, 400]] as const) expect(dragOf(unit, from, to)).toBe(`אחת\n${lone}`)
      // From the gap the withheld word leaves, leftwards: the whole word.
      expect(dragOf(unit, 45, 0)).toBe(lone)
    }
  })

  test('a lone Latin word that opens a right-to-left line is copied by a drag from the right margin', () => {
    const source: LogicalTextSource = { text: 'ABCDE שתיים שלוש' }
    const unit = unitOf([[source, [word(source, 'ABCDE', 130, 20), word(source, 'שתיים', 70, 20, true), word(source, 'שלוש', 10, 20)]]])
    for (const [from, to] of [[400, 0], [0, 400]] as const) expect(dragOf(unit, from, to)).toBe('ABCDE\nשלוש')
  })

  test('an inline picture splits a right-to-left line too: a drag copies the lone words on both sides of it', () => {
    const source: LogicalTextSource = { text: 'שלום\uFFFCעולם' }
    const unit = unitOf([[source, [word(source, 'שלום', 200, 20), word(source, 'עולם', 100, 20)]]])
    expect(unit).toMatchObject({ served: 2, withheld: 0 })
    for (const [from, to] of [[400, 0], [0, 400]] as const) expect(dragOf(unit, from, to)).toBe('שלום\nעולם')
  })

  test('a drag over Hebrew words painted left to right still copies the lone words at both ends', () => {
    const source: LogicalTextSource = { text: 'אחת שתיים שלוש' }
    const unit = unitOf([[source, [word(source, 'אחת', 10, 20), word(source, 'שתיים', 70, 20, true), word(source, 'שלוש', 130, 20)]]])
    for (const [from, to] of [[0, 400], [400, 0]] as const) expect(dragOf(unit, from, to)).toBe('אחת\nשלוש')
  })

  test('a rotated left-to-right line is not taken for a right-to-left one', () => {
    const source: LogicalTextSource = { text: 'one two three' }
    const at = (t: string, x: number): TextSpan => ({
      text: t, x: 300 - x, y: 20, width: t.length * 6, fontSize: 12, logical: { source, start: source.text.indexOf(t), end: source.text.indexOf(t) + t.length },
      placement: { x, y: 0, width: t.length * 6, top: -10, bottom: 3, transform: { a: -1, b: 0, c: 0, d: -1, e: 300, f: 20 } },
    })
    const spans = [at('one', 0), at('two', 60), at('three', 120)]
    const runs: RunDetail[] = spans.map((s, seq) => ({ seq, text: s.text, ink: { x: s.x - s.width, y: 17, width: s.width, height: 13 }, servable: seq !== 1, ...(seq === 1 ? { reason: 'covered' as const } : {}) }))
    const unit = buildServedUnit(spans, runs, 1)
    expect(unit).toMatchObject({ served: 2, withheld: 1 })
    expect(unit.lines.flatMap((l) => l.spans).some((s) => s.placement!.edges)).toBe(false)
  })

  test('paragraphs side by side keep their own places: only a paragraph\'s own pieces are reordered', () => {
    const left: LogicalTextSource = { text: 'אחת שתיים שלוש' }, right: LogicalTextSource = { text: 'one two three' }
    const unit = unitOf([
      [left, [word(left, 'אחת', 130, 20), word(left, 'שתיים', 70, 20, true), word(left, 'שלוש', 10, 20)]],
      [right, [word(right, 'one', 300, 20), word(right, 'two', 330, 20, true), word(right, 'three', 360, 20)]],
    ])
    expect(copyOf(unit)).toBe('אחת\nשלוש\none\nthree')
  })

  test('a real Arabic document: every served piece follows the paragraph\'s own order', async () => {
    const host = new DocumentHost()
    const { docKey } = await host.open('rtl-order', corpus('poi-rtl.docx'), 'visible-only')
    host.text(docKey, { op: 'prepare', unit: 0 })
    const unit = host.servedUnit(docKey, 0)!
    const paintables = (host as unknown as { docs: Map<string, { paintables: Parameters<typeof buildTextIndex>[0] }> }).docs.get(docKey)!.paintables
    const local = (await buildTextIndex([...paintables])).pages[0]!.lines
    host.drop(docKey)
    let split = 0
    for (const line of local) {
      const pieces = unit.lines.filter((l) => Math.abs(l.y - line.y) < 1)
      if (pieces.length > 1) {
        split++
        // Dragged from its right end to its left one, the line gives every word it serves.
        const drawn = pieces.flatMap((l) => l.spans), y = line.y - 3
        const range = { anchor: { unit: 0, x: Math.max(...drawn.map((s) => s.x + s.width)) + 1, y }, focus: { unit: 0, x: Math.min(...drawn.map((s) => s.x)) - 1, y } }
        const copied = (answerText({ op: 'copy', range, maxParagraphs: null, maxBytes: 1 << 20 }, 1, () => unit) as { text: string }).text
        expect(stripped(copied)).toBe(stripped(pieces.map((l) => l.text).join('')))
      }
      let at = 0
      for (const piece of pieces) {
        const found = line.text.indexOf(piece.text, at)
        expect(found, `${piece.text} after ${line.text.slice(0, at)}`).toBeGreaterThanOrEqual(at)
        at = found + piece.text.length
      }
    }
    expect(split).toBeGreaterThan(0)
  }, 60_000)
})


describe('a paragraph continued on the next unit copies as local copy joins it', () => {
  // One paragraph painted over units 0..n-1; each unit sanitises to its own segment source.
  const unitOf = (source: LogicalTextSource, parts: Array<[string, number, boolean?]>): ServedUnit => {
    const spans: TextSpan[] = parts.map(([t, start], i) => ({ text: t, x: 10, y: 20 + 20 * i, width: t.length * 6, fontSize: 12, logical: { source, start, end: start + t.length } }))
    const runs: RunDetail[] = parts.map(([t, , withheld], i) => ({ seq: i, text: t, ink: { x: 10, y: 10 + 20 * i, width: t.length * 6, height: 12 }, servable: !withheld, ...(withheld ? { reason: 'covered' as const } : {}) }))
    return buildServedUnit(spans, runs, 1)
  }
  const copyOf = (units: ServedUnit[]) => (answerText(copyAll, units.length, (u) => units[u]) as { text: string }).text

  test('the unpainted wrap space between two units joins them, as in the paragraph', () => {
    const source: LogicalTextSource = { text: 'one two three four', scope: {}, order: 0 }
    expect(copyOf([unitOf(source, [['one two', 0]]), unitOf(source, [['three four', 8]])])).toBe('one two three four')
  })

  test('a painted wrap space joins with nothing added; a chain over three units is one paragraph', () => {
    const source: LogicalTextSource = { text: 'alpha beta gamma', scope: {}, order: 0 }
    expect(copyOf([unitOf(source, [['alpha ', 0]]), unitOf(source, [['beta ', 6]]), unitOf(source, [['gamma', 11]])])).toBe('alpha beta gamma')
  })

  test('withheld text at the break still breaks the paragraph and is not revealed', () => {
    const source: LogicalTextSource = { text: 'one two Secret three', scope: {}, order: 0 }
    const head = unitOf(source, [['one two', 0]])
    const tail = unitOf(source, [['Secret ', 8, true], ['three', 15]])
    const text = copyOf([head, tail])
    expect(text).toBe('one two\nthree')
    expect(text).not.toContain('Secret')
    // Withheld at the end of the first unit: the same.
    const head2 = unitOf(source, [['one two ', 0], ['Secret ', 8, true]])
    expect(copyOf([head2, unitOf(source, [['three', 15]])])).toBe('one two \nthree')
  })

  test('different paragraphs on two units still break', () => {
    const a: LogicalTextSource = { text: 'first', scope: {}, order: 0 }, b: LogicalTextSource = { text: 'second', scope: {}, order: 1 }
    expect(copyOf([unitOf(a, [['first', 0]]), unitOf(b, [['second', 0]])])).toBe('first\nsecond')
  })
})

describe('a tab on the served text path', () => {
  test('a tab recorded as a space over its source tab keeps its place in the paragraph', () => {
    // Word lays a tab out as a ' ' piece over the source's '\t' (layout records what it paints).
    const source: LogicalTextSource = { text: 'alpha\tbeta gamma', scope: {}, order: 0 }
    const spans: TextSpan[] = [
      { text: 'alpha', x: 10, y: 20, width: 30, fontSize: 12, logical: { source, start: 0, end: 5 } },
      { text: ' ', x: 40, y: 20, width: 20, fontSize: 12, logical: { source, start: 5, end: 6 } },
      { text: 'beta ', x: 60, y: 20, width: 30, fontSize: 12, logical: { source, start: 6, end: 11 } },
      { text: 'gamma', x: 10, y: 40, width: 30, fontSize: 12, logical: { source, start: 11, end: 16 } },
    ]
    const runs: RunDetail[] = spans.map((s, i) => ({ seq: i, text: s.text, ink: { x: s.x, y: s.y - 10, width: s.width, height: 12 }, servable: true }))
    const u = buildServedUnit(spans, runs, 1)
    expect((answerText(copyAll, 1, () => u) as { text: string }).text).toBe('alpha\tbeta gamma')
  })

  test('served copy of a wrapped paragraph with a tab joins it as local copy does', async () => {
    const words = Array.from({ length: 60 }, (_, i) => `w${String(i).padStart(3, '0')}`).join(' ')
    const zip = await JSZip.loadAsync(await buildDocx([{ runs: [{ text: 'alpha' }, { text: 'TABMARK' }, { text: `beta ${words}` }] }]))
    const xml = await zip.file('word/document.xml')!.async('string')
    zip.file('word/document.xml', xml.replace('<w:t xml:space="preserve">TABMARK</w:t>', '<w:tab/>'))
    const d = await opened(await zip.generateAsync({ type: 'uint8array' }))
    const r = await d.text(copyAll) as Extract<TextReply, { op: 'copy'; text: string }>
    expect(r.text).toBe(`alpha\tbeta ${words}`)
  }, 60_000)
})

describe('measured edges count against the recording budget', () => {
  const tiny = () => serverBackend().createCanvas(4, 4).getContext('2d') as unknown as CanvasRenderingContext2D
  const paint = (c: CanvasRenderingContext2D) => { c.font = '12px sans-serif'; for (let i = 0; i < 4; i++) c.fillText('abcdefghij'.repeat(10), 10, 20 + i * 20) }
  test('four 100-letter runs carry 800 bytes of edges each: a budget their text alone fits is refused', () => {
    const spans = recordSpans(paint, tiny())
    expect(spans.every((s) => s.placement?.edges?.length === 200)).toBe(true)
    expect(() => recordSpans(paint, tiny(), 3000)).toThrow()
    expect(recordSpans(paint, tiny(), 16000).length).toBe(4)
  })
})
