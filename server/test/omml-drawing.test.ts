/** PowerPoint and Excel equations drawn as paths (officeMath on) serve their linear text under the same occlusion rule as Word's. */
import { afterAll, describe, expect, it } from 'bun:test'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { createCanvas } from '@napi-rs/canvas'
import { buildChartDocument } from '../../src/testdata/chart-gallery'
import { PAINT_MATH, type PaintMath, type PaintMathLine } from '../../src/core/text-recording'
import { Pool, type PoolTextJob } from '../src/pool'
import { occlusionObserver } from '../src/occlusion'
import { DocumentHost, type HostOptions } from '../src/render'
import type { TextReply } from '../src/text/served'

/** The equation's linear text, as the chart gallery's equation parses to. */
const LINEAR = 'E=mc^2'
/** The saved picture the shape falls back to (any PNG: the server decodes it). */
const GREEN = [0, 200, 0] as const
const picture = () => {
  const canvas = createCanvas(1, 1), ctx = canvas.getContext('2d')
  ctx.fillStyle = `rgb(${GREEN.join(',')})`
  ctx.fillRect(0, 0, 1, 1)
  return new Uint8Array(canvas.toBuffer('image/png'))
}
/** How many pixels of the painted surface are the saved picture's green. */
function greens(ctx: CanvasRenderingContext2D, w: number, h: number): number {
  const d = ctx.getImageData(0, 0, Math.ceil(w), Math.ceil(h)).data
  let n = 0
  for (let i = 0; i < d.length; i += 4) if (Math.abs(d[i]! - GREEN[0]) < 8 && Math.abs(d[i + 1]! - GREEN[1]) < 8 && Math.abs(d[i + 2]! - GREEN[2]) < 8) n++
  return n
}
const deck = async () => buildChartDocument('pptx', [{ name: 'eq', choice: 'omml', fallback: picture() }])
const sheet = async () => buildChartDocument('xlsx', [{ name: 'eq', choice: 'omml', fallback: picture() }])
/** A path no test creates: the math font read fails with ENOENT. */
const MISSING = join(tmpdir(), `officeview-no-such-math-font-drawing-${process.pid}.otf`)

const pools: Pool[] = []
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })
async function opened(bytes: Uint8Array, officeMath: boolean, docRef: string) {
  const p = new Pool({ workers: 1, officeMath })
  pools.push(p)
  const open = await p.open(docRef, bytes, 'visible-only')
  const text = (job: Record<string, unknown>) => p.text('s1', { docRef, contentPolicy: 'visible-only', ...job } as PoolTextJob)
  return { open, text }
}
const search = { op: 'search', query: LINEAR, caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }
const copyAll = { op: 'copy', range: { all: true }, maxParagraphs: null, maxBytes: 1 << 20 }

describe('a PowerPoint equation\'s text through the pool', () => {
  it('with officeMath on, search finds it once and copy includes it', async () => {
    const { open, text } = await opened(await deck(), true, 'deck-on')
    expect(open.mathDiagnostics).toBeUndefined()
    const found = await text(search) as Extract<TextReply, { op: 'search' }>
    expect(found.matches.length).toBe(1)
    const copied = await text(copyAll) as Extract<TextReply, { op: 'copy' }> & { text: string }
    expect(copied.text).toContain(LINEAR)
  }, 120_000)

  it('with officeMath off, the picture holds no text: nothing to search or copy', async () => {
    const { open, text } = await opened(await deck(), false, 'deck-off')
    expect('mathDiagnostics' in open).toBe(false)
    const found = await text(search) as Extract<TextReply, { op: 'search' }>
    expect(found.matches.length).toBe(0)
    const copied = await text(copyAll) as Extract<TextReply, { op: 'copy' }> & { text?: string }
    expect(copied.text ?? '').not.toContain(LINEAR)
  }, 120_000)
})

/** Paints slide 0 of `bytes` with officeMath on; `after` may paint over it, given each announced line's device box. */
type Announced = Array<{ line: number; lines: number; box: [number, number, number, number] }>
async function paintDeck(bytes: Uint8Array, after?: (ctx: CanvasRenderingContext2D, lines: Announced) => void, options: HostOptions = { officeMath: true }, openFirst?: (host: DocumentHost) => Promise<void>) {
  const host = new DocumentHost(undefined, undefined, options)
  await openFirst?.(host)
  const open = await host.open('deck', bytes, 'visible-only')
  const { w, h } = open.units[0]!
  const obs = occlusionObserver(Math.ceil(w), Math.ceil(h))
  const lines: Announced = []
  let green = -1
  const spy = {
    beforeUnit() {},
    afterUnit(ctx: CanvasRenderingContext2D) { green = greens(ctx, w, h); after?.(ctx, lines) },
    wrap: (ctx: CanvasRenderingContext2D) => new Proxy(ctx, {
      get(target, key) {
        if (key === PAINT_MATH) {
          const inner = Reflect.get(target, key) as PaintMath | undefined
          return (line: PaintMathLine, draw: () => void) => {
            const t = target.getTransform()
            lines.push({ line: line.line, lines: line.lines, box: [t.a * line.x + t.e, t.d * line.y + t.f, t.a * line.width, t.d * line.height] })
            if (inner) inner(line, draw)
            else draw()
          }
        }
        const v = Reflect.get(target, key) as unknown
        return typeof v === 'function' ? (v as (...a: unknown[]) => unknown).bind(target) : v
      },
      set: (target, key, value) => Reflect.set(target, key, value),
    }),
  }
  host.render(open.docKey, { unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [obs, spy])
  host.drop(open.docKey)
  return { runs: obs.runDetails().filter((r) => r.text.includes(LINEAR)), lines, open, green }
}

describe('an Excel equation\'s text through the pool', () => {
  it('with officeMath on, search finds it once; off, it holds no text', async () => {
    const on = await opened(await sheet(), true, 'sheet-text-on')
    const found = await on.text(search) as Extract<TextReply, { op: 'search' }>
    expect(found.matches.length).toBe(1)
    const off = await opened(await sheet(), false, 'sheet-text-off')
    expect((await off.text(search) as Extract<TextReply, { op: 'search' }>).matches.length).toBe(0)
  }, 120_000)
})

describe('PAINT_MATH evidence from the PowerPoint painter', () => {
  it('announces the equation as one line over its drawn box and serves it', async () => {
    const { runs, lines } = await paintDeck(await deck())
    expect(lines.map((l) => [l.line, l.lines])).toEqual([[0, 1]])
    expect(runs.length).toBe(1)
    expect(runs[0]!.servable).toBe(true)
    expect(runs[0]!.ink.width).toBeGreaterThan(0)
    expect(runs[0]!.ink.height).toBeGreaterThan(0)
  }, 60_000)

  it('later opaque paint over the box withholds the text (covered)', async () => {
    const { runs, lines } = await paintDeck(await deck(), (ctx, announced) => {
      ctx.save(); ctx.setTransform(1, 0, 0, 1, 0, 0); ctx.fillStyle = '#fff'; ctx.fillRect(...announced[0]!.box); ctx.restore()
    })
    expect(lines.length).toBe(1)
    expect(runs.length).toBe(1)
    expect(runs[0]).toMatchObject({ servable: false, reason: 'covered' })
  }, 60_000)
})

describe('a PowerPoint or Excel equation whose math font cannot be read', () => {
  it('keeps the saved picture and serves no equation text (nothing announced, no run)', async () => {
    const drawn = await paintDeck(await deck())
    expect(drawn.green).toBe(0)
    for (const bytes of [await deck(), await sheet()]) {
      const kept = await paintDeck(bytes, undefined, { officeMath: true, mathFontPath: MISSING })
      expect(kept.green).toBeGreaterThan(50)
      expect(kept.lines.length).toBe(0)
      expect(kept.runs.length).toBe(0)
    }
  }, 120_000)

  it('keeps the picture and reports the page in the open result', async () => {
    for (const [name, bytes] of [['deck', await deck()], ['sheet', await sheet()]] as const) {
      const host = new DocumentHost(undefined, undefined, { officeMath: true, mathFontPath: MISSING })
      const open = await host.open(name, bytes, 'visible-only')
      expect(open.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
      host.drop(open.docKey)
    }
  }, 60_000)

  it('through the pool, a default pool reports none and an officeMath pool with a working font reports none', async () => {
    for (const officeMath of [false, true]) {
      const { open } = await opened(await sheet(), officeMath, `sheet-${officeMath}`)
      expect('mathDiagnostics' in open).toBe(false)
    }
  }, 120_000)
})

/** A workbook first opened for tiles builds its static paintables later, on a units open: the same result as a direct one. */
const tilesFirst = async (host: DocumentHost) => { await host.open('deck', await sheet(), 'visible-only', { sheetMode: 'tiles' }) }
describe('an Excel equation in a workbook opened for tiles first, then as units', () => {
  it('is drawn and served as on a direct units open', async () => {
    const direct = await paintDeck(await sheet())
    const later = await paintDeck(await sheet(), undefined, { officeMath: true }, tilesFirst)
    expect(later.open.mathDiagnostics).toBeUndefined()
    expect(later.lines.map((l) => [l.line, l.lines])).toEqual(direct.lines.map((l) => [l.line, l.lines]))
    expect(later.runs.length).toBe(1)
    expect(later.runs[0]!.servable).toBe(true)
    expect(later.open.layoutFingerprint).toBe(direct.open.layoutFingerprint)
  }, 120_000)

  it('with an unreadable math font keeps the picture, with the diagnostic and no text served', async () => {
    const later = await paintDeck(await sheet(), undefined, { officeMath: true, mathFontPath: MISSING }, tilesFirst)
    expect(later.open.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-picture-fallback', message: expect.any(String) }])
    expect(later.lines.length).toBe(0)
    expect(later.runs.length).toBe(0)
  }, 120_000)
})
