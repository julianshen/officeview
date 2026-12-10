/** Equations drawn as paths (officeMath on) still serve their linear text: search, copy and the occlusion evidence. */
import { afterAll, describe, expect, it } from 'bun:test'
import { createCanvas } from '@napi-rs/canvas'
import { Pool, type PoolTextJob } from '../src/pool'
import type { TextReply } from '../src/text/served'
import { occlusionObserver } from '../src/occlusion'
import { DocumentHost } from '../src/render'
import { PAINT_MATH, type PaintMath, type PaintMathLine } from '../../src/core/text-recording'
import { equationDocx, wrappedEquationDocx } from './fixtures/equation-docx'

const pools: Pool[] = []
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })

async function opened(officeMath: boolean) {
  const p = new Pool({ workers: 1, officeMath })
  pools.push(p)
  const docRef = `eq-${officeMath ? 'on' : 'off'}`
  await p.open(docRef, await equationDocx(), 'visible-only')
  return (job: Record<string, unknown>) => p.text('s1', { docRef, contentPolicy: 'visible-only', ...job } as PoolTextJob)
}
const search = { op: 'search', query: 'QXZ', caseSensitive: true, fromUnit: 0, toUnit: 0, maxMatches: 10 }
const copyAll = { op: 'copy', range: { all: true }, maxParagraphs: null, maxBytes: 1 << 20 }

describe('equation text through the pool', () => {
  for (const officeMath of [true, false]) {
    it(`search and copy serve the equation's linear text (officeMath ${officeMath ? 'on' : 'off'})`, async () => {
      const text = await opened(officeMath)
      const found = await text(search) as Extract<TextReply, { op: 'search' }>
      expect(found.matches.length).toBe(1)
      const copied = await text(copyAll) as Extract<TextReply, { op: 'copy' }> & { text: string }
      expect(copied.text).toContain('Area')
      expect(copied.text).toContain('QXZ')
    }, 60_000)
  }
})

describe('path-drawn equation evidence from the Word painter', () => {
  it('records the equation as one servable run over its drawn box', async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true })
    const open = await host.open('eq', await equationDocx(), 'visible-only')
    const { w, h } = open.units[0]!
    const obs = occlusionObserver(Math.ceil(w), Math.ceil(h))
    host.render(open.docKey, { unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [obs])
    host.drop(open.docKey)
    const eq = obs.runDetails().filter((r) => r.text.includes('QXZ'))
    expect(eq.length).toBe(1)
    expect(eq[0]!.servable).toBe(true)
    expect(eq[0]!.ink.width).toBeGreaterThan(0)
    expect(eq[0]!.ink.height).toBeGreaterThan(0)
  }, 30_000)
})

/** Calls the hook the way the Word painter does: `draw` paints the line's glyphs, then the box is announced. */
const hook = (c: CanvasRenderingContext2D) => (c as unknown as Record<symbol, PaintMath | undefined>)[PAINT_MATH]
function announce(c: CanvasRenderingContext2D, line: Partial<PaintMathLine> & Pick<PaintMathLine, 'x' | 'y' | 'width' | 'height'>, draw: () => void = () => {}) {
  const full: PaintMathLine = { text: 'x', paint: '#000', line: 0, lines: 1, ...line }
  const paintMath = hook(c)
  if (paintMath) paintMath(full, draw)
  else draw()
}
const glyphs = (c: CanvasRenderingContext2D, x: number, y: number, w: number, h: number, paint = '#000') => () => {
  c.fillStyle = paint
  c.beginPath(); c.moveTo(x, y + h / 2); c.bezierCurveTo(x + w / 3, y, x + (2 * w) / 3, y + h, x + w, y + h / 2); c.lineTo(x, y + h); c.closePath(); c.fill()
}
/** An equation as the painter draws it: its glyph paths inside the hook's `draw`, then its box. */
const equation = (c: CanvasRenderingContext2D, paint = '#000') => announce(c, { text: 'QXZ/c', x: 20, y: 20, width: 60, height: 40, paint }, glyphs(c, 20, 20, 60, 40, paint))
function run(paint: (ctx: CanvasRenderingContext2D) => void, w = 200, h = 100) {
  const ctx = createCanvas(w, h).getContext('2d') as unknown as CanvasRenderingContext2D
  const o = occlusionObserver(w, h)
  const wrapped = o.wrap(ctx)
  o.beforeUnit(wrapped, 0)
  paint(wrapped)
  o.afterUnit(wrapped, 0)
  return { evidence: o.evidence(), runs: o.runDetails() }
}

describe('PAINT_MATH occlusion evidence', () => {
  it('the equation\'s own glyph paths do not withhold it', () => {
    const { evidence, runs } = run((c) => equation(c))
    expect(evidence).toMatchObject({ runs: 1, servable: 1, servableText: ['QXZ/c'] })
    expect(runs[0]!.ink).toEqual({ x: 20, y: 20, width: 60, height: 40 })
  })
  it('the box follows the current transform', () => {
    const { runs } = run((c) => { c.translate(10, 5); c.scale(2, 1); announce(c, { x: 5, y: 10, width: 20, height: 10 }) })
    expect(runs[0]!.ink).toEqual({ x: 20, y: 15, width: 40, height: 10 })
  })
  it('an opaque paint over it afterwards withholds it (covered)', () => {
    const { evidence } = run((c) => { equation(c); c.fillStyle = '#fff'; c.fillRect(10, 10, 100, 60) })
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { covered: 1 } })
  })
  it('a clip that cuts the box withholds it (clipped)', () => {
    const { evidence } = run((c) => { c.beginPath(); c.rect(0, 0, 50, 100); c.clip(); equation(c) })
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { clipped: 1 } })
  })
  it('a transparent equation is withheld (transparent)', () => {
    const { evidence } = run((c) => equation(c, 'rgba(0,0,0,0)'))
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { transparent: 1 } })
  })
  it('a box off the surface is withheld (off-surface)', () => {
    const { evidence } = run((c) => announce(c, { x: 180, y: 20, width: 60, height: 40 }))
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { 'off-surface': 1 } })
  })
})

/** A three-line display equation: line 0 carries the text, lines 1 and 2 are its continuations. */
function wrapped(c: CanvasRenderingContext2D, o: { skip?: number; clipLine?: number } = {}) {
  const key = {}
  for (const line of [0, 1, 2]) {
    if (line === o.skip) continue
    const y = 10 + line * 25
    if (line === o.clipLine) { c.save(); c.beginPath(); c.rect(0, 0, 200, y + 5); c.clip() }
    announce(c, { text: line === 0 ? 'QXZ+a+b' : '', x: 20, y, width: 100, height: 22, equation: key, line, lines: 3 }, glyphs(c, 20, y, 100, 22))
    if (line === o.clipLine) c.restore()
  }
}

describe('PAINT_MATH evidence for a broken display equation', () => {
  it('every line visible: one servable run, inked by its first line', () => {
    const { evidence, runs } = run((c) => wrapped(c))
    expect(evidence).toMatchObject({ runs: 1, servable: 1, servableText: ['QXZ+a+b'] })
    expect(runs[0]!.ink).toEqual({ x: 20, y: 10, width: 100, height: 22 })
  })
  it('a continuation line\'s own glyphs reaching into an earlier line\'s box do not withhold it', () => {
    const { evidence } = run((c) => {
      const key = {}
      announce(c, { text: 'QXZ', x: 20, y: 10, width: 100, height: 30, equation: key, line: 0, lines: 2 }, glyphs(c, 20, 10, 100, 30))
      announce(c, { text: '', x: 20, y: 30, width: 100, height: 30, equation: key, line: 1, lines: 2 }, glyphs(c, 20, 30, 100, 30))
    })
    expect(evidence).toMatchObject({ runs: 1, servable: 1 })
  })
  it('a continuation line covered by later opaque paint withholds the text (covered)', () => {
    const { evidence } = run((c) => { wrapped(c); c.fillStyle = '#fff'; c.fillRect(10, 60, 150, 30) })
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { covered: 1 } })
  })
  it('a clipped continuation line withholds the text (clipped)', () => {
    const { evidence } = run((c) => wrapped(c, { clipLine: 2 }))
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { clipped: 1 } })
  })
  it('a continuation line off the surface withholds the text (off-surface)', () => {
    const { evidence } = run((c) => wrapped(c), 200, 50)
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { 'off-surface': 1 } })
  })
  it('a continuation line never drawn on this surface (another page) withholds the text (off-surface)', () => {
    const { evidence } = run((c) => wrapped(c, { skip: 2 }))
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { 'off-surface': 1 } })
  })
  it('continuation lines without their first line record nothing', () => {
    const { evidence } = run((c) => wrapped(c, { skip: 0 }))
    expect(evidence).toMatchObject({ runs: 0 })
  })
})

/** Paints unit `unitIndex` of `bytes` with officeMath on; `after` may paint over it, with each announced line's device box. */
async function paintWrapped(bytes: Uint8Array, unitIndex: number, after?: (ctx: CanvasRenderingContext2D, lines: Array<{ line: number; box: [number, number, number, number] }>) => void) {
  const host = new DocumentHost(undefined, undefined, { officeMath: true })
  const open = await host.open('wrapped', bytes, 'visible-only')
  const { w, h } = open.units[unitIndex]!
  const obs = occlusionObserver(Math.ceil(w), Math.ceil(h))
  const lines: Array<{ line: number; box: [number, number, number, number] }> = []
  const spy = {
    beforeUnit() {},
    afterUnit(ctx: CanvasRenderingContext2D) { after?.(ctx, lines) },
    wrap: (ctx: CanvasRenderingContext2D) => new Proxy(ctx, {
      get(target, key) {
        if (key === PAINT_MATH) {
          const inner = Reflect.get(target, key) as PaintMath | undefined
          return (line: PaintMathLine, draw: () => void) => {
            const t = target.getTransform()
            lines.push({ line: line.line, box: [t.a * line.x + t.e, t.d * line.y + t.f, t.a * line.width, t.d * line.height] })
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
  host.render(open.docKey, { unitIndex, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [obs, spy])
  host.drop(open.docKey)
  return { runs: obs.runDetails().filter((r) => r.text.includes('QXZ')), lines }
}

describe('a broken display equation from the Word painter', () => {
  it('on one page with every line visible: its text is served once, and every line was announced', async () => {
    const { runs, lines } = await paintWrapped(await wrappedEquationDocx(), 0)
    expect(lines.length).toBeGreaterThanOrEqual(2)
    expect(runs.length).toBe(1)
    expect(runs[0]!.servable).toBe(true)
  }, 30_000)

  it('a continuation line covered by later opaque paint withholds the text', async () => {
    const { runs, lines } = await paintWrapped(await wrappedEquationDocx(), 0, (ctx, announced) => {
      const last = announced.at(-1)!
      ctx.save(); ctx.setTransform(1, 0, 0, 1, 0, 0); ctx.fillStyle = '#fff'; ctx.fillRect(...last.box); ctx.restore()
    })
    expect(lines.at(-1)!.line).toBeGreaterThan(0)
    expect(runs.length).toBe(1)
    expect(runs[0]).toMatchObject({ servable: false, reason: 'covered' })
  }, 30_000)

  it('split across a page break: page 1 does not serve it, page 2 has no run for it', async () => {
    const bytes = await wrappedEquationDocx({ pageTwips: 4320 })
    const first = await paintWrapped(bytes, 0), second = await paintWrapped(bytes, 1)
    expect(first.lines[0]!.line).toBe(0)
    expect(second.lines.length).toBeGreaterThan(0)
    expect(second.lines.every((l) => l.line > 0)).toBe(true)
    expect(first.runs).toEqual([expect.objectContaining({ servable: false, reason: 'off-surface' })])
    expect(second.runs).toEqual([])
  }, 30_000)

  it('through the pool: served when whole, and when split across pages with every line visible', async () => {
    const p = new Pool({ workers: 1, officeMath: true })
    pools.push(p)
    const ask = async (docRef: string, bytes: Uint8Array, toUnit: number) => {
      await p.open(docRef, bytes, 'visible-only')
      const found = await p.text('s1', { docRef, contentPolicy: 'visible-only', op: 'search', query: 'QXZ', caseSensitive: true, fromUnit: 0, toUnit, maxMatches: 10 } as PoolTextJob) as Extract<TextReply, { op: 'search' }>
      const copied = await p.text('s1', { docRef, contentPolicy: 'visible-only', ...copyAll } as PoolTextJob) as Extract<TextReply, { op: 'copy' }> & { text: string }
      return { matches: found.matches.length, copied: copied.text }
    }
    const whole = await ask('whole', await wrappedEquationDocx(), 0)
    expect(whole.matches).toBe(1)
    expect(whole.copied).toContain('QXZ')
    const split = await ask('split', await wrappedEquationDocx({ pageTwips: 4320 }), 1)
    // Served once, on the page holding its first line: prepare proved the following page's lines visible
    // (omml-split-text.test.ts has the withheld cases).
    expect(split.matches).toBe(1)
    expect(split.copied.split('QXZ').length - 1).toBe(1)
  }, 60_000)
})
