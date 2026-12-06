/** Equations drawn as paths (officeMath on) still serve their linear text: search, copy and the occlusion evidence. */
import { afterAll, describe, expect, it } from 'bun:test'
import { createCanvas } from '@napi-rs/canvas'
import { Pool, type PoolTextJob } from '../src/pool'
import type { TextReply } from '../src/text/served'
import { occlusionObserver } from '../src/occlusion'
import { DocumentHost } from '../src/render'
import { PAINT_MATH } from '../../src/core/text-recording'
import { equationDocx } from './fixtures/equation-docx'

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

type MathHook = (text: string, x: number, y: number, width: number, height: number, paint: unknown) => void
const announce = (c: CanvasRenderingContext2D, ...a: Parameters<MathHook>) => (c as unknown as Record<symbol, MathHook | undefined>)[PAINT_MATH]?.(...a)
/** An equation as the painter draws it: glyph paths first, then the announcement of its box. */
const equation = (c: CanvasRenderingContext2D, paint = '#000') => {
  c.fillStyle = paint
  c.beginPath(); c.moveTo(20, 30); c.bezierCurveTo(40, 20, 60, 60, 80, 50); c.lineTo(20, 50); c.closePath(); c.fill()
  announce(c, 'QXZ/c', 20, 20, 60, 40, paint)
}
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
  it('the equation\'s own glyph paths, drawn before the announcement, do not withhold it', () => {
    const { evidence, runs } = run((c) => equation(c))
    expect(evidence).toMatchObject({ runs: 1, servable: 1, servableText: ['QXZ/c'] })
    expect(runs[0]!.ink).toEqual({ x: 20, y: 20, width: 60, height: 40 })
  })
  it('the box follows the current transform', () => {
    const { runs } = run((c) => { c.translate(10, 5); c.scale(2, 1); announce(c, 'x', 5, 10, 20, 10, '#000') })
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
    const { evidence } = run((c) => announce(c, 'x', 180, 20, 60, 40, '#000'))
    expect(evidence).toMatchObject({ runs: 1, servable: 0, reasons: { 'off-surface': 1 } })
  })
})
