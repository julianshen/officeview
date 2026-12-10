/**
 * A display equation broken across two pages is served on the page holding its first line, but only when the lines
 * on the following page are proven visible too: the page's own pass cannot see them, so `prepare` paints the next
 * page through the occlusion observer and joins the evidence. Anything short of every line visible keeps it withheld.
 */
import { afterAll, describe, expect, it } from 'bun:test'
import { PAINT_MATH, type PaintMath, type PaintMathLine } from '../../src/core/text-recording'
import { occlusionObserver } from '../src/occlusion'
import { DocumentHost } from '../src/render'
import { wrappedEquationDocx } from './fixtures/equation-docx'

const hosts: DocumentHost[] = []
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })
const split = () => wrappedEquationDocx({ pageTwips: 4320 })

/** Paints one page of the split document through an occlusion observer; `after` may paint over the page. */
async function observed(unitIndex: number, after?: (ctx: CanvasRenderingContext2D) => void) {
  const host = new DocumentHost(undefined, undefined, { officeMath: true }); hosts.push(host)
  const open = await host.open('split', await split(), 'visible-only')
  const { w, h } = open.units[unitIndex]!
  const obs = occlusionObserver(Math.ceil(w), Math.ceil(h))
  const keys: object[] = []
  const spy = {
    beforeUnit() {},
    afterUnit(ctx: CanvasRenderingContext2D) { after?.(ctx) },
    wrap: (ctx: CanvasRenderingContext2D) => new Proxy(ctx, {
      get(target, key) {
        if (key === PAINT_MATH) {
          const inner = Reflect.get(target, key) as PaintMath
          return (line: PaintMathLine, draw: () => void) => { if (line.equation && !keys.includes(line.equation)) keys.push(line.equation); inner(line, draw) }
        }
        const v = Reflect.get(target, key) as unknown
        return typeof v === 'function' ? (v as (...a: unknown[]) => unknown).bind(target) : v
      },
      set: (target, key, value) => Reflect.set(target, key, value),
    }),
  }
  host.render(open.docKey, { unitIndex, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [obs, spy])
  return { obs, key: keys[0]!, w, h }
}
const whiteOut = (ctx: CanvasRenderingContext2D) => { ctx.save(); ctx.setTransform(1, 0, 0, 1, 0, 0); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, 4000, 4000); ctx.restore() }

describe('the occlusion observer and an equation broken across pages', () => {
  it('the first page reports the equation as pending, with the lines it holds', async () => {
    const { obs, key } = await observed(0)
    const pending = obs.mathPending()
    expect(pending.length).toBe(1)
    expect(pending[0]!.key).toBe(key)
    expect(pending[0]!.have[0]).toBe(0)
    expect(pending[0]!.have.length).toBeLessThan(pending[0]!.lines)
    expect(obs.runDetails().filter((r) => r.text.includes('QXZ'))).toEqual([expect.objectContaining({ servable: false, reason: 'off-surface' })])
  }, 30_000)

  it('the following page reports its continuation lines as visible, and serves no run for them', async () => {
    const first = await observed(0), second = await observed(1)
    const continuation = [...second.obs.mathContinuations().values()]
    expect(continuation.length).toBe(1)
    expect(continuation[0]!.reason).toBeUndefined()
    expect(first.obs.mathPending()[0]!.have.length + continuation[0]!.lines.length).toBe(first.obs.mathPending()[0]!.lines)
    expect(second.obs.runDetails().filter((r) => r.text.includes('QXZ'))).toEqual([])
  }, 30_000)

  it('a continuation line painted over is reported with its reason', async () => {
    const second = await observed(1, whiteOut)
    expect([...second.obs.mathContinuations().values()][0]!.reason).toBe('covered')
  }, 30_000)

  it('a first page whose own line is painted over is not pending', async () => {
    const first = await observed(0, whiteOut)
    expect(first.obs.mathPending()).toEqual([])
  }, 30_000)

  it('confirming the equation makes the first page\'s run servable', async () => {
    const { obs, key } = await observed(0)
    obs.confirmMath(key)
    expect(obs.runDetails().filter((r) => r.text.includes('QXZ'))).toEqual([expect.objectContaining({ servable: true })])
  }, 30_000)
})

describe('prepare joins the evidence of the following page', () => {
  const search = (host: DocumentHost, docKey: string, unit: number) => {
    host.text(docKey, { op: 'prepare', unit })
    const found = host.text(docKey, { op: 'search', query: 'QXZ', caseSensitive: true, fromUnit: unit, toUnit: unit, maxMatches: 10 } as never) as { matches: unknown[] }
    return found.matches.length
  }
  const opened = async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true }); hosts.push(host)
    const open = await host.open('split', await split(), 'visible-only')
    return { host, docKey: open.docKey }
  }

  it('every line visible on both pages: the first page serves the text, the second none', async () => {
    const { host, docKey } = await opened()
    expect(search(host, docKey, 0)).toBe(1)
    expect(search(host, docKey, 1)).toBe(0)
  }, 30_000)

/** Replaces page `index`'s paint for one host. */
  const patchPage = (host: DocumentHost, index: number, paint: (page: { paint(ctx: CanvasRenderingContext2D): void }, ctx: CanvasRenderingContext2D) => void) => {
    const inner = host as unknown as { paintablesOf(doc: unknown): Array<{ paint(ctx: CanvasRenderingContext2D): void }> }
    const real = inner.paintablesOf.bind(host)
    inner.paintablesOf = (doc) => real(doc).map((page, i) => i !== index ? page : Object.assign(Object.create(Object.getPrototypeOf(page)), page, { paint(ctx: CanvasRenderingContext2D) { paint(page, ctx) } })) as never
  }

  it('the following page\'s lines painted over: the first page withholds the text', async () => {
    const { host, docKey } = await opened()
    await host.ensurePaintables(docKey)
    patchPage(host, 1, (page, ctx) => { page.paint(ctx); whiteOut(ctx) })
    expect(search(host, docKey, 0)).toBe(0)
  }, 30_000)

  it('the following page holding none of its lines: withheld', async () => {
    const { host, docKey } = await opened()
    await host.ensurePaintables(docKey)
    patchPage(host, 1, () => {})
    expect(search(host, docKey, 0)).toBe(0)
  }, 30_000)

  it('a following page whose paint throws: the first page is still prepared, with the equation withheld', async () => {
    const { host, docKey } = await opened()
    await host.ensurePaintables(docKey)
    patchPage(host, 1, () => { throw new Error('boom') })
    expect(search(host, docKey, 0)).toBe(0)
  }, 30_000)

  it('the evidence pass creates no further canvas', async () => {
    const { host, docKey } = await opened()
    await host.ensurePaintables(docKey)
    const backend = host.backend as unknown as { createCanvas(w: number, h: number): unknown }
    const real = backend.createCanvas.bind(backend)
    const sizes: string[] = []
    backend.createCanvas = (w, h) => { sizes.push(`${w}x${h}`); return real(w, h) }
    try { expect(search(host, docKey, 0)).toBe(1) } finally { backend.createCanvas = real }
    // one unit-sized canvas for the visual pass (span recording uses a 4 × 4 one)
    expect(sizes.filter((size) => size !== '4x4').length).toBe(1)
  }, 30_000)

  it('an equation broken over three pages is served when every line on all three is visible', async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true }); hosts.push(host)
    const open = await host.open('three', await wrappedEquationDocx({ pageTwips: 3800 }), 'visible-only')
    expect(open.units.length).toBe(3)
    expect(search(host, open.docKey, 0)).toBe(1)
  }, 30_000)

  it('an equation broken over four pages is withheld: only two following pages are checked', async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true }); hosts.push(host)
    const open = await host.open('four', await wrappedEquationDocx({ pageTwips: 3600 }), 'visible-only')
    expect(open.units.length).toBe(4)
    expect(search(host, open.docKey, 0)).toBe(0)
  }, 30_000)

  it('…and withheld when its third page is painted over', async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true }); hosts.push(host)
    const open = await host.open('three', await wrappedEquationDocx({ pageTwips: 3800 }), 'visible-only')
    await host.ensurePaintables(open.docKey)
    patchPage(host, 2, (page, ctx) => { page.paint(ctx); whiteOut(ctx) })
    expect(search(host, open.docKey, 0)).toBe(0)
  }, 30_000)
})
