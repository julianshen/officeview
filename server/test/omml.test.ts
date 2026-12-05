/** Word equations on the server: opt-in, the font read from disk, the fingerprint tracking the option. */
import { describe, expect, it } from 'bun:test'
import { equationDocx } from './fixtures/equation-docx'
import { DocumentHost, layoutFingerprint, type PaintObserver } from '../src/render'

/** Counts the calls the painter makes on its context, by method name, and the strings drawn with fillText. */
function recorder() {
  const calls: Record<string, number> = {}
  const texts: string[] = []
  const observer: PaintObserver = {
    beforeUnit() {}, afterUnit() {},
    wrap: (ctx) => new Proxy(ctx, {
      get(target, key) {
        const value = Reflect.get(target, key) as unknown
        if (typeof value !== 'function') return value
        return (...args: unknown[]) => {
          calls[String(key)] = (calls[String(key)] ?? 0) + 1
          if (key === 'fillText') texts.push(String(args[0]))
          return (value as (...a: unknown[]) => unknown).apply(target, args)
        }
      },
    }),
  }
  return { observer, calls, texts }
}

async function paint(officeMath: boolean) {
  const host = new DocumentHost(undefined, undefined, { officeMath })
  const { docKey, layoutFingerprint: fingerprint } = await host.open('eq', await equationDocx(), 'visible-only')
  const rec = recorder()
  const unit = host.render(docKey, { unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [rec.observer])
  host.drop(docKey)
  return { ...rec, fingerprint, unit }
}

describe('officeMath on the server', () => {
  it('draws the equation as path commands and no fillText of its linear text', async () => {
    const on = await paint(true)
    expect(on.calls.fill ?? 0).toBeGreaterThan(0)
    expect(on.calls.bezierCurveTo ?? 0).toBeGreaterThan(0)
    expect(on.texts.join('')).not.toContain('QXZ')
    expect(on.texts.join('')).toContain('Area')
  }, 30_000)

  it('is off by default: the equation is its linear text, drawn with fillText', async () => {
    const off = await paint(false)
    expect(off.texts.join('')).toContain('QXZ')
    expect(off.calls.bezierCurveTo ?? 0).toBe(0)
  }, 30_000)

  it('the layout fingerprint differs between on and off, and off is the unchanged one', async () => {
    const on = await paint(true), off = await paint(false)
    expect(on.fingerprint).not.toBe(off.fingerprint)
    expect(off.fingerprint).toBe(layoutFingerprint('visible-only@1'))
    expect(on.fingerprint).toBe(layoutFingerprint('visible-only@1', { officeMath: true }))
  }, 30_000)

  it('renders the same pixels twice with the option on (one font read, a stable reader)', async () => {
    const a = await paint(true), b = await paint(true)
    expect(a.unit.kind).toBe('raster')
    expect(Buffer.from((a.unit as { png: Uint8Array }).png).equals(Buffer.from((b.unit as { png: Uint8Array }).png))).toBe(true)
  }, 30_000)
})
