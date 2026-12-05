/** A math font that cannot be read never blocks an open: equations stay linear text, other documents open as ever. */
import { describe, expect, it } from 'bun:test'
import { join } from 'node:path'
import { tmpdir } from 'node:os'
import { buildDocx, buildXlsx } from '../../src/testdata/ooxml-builders'
import { equationDocx } from './fixtures/equation-docx'
import { DocumentHost, layoutFingerprint, type PaintObserver } from '../src/render'

/** A path no test creates: the font read fails with ENOENT, as a missing or unreadable install would. */
const MISSING = join(tmpdir(), `officeview-no-such-math-font-${process.pid}.otf`)

function texts() {
  const drawn: string[] = []
  const observer: PaintObserver = {
    beforeUnit() {}, afterUnit() {},
    wrap: (ctx) => new Proxy(ctx, {
      get(target, key) {
        const value = Reflect.get(target, key) as unknown
        if (typeof value !== 'function') return value
        return (...args: unknown[]) => {
          if (key === 'fillText') drawn.push(String(args[0]))
          return (value as (...a: unknown[]) => unknown).apply(target, args)
        }
      },
    }),
  }
  return { observer, drawn }
}

describe('officeMath with the math font unavailable', () => {
  it('an equation document opens, under a well-defined fingerprint, and paints its linear text', async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true, mathFontPath: MISSING })
    const open = await host.open('eq', await equationDocx(), 'visible-only')
    expect(open.layoutFingerprint).toBe(layoutFingerprint('visible-only@1', { officeMath: true, mathFontPath: MISSING }))
    expect(open.layoutFingerprint).not.toBe(layoutFingerprint('visible-only@1'))
    expect(open.layoutFingerprint).not.toBe(layoutFingerprint('visible-only@1', { officeMath: true }))
    const rec = texts()
    host.render(open.docKey, { unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' } }, [rec.observer])
    expect(rec.drawn.join('')).toContain('QXZ')
    host.drop(open.docKey)
  }, 30_000)

  it('a Word document without equations and a workbook open as they do with the option off', async () => {
    const host = new DocumentHost(undefined, undefined, { officeMath: true, mathFontPath: MISSING })
    const plain = await host.open('plain', await buildDocx([{ runs: [{ text: 'Hello' }] }]), 'visible-only')
    expect(plain.units.length).toBe(1)
    const sheet = await host.open('sheet', await buildXlsx([{ name: 'S', rows: [{ r: 1, cells: [{ ref: 'A1', v: 1 }] }] }]), 'visible-only')
    expect(sheet.format).toBe('xlsx')
    expect(sheet.units.length).toBe(1)
    host.drop(plain.docKey)
    host.drop(sheet.docKey)
  }, 30_000)

  it('the off fingerprint ignores the font path', () => {
    expect(layoutFingerprint('visible-only@1', { mathFontPath: MISSING })).toBe(layoutFingerprint('visible-only@1'))
  })

  it('the open reports the page whose equations fell back; with the font, or the option off, it reports none', async () => {
    const missing = new DocumentHost(undefined, undefined, { officeMath: true, mathFontPath: MISSING })
    const fell = await missing.open('eq', await equationDocx(), 'visible-only')
    expect(fell.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-linear-fallback', message: expect.stringContaining('could not be read') }])
    missing.drop(fell.docKey)
    for (const options of [{ officeMath: true }, {}]) {
      const host = new DocumentHost(undefined, undefined, options)
      const open = await host.open('eq', await equationDocx(), 'visible-only')
      expect('mathDiagnostics' in open).toBe(false)
      host.drop(open.docKey)
    }
  }, 30_000)
})
