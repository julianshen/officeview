/** `officeMath` reaches the render workers: a pool built with it opens documents under the on-fingerprint. */
import { afterAll, describe, expect, it } from 'bun:test'
import { loadConfig } from '../src/config'
import { layoutFingerprint } from '../src/render'
import { Pool } from '../src/pool'
import { equationDocx, refusedEquationDocx } from './fixtures/equation-docx'

const pools: Pool[] = []
const mk = (o: ConstructorParameters<typeof Pool>[0]) => { const p = new Pool(o); pools.push(p); return p }
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })

describe('officeMath through the pool', () => {
  it('a default pool opens under the off fingerprint', async () => {
    const open = await mk({ workers: 1 }).open('eq', await equationDocx(), 'visible-only')
    expect(open.layoutFingerprint).toBe(layoutFingerprint('visible-only@1'))
  }, 60_000)

  it('an officeMath pool opens under the on fingerprint', async () => {
    const open = await mk({ workers: 1, officeMath: true }).open('eq', await equationDocx(), 'visible-only')
    expect(open.layoutFingerprint).toBe(layoutFingerprint('visible-only@1', { officeMath: true }))
    expect(open.layoutFingerprint).not.toBe(layoutFingerprint('visible-only@1'))
  }, 60_000)
})

describe('equation diagnostics through the pool', () => {
  it('an officeMath pool\'s open carries the page whose equation fell back; a default pool\'s carries none', async () => {
    const on = await mk({ workers: 1, officeMath: true }).open('refused', await refusedEquationDocx(), 'visible-only')
    expect(on.mathDiagnostics).toEqual([{ unit: 0, kind: 'math-linear-fallback', message: expect.any(String) }])
    const off = await mk({ workers: 1 }).open('refused', await refusedEquationDocx(), 'visible-only')
    expect('mathDiagnostics' in off).toBe(false)
  }, 60_000)
})

describe('officeMath in the server config', () => {
  it('off by default; OV_OFFICE_MATH=1 turns it on; another value refuses', () => {
    expect(loadConfig({}, ['--demo']).officeMath).toBe(false)
    expect(loadConfig({ OV_OFFICE_MATH: '0' }, ['--demo']).officeMath).toBe(false)
    expect(loadConfig({ OV_OFFICE_MATH: '1' }, ['--demo']).officeMath).toBe(true)
    expect(() => loadConfig({ OV_OFFICE_MATH: 'yes' }, ['--demo'])).toThrow()
  })
})

describe('the region through the pool and the server config', () => {
  it('OV_REGION names a supported region; en-US and unset are the default; another value refuses', () => {
    expect('region' in loadConfig({}, ['--demo'])).toBe(false)
    expect('region' in loadConfig({ OV_REGION: 'en-US' }, ['--demo'])).toBe(false)
    expect(loadConfig({ OV_REGION: 'zh-Hant-TW' }, ['--demo']).region).toBe('zh-TW')
    expect(loadConfig({ OV_REGION: 'de' }, ['--demo']).region).toBe('de-DE')
    expect(() => loadConfig({ OV_REGION: 'fr-FR' }, ['--demo'])).toThrow()
  })
  it('a region pool opens under its own fingerprint', async () => {
    const open = await mk({ workers: 1, region: 'zh-TW' }).open('eq', await equationDocx(), 'visible-only')
    expect(open.layoutFingerprint).toBe(layoutFingerprint('visible-only@1', { region: 'zh-TW' }))
    expect(open.layoutFingerprint).not.toBe(layoutFingerprint('visible-only@1'))
  }, 60_000)
})
