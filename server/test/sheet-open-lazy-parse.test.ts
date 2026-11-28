/**
 * Large-open speed, Part A, Task 2 (spec A2, A3, A4): a tiles XLSX open parses the projected package once, under
 * `valuePolicy: 'cached'`; the engine-values parse waits for the first units use and is built once.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { DocumentHost, RenderRefusal } from '../src/render'
import type { XlsxDocument } from '../../src/xlsx/types'
import { grid500x100, sentinels } from './sheet-fixtures'
import { rejection } from './fixtures/rejection'

const hosts: DocumentHost[] = []
const fresh = () => { const h = new DocumentHost(); hosts.push(h); return h }
afterAll(() => { for (const h of hosts) for (const k of [...(h as unknown as { docs: Map<string, unknown> }).docs.keys()]) h.drop(k) })

type Entry = { parsed?: XlsxDocument; projectedPkg?: { read: (...a: unknown[]) => unknown }; parsedBuild?: Promise<XlsxDocument>; savedParse?: XlsxDocument; paintables?: unknown }
const entryOf = (h: DocumentHost, key: string) => (h as unknown as { docs: Map<string, Entry> }).docs.get(key)!

describe('a tiles open parses once; the engine parse is lazy (A2)', () => {
  test('tiles open does no engine parse', async () => {
    for (const bytes of [await grid500x100(), await sentinels()]) {
      const h = fresh()
      const o = await h.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
      const e = entryOf(h, o.docKey)
      expect(h.engineParses).toBe(0)
      expect(h.parses).toBe(1)
      expect(e.parsed).toBeUndefined()
      expect(e.projectedPkg).toBeDefined()
      expect(e.savedParse).toBeDefined()
      const base = fresh()
      const b = await base.open('doc', bytes, 'visible-only')
      expect(base.engineParses).toBe(1)
      expect(o.sheets).toEqual(b.sheets)
      if (bytes.length < 100_000) expect(o.units).toEqual(b.units)
    }
  }, 60_000)

  test('the retained projected package holds no read cache; the lazy build leaves no package', async () => {
    const h = fresh()
    const o = await h.open('doc', await sentinels(), 'visible-only', { sheetMode: 'tiles' })
    const e = entryOf(h, o.docKey)
    // The cached parse read parts through the package's cache (text, bytes, parsed XML): the entry keeps the archive, not those reads.
    expect((e.projectedPkg as unknown as { cache: Map<string, unknown> }).cache.size).toBe(0)
    await h.ensurePaintables(o.docKey)
    expect(e.projectedPkg).toBeUndefined()
    expect(e.parsedBuild).toBeUndefined()
  }, 60_000)

  test('first units use builds it once', async () => {
    const h = fresh()
    const o = await h.open('doc', await sentinels(), 'visible-only', { sheetMode: 'tiles' })
    const e = entryOf(h, o.docKey)
    await Promise.all([h.ensurePaintables(o.docKey), h.ensurePaintables(o.docKey)])
    expect(h.engineParses).toBe(1)
    expect(h.paintablesBuilt).toBe(1)
    expect(e.projectedPkg).toBeUndefined()
    expect(e.parsed).toBeDefined()
    expect(e.parsedBuild).toBeUndefined()
    expect(h.parses).toBe(1)
  }, 60_000)

  test('units open joining a tiles entry', async () => {
    const bytes = await sentinels()
    const h = fresh()
    const t = await h.open('doc', bytes, 'visible-only', { sheetMode: 'tiles' })
    const u = await h.open('doc', bytes, 'visible-only')
    expect(u.docKey).toBe(t.docKey)
    expect(h.engineParses).toBe(1)
    expect(h.parses).toBe(1)
    expect(entryOf(h, u.docKey).projectedPkg).toBeUndefined()
  }, 60_000)

  test('units open stays eager', async () => {
    const h = fresh()
    const o = await h.open('doc', await sentinels(), 'visible-only')
    expect(h.engineParses).toBe(1)
    expect(entryOf(h, o.docKey).projectedPkg).toBeUndefined()
    expect(entryOf(h, o.docKey).parsed).toBeDefined()
  }, 60_000)

  test('drop during lazy parse', async () => {
    const h = fresh()
    const o = await h.open('doc', await sentinels(), 'visible-only', { sheetMode: 'tiles' })
    const pending = h.ensurePaintables(o.docKey)
    h.drop(o.docKey)
    const reason = await rejection(pending)
    expect(reason).toBeInstanceOf(RenderRefusal)
    expect(reason).toMatchObject({ code: 'unknown-doc' })
    expect(h.docCount).toBe(0)
  }, 60_000)

  test('failed lazy parse is retried', async () => {
    const h = fresh()
    const o = await h.open('doc', await sentinels(), 'visible-only', { sheetMode: 'tiles' })
    const e = entryOf(h, o.docKey)
    const real = e.projectedPkg!
    e.projectedPkg = new Proxy(real, { get: () => { throw new Error('stub read failure') } })
    expect(await rejection(h.ensurePaintables(o.docKey))).toBeInstanceOf(Error)
    expect(e.projectedPkg).toBeDefined()
    expect(e.parsed).toBeUndefined()
    expect(e.parsedBuild).toBeUndefined()
    expect(h.engineParses).toBe(0)
    e.projectedPkg = real
    await h.ensurePaintables(o.docKey)
    expect(h.engineParses).toBe(1)
    expect(e.parsed).toBeDefined()
    expect(e.projectedPkg).toBeUndefined()
  }, 60_000)

  test('lazy parse reads the projected package', async () => {
    const h = fresh()
    const o = await h.open('doc', await sentinels(), 'visible-only', { sheetMode: 'tiles' })
    expect(o.sheets).toEqual(['S'])
    await h.ensurePaintables(o.docKey)
    expect(entryOf(h, o.docKey).parsed!.sheets.map((s) => s.name)).toEqual([...o.sheets!])
  }, 60_000)
})
