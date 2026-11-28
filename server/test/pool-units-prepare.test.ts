/**
 * Large-open speed, Part A, Task 4 (owner decision 2026-11-28): a units `render` or `text` job on an XLSX entry a tiles
 * open created first runs a `units-prepare` step (the lazy engine parse and the paintables) on the owning slot, inside
 * the job's exclusive section, under `openDeadlineMs`; the job itself then runs under the render deadline.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { DEFAULT_CAPS } from '../src/admission'
import { Pool, RenderTimeout, TILE_BYTES_ESTIMATE, type PoolTileJob, type RenderJob } from '../src/pool'
import type { SheetClock } from '../src/sheet/clock'
import type { TileJob } from '../src/sheet/tile'
import { rejection } from './fixtures/rejection'

const root = resolve(import.meta.dir, '../..')
const sheet = new Uint8Array(readFileSync(resolve(root, 'corpus/poi-56295.xlsx')))
const deck = new Uint8Array(readFileSync(resolve(root, 'corpus/pypptx-test.pptx')))
const job = (docRef: string, extra: Partial<RenderJob> = {}): RenderJob => ({ docRef, contentPolicy: 'visible-only', unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'fixed' }, ...extra })
const UTC: SheetClock = { day: '2026-11-23', timeZone: 'UTC' }
const tile = (docRef: string, o: Partial<TileJob> = {}): PoolTileJob => ({ docRef, contentPolicy: 'visible-only', sheetIndex: 0, viewGen: 0, zoomStep: 5, dpr: 1, palette: 'light', col: 0, row: 0, mark: { kind: 'off' }, clock: UTC, ...o })
const pools: Pool[] = []
const mk = (o: ConstructorParameters<typeof Pool>[0]) => { const p = new Pool(o); pools.push(p); return p }
afterAll(async () => { await Promise.all(pools.map((p) => p.dispose())) })

describe('units prepare (Task 4)', () => {
  test('a units job on a tiles-created entry is prepared under the open deadline', async () => {
    // The lazy engine parse waits 2.5 s: past the 1.5 s render deadline, well inside the 30 s open deadline.
    const pool = mk({ workers: 1, testHooks: true, caps: { ...DEFAULT_CAPS, renderDeadlineMs: 1500 }, openDeadlineMs: 30_000, engineParseHangMsForTests: 2500 })
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    const r = await pool.render('s1', job('s'), 1024)
    expect(r.w).toBeGreaterThan(0)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 1, retired: 0 })
  }, 60_000)

  test('prepare runs once per entry', async () => {
    const pool = mk({ workers: 1, testHooks: true })
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    await pool.render('s1', job('s'), 1024)
    await pool.render('s1', job('s'), 1024)
    await pool.text('s1', { docRef: 's', contentPolicy: 'visible-only', op: 'a11y', unit: 0 })
    expect(pool.stats()).toMatchObject({ unitsPrepares: 1, retired: 0 })
  }, 60_000)

  test('a text job prepares a tiles-created entry too', async () => {
    const pool = mk({ workers: 1, testHooks: true })
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    await pool.text('s1', { docRef: 's', contentPolicy: 'visible-only', op: 'a11y', unit: 0 })
    expect(pool.stats()).toMatchObject({ unitsPrepares: 1 })
  }, 60_000)

  test('after a recycle the next units job is prepared again', async () => {
    // A units open, then a recycle: the re-open is a tiles open (`ensureOpen`), so the next units job prepares.
    const pool = mk({ workers: 1, testHooks: true, recyclePages: 1 })
    await pool.open('s', sheet, 'visible-only')
    await pool.render('s1', job('s'), 1024)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 0, recycled: 1 })
    await pool.render('s1', job('s'), 1024)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 1, recycled: 2 })
    await pool.render('s1', job('s'), 1024)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 2, recycled: 3, retired: 0 })
  }, 60_000)

  test('after a drop the re-opened entry is prepared again', async () => {
    const pool = mk({ workers: 1, testHooks: true })
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    await pool.render('s1', job('s'), 1024)
    pool.dropParsed('s', 'visible-only')
    await pool.render('s1', job('s'), 1024)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 2, retired: 0 })
  }, 60_000)

  test('a prepare timeout retires the worker and refuses the job like an open timeout', async () => {
    const pool = mk({ workers: 1, testHooks: true, openDeadlineMs: 4000, engineParseHangMsForTests: 20_000 })
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    const t0 = performance.now()
    expect(await rejection(pool.render('s1', job('s'), 1024))).toBeInstanceOf(RenderTimeout)
    // The hang awaits (never spins), so the retire does not wait it out.
    expect(performance.now() - t0).toBeLessThan(15_000)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 1, retired: 1, reserved: 0, running: 0 })
    expect(pool.stats().workers[0]).toMatchObject({ generation: 1, docs: 0 })
  }, 60_000)

  test('units-created entries are not prepared', async () => {
    const pool = mk({ workers: 1, testHooks: true })
    await pool.open('s', sheet, 'visible-only')
    await pool.render('s1', job('s'), 1024)
    await pool.text('s1', { docRef: 's', contentPolicy: 'visible-only', op: 'a11y', unit: 0 })
    // A tiles open joining the units-created entry keeps it prepared.
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    await pool.render('s1', job('s'), 1024)
    await pool.open('d', deck, 'visible-only')
    await pool.render('s1', job('d'), 1024)
    expect(pool.stats()).toMatchObject({ unitsPrepares: 0 })
  }, 60_000)

  test('tiles jobs never prepare', async () => {
    const pool = mk({ workers: 1, testHooks: true })
    await pool.open('s', sheet, 'visible-only', { sheetMode: 'tiles' })
    await pool.tile('s1', tile('s'), TILE_BYTES_ESTIMATE)
    await pool.sheetLayout('s1', { docRef: 's', contentPolicy: 'visible-only', sheetIndex: 0, clock: UTC })
    expect(pool.stats()).toMatchObject({ unitsPrepares: 0 })
  }, 60_000)
})
