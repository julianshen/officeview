/**
 * PR #78 round 13b owner ruling (reserve per worker): a show job is admitted at request time for a small, bounded
 * request charge (`showRequestBytes`) against the session aggregate; its preparation grant is reserved only when
 * it holds its worker's slot, so server preparation memory is bounded by workers × `SHOW_BUILD_BYTES`.
 */
import { describe, expect, it } from 'bun:test'
import { DEFAULT_CAPS } from '../src/admission'
import { AdmissionRefused, showQueueBound } from '../src/pool'
import { Pool } from '../src/pool'
import { SHOW_BUILD_BYTES, showBuildGrant, showRequestBytes } from '../src/show/grant'
import { flyInDeck } from '../../src/testdata/show-decks'

const job = { contentPolicy: 'full' as const, unitIndex: 0, scale: 1 as const, motion: 'full' as const, mark: { kind: 'off' as const }, strictMarks: false }
const grant = showBuildGrant({ w: 960, h: 720 }, 1)
const until = async (f: () => boolean) => { for (let i = 0; i < 400 && !f(); i++) await new Promise(r => setTimeout(r, 10)) }

describe('show admission: request charge at request time, the grant at slot time', () => {
  it('queued show jobs reserve only their request charge; the running one holds its grant on its worker', async () => {
    const pool = new Pool({ workers: 1, testHooks: true })
    try {
      await pool.open('fly', await flyInDeck(), 'full')
      const a = pool.showPlan('s1', { docRef: 'fly', ...job, hangMs: 1500 }, grant)
      const b = pool.showPlan('s1', { docRef: 'fly', ...job, mark: { kind: 'fixed' } }, grant)
      const c = pool.showPlan('s1', { docRef: 'fly', ...job, motion: 'reduced' }, grant)
      await until(() => pool.stats().prep.reserved > 0)
      const st = pool.stats()
      // Round 13d: the two waiting for the session's show slot hold no general admission.
      expect(st.reserved).toBe(showRequestBytes(grant))
      expect(st.prep).toMatchObject({ reserved: grant, bound: SHOW_BUILD_BYTES })
      await Promise.all([a, b, c])
      expect(pool.stats().prep.reserved).toBe(0)
      expect(pool.stats().reserved).toBe(0)
    } finally { await pool.dispose() }
  }, 60_000)

  it('preparation reserved never passes workers × SHOW_BUILD_BYTES, and each worker holds one grant at a time', async () => {
    const pool = new Pool({ workers: 2 })
    try {
      await pool.open('a', await flyInDeck(), 'full')
      await pool.open('b', await flyInDeck(), 'full')
      await Promise.all(Array.from({ length: 8 }, (_, i) => pool.showPlan(`s${i}`, { docRef: i % 2 ? 'a' : 'b', ...job, scale: (1 + (i % 2)) as 1 | 2, mark: { kind: i < 4 ? 'off' : 'fixed' } }, showBuildGrant({ w: 960, h: 720 }, 1 + (i % 2)))))
      const st = pool.stats()
      expect(st.prep.bound).toBe(2 * SHOW_BUILD_BYTES)
      expect(st.prep.peak).toBeGreaterThan(0)
      expect(st.prep.peak).toBeLessThanOrEqual(st.prep.bound)
      expect(st.prep.peakPerWorker).toBeLessThanOrEqual(SHOW_BUILD_BYTES)
      expect(st.prep.reserved).toBe(0)
    } finally { await pool.dispose() }
  }, 120_000)

  it("a holding-style flood (40 plan requests, one session, scale-2 16:9 grants) queues within the session aggregate: none refused", async () => {
    // A session aggregate under the grant: the default (128 MiB since 0.16.0) is over this 118 MiB one.
    const caps = { ...DEFAULT_CAPS, sessionTransientBytes: 96 * 1024 * 1024 }
    const pool = new Pool({ workers: 1, testHooks: true, caps })
    try {
      await pool.open('fly', await flyInDeck(), 'full')
      const big = showBuildGrant({ w: 1280, h: 720 }, 2)
      // More than the whole session aggregate: as a request charge it would be refused too-large.
      expect(big).toBeGreaterThan(caps.sessionTransientBytes)
      const all = Array.from({ length: 40 }, (_, i) => pool.showPlan('s1', { docRef: 'fly', ...job, unitIndex: 0, strictMarks: i % 2 === 1, mark: { kind: 'viewer' as const, text: `v${i}` }, ...(i === 0 ? { hangMs: 500 } : {}) }, big).then(() => 'ok', (e: Error) => e.constructor.name))
      const out = await Promise.all(all)
      expect(out.filter(x => x !== 'ok')).toEqual([])
      expect(pool.admission.peakSessionReserved).toBeLessThanOrEqual(caps.sessionTransientBytes)
      expect(pool.admission.peakSessionQueued).toBeLessThanOrEqual(DEFAULT_CAPS.perSessionQueue)
    } finally { await pool.dispose() }
  }, 120_000)

  it('one session, two documents on two workers: one show job runs at a time, so the session holds one grant at most', async () => {
    const pool = new Pool({ workers: 2, testHooks: true })
    try {
      await pool.open('a', await flyInDeck(), 'full')
      await pool.open('b', await flyInDeck(), 'full')
      expect(pool.stats().affinity).toEqual({ a: 0, b: 1 })
      const t0 = performance.now()
      await Promise.all([
        pool.showPlan('s1', { docRef: 'a', ...job, hangMs: 800 }, grant),
        pool.showPlan('s1', { docRef: 'b', ...job, hangMs: 800 }, grant),
      ])
      const st = pool.stats()
      expect(st.prep.peakPerSession).toBe(grant)
      expect(st.prep.peak).toBe(grant)
      expect(performance.now() - t0).toBeGreaterThan(1600)
      expect(st.prep.reserved).toBe(0)
    } finally { await pool.dispose() }
  }, 60_000)

  it('two sessions still prepare in parallel on different workers', async () => {
    const pool = new Pool({ workers: 2, testHooks: true })
    try {
      await pool.open('a', await flyInDeck(), 'full')
      await pool.open('b', await flyInDeck(), 'full')
      // Warm each worker's first plan (its cold cost: ~0.7–1.1 s measured locally; ~1.85 s implied by the 3351 ms of a
      // failing ubuntu-latest run, with both jobs still in parallel) one at a time, outside
      // the timed window, so the window holds the two 1500 ms holds alone: ~1.5 s in parallel, ≥ 3 s in series.
      // One at a time, so the peak below is reached only by the timed pair.
      await pool.showPlan('w1', { docRef: 'a', ...job }, grant)
      await pool.showPlan('w2', { docRef: 'b', ...job }, grant)
      expect(pool.stats().prep.peak).toBe(grant)
      const t0 = performance.now()
      await Promise.all([
        pool.showPlan('s1', { docRef: 'a', ...job, hangMs: 1500 }, grant),
        pool.showPlan('s2', { docRef: 'b', ...job, hangMs: 1500 }, grant),
      ])
      expect(performance.now() - t0).toBeLessThan(2900)
      expect(pool.stats().prep).toMatchObject({ peak: 2 * grant, peakPerSession: grant, reserved: 0 })
    } finally { await pool.dispose() }
  }, 60_000)

  it("a job waiting for its session's running show job is cancelled cleanly when its socket closes", async () => {
    const pool = new Pool({ workers: 2, testHooks: true })
    try {
      await pool.open('a', await flyInDeck(), 'full')
      await pool.open('b', await flyInDeck(), 'full')
      const first = pool.showPlan('s1', { docRef: 'a', ...job, hangMs: 800 }, grant)
      await until(() => pool.stats().prep.reserved > 0)
      const ac = new AbortController()
      const waiting = pool.showPlan('s1', { docRef: 'b', ...job }, grant, ac.signal).then(() => 'built', (e: Error) => e.name)
      await new Promise(r => setTimeout(r, 100))
      // It waits for the session's running job, holding no worker slot and no grant.
      expect(pool.stats().prep.reserved).toBe(grant)
      expect(pool.stats().workers[1]!.busy).toBe(false)
      // Round 13d: and no general admission either (only the running job's request charge is reserved).
      expect(pool.stats().reserved).toBe(showRequestBytes(grant))
      ac.abort()
      expect(await waiting).toBe('ShowCancelled')
      await first
      expect(pool.stats()).toMatchObject({ reserved: 0, running: 0, queued: 0, prep: { reserved: 0 } })
      // The session's slot is free again.
      expect('refused' in await pool.showPlan('s1', { docRef: 'b', ...job }, grant)).toBe(false)
    } finally { await pool.dispose() }
  }, 60_000)

  it("round 13d: show jobs waiting for the session's show slot hold no running place, so the session's unit renders still run", async () => {
    const pool = new Pool({ workers: 2, testHooks: true })
    try {
      await pool.open('a', await flyInDeck(), 'full')
      await pool.open('b', await flyInDeck(), 'full')
      const ac = new AbortController()
      const first = pool.showPlan('s1', { docRef: 'a', ...job, hangMs: 1500 }, grant)
      await until(() => pool.stats().prep.reserved > 0)
      // Seven more fill what used to be the session's 8 running places.
      const waiting = Array.from({ length: 7 }, (_, i) => pool.showPlan('s1', { docRef: 'a', ...job, mark: { kind: 'viewer', text: `w${i}` } }, grant, ac.signal).catch(() => 'cancelled'))
      await new Promise(r => setTimeout(r, 50))
      let showDone = false
      void first.then(() => { showDone = true })
      const unit = await pool.render('s1', { docRef: 'b', contentPolicy: 'full', unitIndex: 0, scale: 1, projection: 'final-raster', mark: { kind: 'off' } }, 1024)
      expect(unit.kind).toBe('raster')
      expect(showDone).toBe(false)
      ac.abort()
      await Promise.all([first, ...waiting])
      expect(pool.stats()).toMatchObject({ reserved: 0, running: 0, queued: 0, prep: { reserved: 0 } })
    } finally { await pool.dispose() }
  }, 60_000)

  it("round 13d: the session's show queue is bounded (8 running places + 32 queued, less the running job); past it a request is refused session-queue, and cancelling the queue releases it", async () => {
    const pool = new Pool({ workers: 1, testHooks: true })
    try {
      await pool.open('a', await flyInDeck(), 'full')
      const ac = new AbortController()
      const first = pool.showPlan('s1', { docRef: 'a', ...job, hangMs: 1500 }, grant)
      await until(() => pool.stats().prep.reserved > 0)
      const queued = Array.from({ length: showQueueBound(DEFAULT_CAPS) }, (_, i) => pool.showPlan('s1', { docRef: 'a', ...job, mark: { kind: 'viewer', text: `q${i}` } }, grant, ac.signal).then(() => 'built', (e: Error) => e.name))
      const over = await pool.showPlan('s1', { docRef: 'a', ...job, mark: { kind: 'viewer', text: 'over' } }, grant).then(() => 'built', (e: unknown) => e instanceof AdmissionRefused ? e.reason : String(e))
      expect(over).toBe('session-queue')
      // Another session is not affected.
      const other = pool.showPlan('s2', { docRef: 'a', ...job, mark: { kind: 'viewer', text: 'other' } }, grant)
      ac.abort()
      expect(new Set(await Promise.all(queued))).toEqual(new Set(['ShowCancelled']))
      await Promise.all([first, other])
      expect(pool.stats()).toMatchObject({ reserved: 0, running: 0, queued: 0, prep: { reserved: 0 } })
    } finally { await pool.dispose() }
  }, 60_000)
})
