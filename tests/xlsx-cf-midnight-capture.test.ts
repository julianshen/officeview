// @vitest-environment node
/**
 * cf-midnight Phase 2: the one-shot capture of `stage1-clock-across-midnight` (8c890f08, night 2026-11-30 -> 2026-12-01,
 * Excel 16.115, Asia/Taipei, dark), pinned as recorded. NOTHING IS REGISTERED:
 * - the pre-registered decision, re-run on the committed sidecar, is `nothing` with the recorded reason;
 * - the pre-registered screen measurement finds no marker pixel in any of the five frames (unmeasurable);
 * - `clock:across-midnight` has no production reading; the withhold stays.
 * The DisplayFormat and sentinel facts per instant are pinned as computed. The post-capture screen measurement (marker
 * colour read off this capture, everything else pre-registered) is pinned as a FINDING and as the counterfactual of the
 * unmodified decision: it would still decide `nothing`, at criterion 5 (the instant 2 screen kept the load-day paint).
 */
import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'
import { CF_ACROSS_MIDNIGHT_CAP, CF_ACROSS_MIDNIGHT_PRODUCTION_READINGS } from '../src/xlsx/cf/midnight'
import { MIDNIGHT_CELLS, decideAcrossMidnight, midnightPredictions, MIDNIGHT_INSTANT1 } from '../scripts/cf-refs/midnight-case'
import { MIDNIGHT_SCREEN_RENDERINGS, screenTokens } from '../scripts/cf-refs/capture-midnight'
import { decodePngSync } from '../scripts/cf-refs/verify'
import {
  NIGHT_FRAMES, NIGHT_MARKER_RENDERING, NIGHT_SIDECAR, bandsChanged, locateNightGrid, nightChrome, nightFramePath, nightReport, sampleNightCells, type NightSidecar,
} from '../scripts/cf-refs/midnight-postcapture'

const ROOT = resolve(__dirname, '..')
const sidecar = JSON.parse(readFileSync(resolve(ROOT, NIGHT_SIDECAR), 'utf8')) as NightSidecar
const report = nightReport(ROOT)
const ALL = MIDNIGHT_CELLS.map(c => c.ref)
/** The 12 cells separating frozen from rules-tick, the 14 separating frozen from full-recalc, the 10 rules-tick / full-recalc. */
const FROZEN_VS_TICK = ['B3', 'B4', 'C2', 'C3', 'D4', 'D5', 'E3', 'E4', 'H2', 'H3', 'H4', 'H5']
const FROZEN_VS_FULL = ['B3', 'B4', 'C2', 'C3', 'D4', 'D5', 'E3', 'E4', 'F2', 'F3', 'F4', 'F5', 'G2', 'G3']
const TICK_VS_FULL = ['F2', 'F3', 'F4', 'F5', 'G2', 'G3', 'H2', 'H3', 'H4', 'H5']

describe('the 2026-11-30 capture: the pre-registered decision, as recorded', () => {
  it('decideAcrossMidnight on the committed sidecar decides nothing, with the recorded reason (every instant 1 cell: no screen)', () => {
    const [i1, i2, i3] = sidecar.instants
    const d = decideAcrossMidnight({ anchorLocalDate: sidecar.anchorLocalDate, timeZone: sidecar.timeZone, instants: [i1!, i2!, i3] })
    expect(d).toEqual({ kind: 'nothing', reason: `instant 1 differs from the load-day predictions at ${ALL.join(', ')}` })
    expect(d).toEqual(sidecar.decision)
    expect(sidecar.instants).toHaveLength(3)
    expect(sidecar.instants.map(i => i?.screen)).toEqual([undefined, undefined, undefined])
  })
  it('nothing is registered: clock:across-midnight has no production reading', () => {
    expect(Object.prototype.hasOwnProperty.call(CF_ACROSS_MIDNIGHT_PRODUCTION_READINGS, CF_ACROSS_MIDNIGHT_CAP)).toBe(false)
    expect(Object.keys(CF_ACROSS_MIDNIGHT_PRODUCTION_READINGS)).toEqual([])
  })
  it('the pre-registered screen measurement finds no marker pixel in any frame: all five are unmeasurable', () => {
    for (const f of NIGHT_FRAMES) expect(report.preRegisteredScreen[f], f).toEqual({ measurable: false, markerPixels: 0 })
    expect(MIDNIGHT_SCREEN_RENDERINGS.marker).toEqual([[0x13, 0xf7, 0xa9], [42, 244, 169]])
  })
  it('provenance: the saved workbook, the night and the five frames are the committed ones', () => {
    expect(report.provenance).toEqual({
      savedSha256: '940527f0fa550507cbb82968f98084f3a7a3ba35b0636db01c526f3940872703', savedFileMatches: true,
      manifestAnchorLocalDate: '2026-11-30', screenshotHashesMatch: true, frameSize: [1920, 1080],
    })
    expect(sidecar.anchorLocalDate).toBe('2026-11-30')
    expect(sidecar.appearance).toBe('dark')
  })
})

describe('the 2026-11-30 capture: DisplayFormat and sentinel facts per instant', () => {
  const [f1, f2, f3] = report.instants
  it('local dates: instant 1 on D, instants 2 and 3 on D+1 (start and end)', () => {
    expect(report.instants.map(i => i.localDates)).toEqual([['2026-11-30', '2026-11-30'], ['2026-12-01', '2026-12-01'], ['2026-12-01', '2026-12-01']])
    expect(report.instants.map(i => i.unknownTokens)).toEqual([0, 0, 0])
  })
  it('instant 1 = the load-day predictions (frozen world) at all 34 cells', () => {
    expect(f1!.vs['load-day']).toEqual({ decisive: [], controls: [] })
    expect(f1!.vs.frozen).toEqual({ decisive: [], controls: [] })
  })
  it('instant 2 = rules-tick at all 18 decisive cells and 16 controls; frozen off at 12, full-recalc off at 10', () => {
    expect(f2!.vs['rules-tick']).toEqual({ decisive: [], controls: [] })
    expect(f2!.vs.frozen).toEqual({ decisive: FROZEN_VS_TICK, controls: [] })
    expect(f2!.vs['full-recalc']).toEqual({ decisive: TICK_VS_FULL, controls: [] })
  })
  it('instant 3 (after Calculate Now) = the post-recalculation predictions (full-recalc world) at all 34 cells', () => {
    expect(f3!.vs['post-recalc']).toEqual({ decisive: [], controls: [] })
    expect(f3!.vs['full-recalc']).toEqual({ decisive: [], controls: [] })
    expect(f3!.vs.frozen).toEqual({ decisive: FROZEN_VS_FULL, controls: [] })
  })
  it('the NOW() sentinel did not move from instant 1 through instant 2 (no recalculation), and moved only at instant 3', () => {
    expect([f1, f2, f3].map(i => [i!.nowBefore, i!.nowAfter])).toEqual([
      ['4.635698960231E+4', '4.635698960231E+4'], ['4.635698960231E+4', '4.635698960231E+4'], ['4.63570035566E+4', '4.63570035566E+4'],
    ])
    expect(report.sentinel).toEqual({ i1ToI2Moved: false, duringI2Moved: false, i2ToI3Moved: true })
    // The TODAY() sentinel K3 named D at instants 1 and 2, D+1 only after Calculate Now.
    expect([f1, f2, f3].map(i => i!.todaySentinel)).toEqual(['2026年11月30日 星期一 凌晨12:00:00', '2026年11月30日 星期一 凌晨12:00:00', '2026年12月1日 星期二 凌晨12:00:00'])
  })
})

describe('the 2026-11-30 capture: post-capture screen measurement (FINDING, never a registration)', () => {
  it('the restated geometry, chrome and fill classification equal screenTokens on the 2026-11-29 rehearsal crop (only the marker colour differs below)', () => {
    const png = decodePngSync(new Uint8Array(readFileSync(resolve(__dirname, 'fixtures/xlsx-cf-midnight/rehearsal-2026-11-29-i1-grid.png'))))!
    const g = locateNightGrid(png, MIDNIGHT_SCREEN_RENDERINGS.marker)
    if ('reason' in g) throw new Error(g.reason)
    expect(nightChrome(png, g).ok).toBe(true)
    const restated = Object.fromEntries(Object.entries(sampleNightCells(png, g)).map(([r, s]) => [r, s.token]))
    expect(restated).toEqual(screenTokens(png))
    // The rehearsal's pitch is exactly twice the night's (3840x2160 vs 1920x1080 frames): the same grid at half scale.
    // (Its origin in the crop is (28,36); with the crop offset (40,500) that Phase 1 fix round 6 records, (68,536) = 2 x (34,268).)
    expect([g.x0, g.y0, g.cw, g.ch]).toEqual([28, 36, 2 * (719 / 10), 2 * (197 / 11)])
  })
  it('the night\'s marker renders as exactly (16,246,159), 2683 px per frame; with only that substituted every frame measures', () => {
    expect(NIGHT_MARKER_RENDERING).toEqual([16, 246, 159])
    for (const f of NIGHT_FRAMES) {
      const p = report.postCapture[f]
      expect(p.markerPixels, f).toBe(2683)
      // A1's blob at (34,268), K12's at (753,465): pitch (719/10, 197/11).
      expect(p.grid, f).toEqual({ x0: 34, y0: 268, cw: 719 / 10, ch: 197 / 11 })
      expect(p.chrome, f).toEqual({ ok: true, mean: [22, 22, 22] })
      expect(Object.values(p.tokens!).filter(t => t === 'unknown'), f).toEqual([])
      // The yellow fill samples at (255,232,145): 11 from sRGB FFEB9C, inside the pre-registered 12.
      expect(p.maxDistance, f).toBe(11)
    }
  })
  it('the AutoRecover bar is on every frame; the Razer tooltip sits over C12..C13 on every frame and touches no sampled band or chrome probe', () => {
    for (const f of NIGHT_FRAMES) {
      expect(report.postCapture[f].overlays, f).toEqual({ barRowMean: [75, 54, 7], tooltip: { pixels: 799, bbox: [201, 478, 245, 499], cells: ['C12', 'C13'], touchesSampledBand: false } })
    }
  })
  it('screens: i1 and i1-after = their DisplayFormat (load day); i2 and i2-after keep the load-day paint, off their DisplayFormat at the 12 frozen/rules-tick cells; i3 = its DisplayFormat', () => {
    const load = { vsOwnDisplayFormat: [], vsLoadDay: [], vsPostRecalc: FROZEN_VS_FULL }
    expect(report.screenVs.i1).toEqual(load)
    expect(report.screenVs['i1-after']).toEqual(load)
    expect(report.screenVs.i2).toEqual({ vsOwnDisplayFormat: FROZEN_VS_TICK, vsLoadDay: [], vsPostRecalc: FROZEN_VS_FULL })
    expect(report.screenVs['i2-after']).toEqual(report.screenVs.i2)
    expect(report.screenVs.i3).toEqual({ vsOwnDisplayFormat: [], vsLoadDay: FROZEN_VS_FULL, vsPostRecalc: [] })
    expect(report.postCapture.i2.tokens).toEqual(midnightPredictions(MIDNIGHT_INSTANT1))
  })
  it('frame differences (no colour table): the grid did not change from i1 to i2-after; i2-after = i2 byte for byte; only Calculate Now repainted the cells', () => {
    // i1 -> i1-after and i1 -> i2: the menu bar (the clock) and 2 px at the tooltip's edge, below every designated cell.
    expect(report.diffs['i1 vs i1-after']).toEqual({ frame: { pixels: 3613, bbox: [1, 0, 1919, 503] }, cells: [], bands: [], fillBands: [] })
    expect(report.diffs['i1 vs i2']).toEqual({ frame: { pixels: 8131, bbox: [1, 0, 1919, 503] }, cells: [], bands: [], fillBands: [] })
    expect(report.diffs['i2 vs i2-after']).toEqual({ frame: { pixels: 0, bbox: null }, cells: [], bands: [], fillBands: [] })
    // i2 -> i3: every cell rectangle repainted (text and gridlines included); the fill band changed beyond FILL_TOLERANCE at
    // exactly the 14 load-day / post-recalculation cells; J3 and J5 (green in both) moved by 1 (237 -> 236 green channel).
    expect(report.diffs['i2-after vs i3']).toEqual({ frame: { pixels: 26515, bbox: [105, 272, 822, 462] }, cells: ALL, bands: [...FROZEN_VS_FULL, 'J3', 'J5'], fillBands: FROZEN_VS_FULL })
    const frame = (f: 'i2' | 'i3') => decodePngSync(new Uint8Array(readFileSync(resolve(ROOT, nightFramePath(f)))))!
    const i2 = frame('i2'), i3 = frame('i3')
    const g = locateNightGrid(i2, [NIGHT_MARKER_RENDERING])
    if ('reason' in g) throw new Error(g.reason)
    expect(bandsChanged(i2, i3, g, 1)).toEqual(FROZEN_VS_FULL)
    expect(report.diffs['i2 vs i3']).toEqual(report.diffs['i2-after vs i3'])
    expect(sidecar.screenshots['tests/fixtures/xlsx-cf/refs/stage1-clock-across-midnight-i2.png']).toBe(sidecar.screenshots['tests/fixtures/xlsx-cf/refs/stage1-clock-across-midnight-i2-after.png'])
  })
  it('counterfactual: the unmodified decision fed these screens still decides nothing, at criterion 5 (redraw-dependent)', () => {
    expect(report.counterfactual).toEqual({ kind: 'nothing', reason: `the instant 2 screen differs from its DisplayFormat at ${FROZEN_VS_TICK.join(', ')} (redraw-dependent)` })
    expect(report.recomputed).toEqual(sidecar.decision)
  })
})
