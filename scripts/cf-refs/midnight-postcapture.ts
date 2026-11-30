/**
 * cf-midnight Phase 2: the post-capture reading of the one-shot `stage1-clock-across-midnight` capture (8c890f08, the night
 * 2026-11-30 -> 2026-12-01). Side-effect free; run with `bun scripts/cf-refs/midnight-postcapture.ts` (prints JSON).
 *
 * NOTHING HERE REGISTERS ANYTHING. The pre-registered decision (`decideAcrossMidnight`) and the pre-registered screenshot
 * measurement (`screenTokens`, `MIDNIGHT_SCREEN_RENDERINGS`, its tolerances) are not touched and decided `nothing`. This
 * module computes:
 * - the soundness facts from the sidecar (per instant: local dates, the NOW()/TODAY() sentinels, DisplayFormat against each
 *   reading's predictions, decisive and controls);
 * - a POST-CAPTURE screen measurement (a FINDING, a hypothesis for a future capture, never evidence for this one): the same
 *   geometry, chrome check and fill classification as `screenTokens`, with ONE substitution, the marker colour read off
 *   this capture's own frames (`NIGHT_MARKER_RENDERING`), because no pixel of any frame is within the pre-registered
 *   tolerance of either pre-registered marker rendering;
 * - frame-to-frame pixel differences, which need no colour table at all;
 * - the counterfactual: the unmodified `decideAcrossMidnight` fed the post-capture screen tokens.
 */
import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import {
  MIDNIGHT_CELLS, MIDNIGHT_INSTANT1, MIDNIGHT_INSTANT3, MIDNIGHT_READINGS, MIDNIGHT_SENTINELS, MIDNIGHT_WORLDS,
  decideAcrossMidnight, midnightDecisive, midnightPredictions, sameSentinel,
  type MidnightCapture, type MidnightDecision, type MidnightInstantObservation, type MidnightReading, type MidnightToken,
} from './midnight-case'
import { MIDNIGHT_SCREEN_RENDERINGS, screenTokens } from './capture-midnight'
import { decodePngSync, type DecodedPng } from './verify'

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..')
export const NIGHT_SIDECAR = 'tests/fixtures/xlsx-cf/refs/stage1-clock-across-midnight.json'
export const NIGHT_SAVED = 'tests/fixtures/xlsx-cf/stage1-clock-across-midnight.xlsx'
export const NIGHT_FRAMES = ['i1', 'i1-after', 'i2', 'i2-after', 'i3'] as const
export type NightFrame = (typeof NIGHT_FRAMES)[number]
export const nightFramePath = (f: NightFrame): string => `tests/fixtures/xlsx-cf/refs/stage1-clock-across-midnight-${f}.png`
/** The pre-registered tolerances of `screenTokens` (capture-midnight.ts), restated, unchanged. */
const MARKER_TOLERANCE = 6, FILL_TOLERANCE = 12
/**
 * POST-CAPTURE, read off this capture: every marker-like pixel in all five frames is exactly (16,246,159) (2683 px per
 * frame). The pre-registered renderings are (19,247,169) (sRGB) and (42,244,169) (the 2026-11-29 rehearsal display):
 * blue is 10 away from both, red 3 and 26, beyond MARKER_TOLERANCE 6.
 */
export const NIGHT_MARKER_RENDERING = [16, 246, 159] as const

type Rgb = readonly [number, number, number]
const px = (png: DecodedPng, x: number, y: number): Rgb => { const i = (y * png.width + x) * 4; return [png.data[i]!, png.data[i + 1]!, png.data[i + 2]!] }
const near = (a: Rgb, c: Rgb, tol: number) => Math.abs(a[0] - c[0]) <= tol && Math.abs(a[1] - c[1]) <= tol && Math.abs(a[2] - c[2]) <= tol
const maxChannelDistance = (a: Rgb, c: Rgb) => Math.max(Math.abs(a[0] - c[0]), Math.abs(a[1] - c[1]), Math.abs(a[2] - c[2]))

export interface NightGrid { readonly x0: number; readonly y0: number; readonly cw: number; readonly ch: number; readonly markerPixels: number; readonly blobs: readonly [Blob, Blob] }
interface Blob { readonly n: number; readonly x0: number; readonly y0: number; readonly w: number; readonly h: number }

/** The pixels within `tol` of any of `colours`, anywhere in the frame (the AutoRecover bar's shift does not matter). */
export function markerPixelCount(png: DecodedPng, colours: readonly Rgb[], tol = MARKER_TOLERANCE): number {
  let n = 0
  for (let y = 0; y < png.height; y++) for (let x = 0; x < png.width; x++) { const p = px(png, x, y); if (colours.some(c => near(p, c, tol))) n++ }
  return n
}

/**
 * The grid from two marker blobs, as `screenTokens` derives it (A1 split from K12 at the bounding box midpoint, the pitch
 * (K12 - A1) / (10, 11), the same blob size bounds). `{ reason }` names the first check that fails.
 */
export function locateNightGrid(png: DecodedPng, colours: readonly Rgb[]): NightGrid | { reason: string } {
  const pts: Array<[number, number]> = []
  for (let y = 0; y < png.height; y++) for (let x = 0; x < png.width; x++) if (colours.some(c => near(px(png, x, y), c, MARKER_TOLERANCE))) pts.push([x, y])
  if (pts.length === 0) return { reason: 'no marker pixel' }
  let minX = Infinity, maxX = -Infinity, minY = Infinity, maxY = -Infinity
  for (const [x, y] of pts) { minX = Math.min(minX, x); maxX = Math.max(maxX, x); minY = Math.min(minY, y); maxY = Math.max(maxY, y) }
  const midX = (minX + maxX) / 2, midY = (minY + maxY) / 2
  const blob = (keep: (p: [number, number]) => boolean): Blob | undefined => {
    const q = pts.filter(keep)
    if (q.length === 0) return undefined
    let a = Infinity, b = -Infinity, c = Infinity, d = -Infinity
    for (const [x, y] of q) { a = Math.min(a, x); b = Math.max(b, x); c = Math.min(c, y); d = Math.max(d, y) }
    return { n: q.length, x0: a, y0: c, w: b - a + 1, h: d - c + 1 }
  }
  const a = blob(p => p[0] <= midX && p[1] <= midY), k = blob(p => p[0] > midX && p[1] > midY)
  if (!a || !k || a.n + k.n !== pts.length) return { reason: 'marker pixels are not exactly two corner blobs' }
  const cw = (k.x0 - a.x0) / 10, ch = (k.y0 - a.y0) / 11
  if (cw < 8 || ch < 8) return { reason: 'pitch below 8 px' }
  for (const m of [a, k]) {
    if (m.w < 0.9 * cw || m.w > 1.15 * cw || m.h < 0.9 * ch || m.h > 1.15 * ch || m.n < 0.8 * cw * ch || m.n > 1.2 * cw * ch) return { reason: 'a marker blob is not cell-sized' }
  }
  return { x0: a.x0, y0: a.y0, cw, ch, markerPixels: pts.length, blobs: [a, k] }
}

/** `excelChrome` of capture-midnight.ts, restated unchanged (the header row above A1 and the header column left of it). */
export function nightChrome(png: DecodedPng, g: NightGrid): { ok: boolean; mean: Rgb } {
  const samples: number[][] = []
  const at = (x: number, y: number): void => {
    const xi = Math.round(x), yi = Math.round(y)
    if (xi < 0 || yi < 0 || xi >= png.width || yi >= png.height) { samples.push([-1000, -1000, -1000]); return }
    samples.push([...px(png, xi, yi)])
  }
  for (let col = 0; col < 11; col++) for (const f of [0.3, 0.7]) for (const dy of [0.12, 0.25]) at(g.x0 + (col + f) * g.cw, g.y0 - dy * g.ch)
  for (let row = 0; row < 12; row++) for (const dx of [0.04, 0.08]) at(g.x0 - dx * g.cw, g.y0 + (row + 0.5) * g.ch)
  const mean = [0, 1, 2].map(j => samples.reduce((t, s) => t + s[j]!, 0) / samples.length) as unknown as Rgb
  const uniform = !samples.some(s => s.some((v, j) => Math.abs(v - mean[j]!) > 8))
  return { ok: uniform && mean.some(v => Math.abs(v - 255) >= 12), mean }
}

export interface NightCellSample { readonly avg: Rgb; readonly token: MidnightToken | 'unknown'; readonly distance: number }
/** Each designated cell's top band (12-22% of the height, 10-90% of the width), classified against the PRE-REGISTERED fill
 * renderings at the pre-registered FILL_TOLERANCE (no fill colour is substituted); `distance` is the max channel distance to
 * the matched (or nearest) rendering. */
export function sampleNightCells(png: DecodedPng, g: NightGrid): Record<string, NightCellSample> {
  const out: Record<string, NightCellSample> = {}
  const fills = (Object.entries(MIDNIGHT_SCREEN_RENDERINGS) as Array<[string, readonly Rgb[]]>).filter(([t]) => t !== 'marker')
  for (const c of MIDNIGHT_CELLS) {
    const m = /^([A-Z])(\d+)$/.exec(c.ref)!
    const col = m[1]!.charCodeAt(0) - 65, row = Number(m[2]) - 1
    let r = 0, gg = 0, b = 0, n = 0
    for (let y = Math.round(g.y0 + (row + 0.12) * g.ch); y <= Math.round(g.y0 + (row + 0.22) * g.ch); y++) for (let x = Math.round(g.x0 + (col + 0.1) * g.cw); x <= Math.round(g.x0 + (col + 0.9) * g.cw); x++) {
      const p = px(png, x, y); r += p[0]; gg += p[1]; b += p[2]; n++
    }
    const avg: Rgb = [r / n, gg / n, b / n]
    let best: { t: string; d: number } = { t: 'unknown', d: Infinity }
    for (const [t, cs] of fills) for (const cc of cs) { const d = maxChannelDistance(avg, cc); if (d < best.d) best = { t, d } }
    out[c.ref] = { avg: avg.map(v => Math.round(v * 10) / 10) as unknown as Rgb, token: best.d <= FILL_TOLERANCE ? best.t as MidnightToken : 'unknown', distance: Math.round(best.d * 10) / 10 }
  }
  return out
}

export interface FrameDiff { readonly pixels: number; readonly bbox: readonly [number, number, number, number] | null }
/** Pixels whose RGB differ (by more than `minDelta` on some channel) between two frames, optionally inside a region
 * [x0, y0, x1, y1] (inclusive). */
export function frameDiff(a: DecodedPng, b: DecodedPng, region?: readonly [number, number, number, number], minDelta = 0): FrameDiff {
  if (a.width !== b.width || a.height !== b.height) throw new Error('frames differ in size')
  const [x0, y0, x1, y1] = region ?? [0, 0, a.width - 1, a.height - 1]
  let n = 0, bx0 = Infinity, by0 = Infinity, bx1 = -Infinity, by1 = -Infinity
  for (let y = y0; y <= y1; y++) for (let x = x0; x <= x1; x++) {
    const i = (y * a.width + x) * 4
    if (Math.abs(a.data[i]! - b.data[i]!) > minDelta || Math.abs(a.data[i + 1]! - b.data[i + 1]!) > minDelta || Math.abs(a.data[i + 2]! - b.data[i + 2]!) > minDelta) { n++; bx0 = Math.min(bx0, x); by0 = Math.min(by0, y); bx1 = Math.max(bx1, x); by1 = Math.max(by1, y) }
  }
  return { pixels: n, bbox: n ? [bx0, by0, bx1, by1] : null }
}
/** The designated cells whose sampled band differs between two frames. */
export function cellsChanged(a: DecodedPng, b: DecodedPng, g: NightGrid): string[] {
  return MIDNIGHT_CELLS.filter(c => {
    const m = /^([A-Z])(\d+)$/.exec(c.ref)!
    const col = m[1]!.charCodeAt(0) - 65, row = Number(m[2]) - 1
    return frameDiff(a, b, [Math.round(g.x0 + col * g.cw), Math.round(g.y0 + row * g.ch), Math.round(g.x0 + (col + 1) * g.cw) - 1, Math.round(g.y0 + (row + 1) * g.ch) - 1]).pixels > 0
  }).map(c => c.ref)
}

/**
 * The two unrehearsed overlays seen on the night's frames, located by fixed probes read off this capture (POST-CAPTURE):
 * - the AutoRecover message bar ("開啟已復原的活頁簿？", above the formula bar): the mean colour of screen row y=180 over
 *   x 60..1699 (the bar's body, (75,54,7) on every frame; Excel's dark chrome elsewhere);
 * - a floating "Razer" tooltip (another application's) over the sheet near C12..C13: the dark (all channels < 120) pixels
 *   inside x 170..279, y 465..519. `cells` are the grid cells its bounding box overlaps; `touchesSampledBand` whether it
 *   overlaps any designated cell's sampled band or any header-chrome probe.
 */
export function nightOverlays(png: DecodedPng, g: NightGrid): { barRowMean: Rgb; tooltip: { pixels: number; bbox: readonly [number, number, number, number] | null; cells: string[]; touchesSampledBand: boolean } } {
  let r = 0, gg = 0, b = 0
  for (let x = 60; x < 1700; x++) { const p = px(png, x, 180); r += p[0]; gg += p[1]; b += p[2] }
  const barRowMean: Rgb = [Math.round(r / 1640), Math.round(gg / 1640), Math.round(b / 1640)]
  let n = 0, x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity
  for (let y = 465; y < 520; y++) for (let x = 170; x < 280; x++) { const p = px(png, x, y); if (p[0] < 120 && p[1] < 120 && p[2] < 120) { n++; x0 = Math.min(x0, x); x1 = Math.max(x1, x); y0 = Math.min(y0, y); y1 = Math.max(y1, y) } }
  if (n === 0) return { barRowMean, tooltip: { pixels: 0, bbox: null, cells: [], touchesSampledBand: false } }
  const cells: string[] = []
  for (let col = Math.floor((x0 - g.x0) / g.cw); col <= Math.floor((x1 - g.x0) / g.cw); col++) for (let row = Math.floor((y0 - g.y0) / g.ch); row <= Math.floor((y1 - g.y0) / g.ch); row++) cells.push(`${String.fromCharCode(65 + col)}${row + 1}`)
  const overlaps = (ax0: number, ay0: number, ax1: number, ay1: number) => ax0 <= x1 && x0 <= ax1 && ay0 <= y1 && y0 <= ay1
  const bands = MIDNIGHT_CELLS.some(c => {
    const m = /^([A-Z])(\d+)$/.exec(c.ref)!
    const col = m[1]!.charCodeAt(0) - 65, row = Number(m[2]) - 1
    return overlaps(g.x0 + (col + 0.1) * g.cw, g.y0 + (row + 0.12) * g.ch, g.x0 + (col + 0.9) * g.cw, g.y0 + (row + 0.22) * g.ch)
  })
  // The header-chrome probes lie above row 1 (y < y0) and left of column A (x < x0).
  const chrome = overlaps(g.x0, g.y0 - 0.25 * g.ch, g.x0 + 11 * g.cw, g.y0 - 1) || overlaps(g.x0 - 0.08 * g.cw, g.y0, g.x0 - 1, g.y0 + 12 * g.ch)
  return { barRowMean, tooltip: { pixels: n, bbox: [x0, y0, x1, y1], cells, touchesSampledBand: bands || chrome } }
}

/** The designated cells whose SAMPLED BAND (the fill sample of `sampleNightCells`, above the text) differs between two
 * frames by more than `minDelta` on some channel: a fill change, unlike `cellsChanged`, which also counts a cell whose
 * text or gridline repainted. */
export function bandsChanged(a: DecodedPng, b: DecodedPng, g: NightGrid, minDelta = 0): string[] {
  return MIDNIGHT_CELLS.filter(c => {
    const m = /^([A-Z])(\d+)$/.exec(c.ref)!
    const col = m[1]!.charCodeAt(0) - 65, row = Number(m[2]) - 1
    return frameDiff(a, b, [Math.round(g.x0 + (col + 0.1) * g.cw), Math.round(g.y0 + (row + 0.12) * g.ch), Math.round(g.x0 + (col + 0.9) * g.cw), Math.round(g.y0 + (row + 0.22) * g.ch)], minDelta).pixels > 0
  }).map(c => c.ref)
}

/* ------------------------------------------------------------------ */
/* The sidecar facts.                                                  */
/* ------------------------------------------------------------------ */

export type NightSidecar = MidnightCapture & Readonly<{
  savedSha256: string
  appearance: string
  instants: readonly (MidnightInstantObservation & Readonly<{ startedAt: string; endedAt: string }>)[]
  screenshots: Readonly<Record<string, string>>
  decision: MidnightDecision
}>
export interface InstantFacts {
  readonly localDates: readonly [string, string]
  readonly startedAt: string
  readonly nowBefore: string
  readonly nowAfter: string
  readonly todaySentinel: string
  /** Per reading at instant 2's world (and the load-day / post-recalculation worlds): mismatching decisive and control refs. */
  readonly vs: Readonly<Record<MidnightReading | 'load-day' | 'post-recalc', { decisive: string[]; controls: string[] }>>
  readonly unknownTokens: number
}
export function instantFacts(i: NightSidecar['instants'][number]): InstantFacts {
  const decisive = MIDNIGHT_CELLS.filter(midnightDecisive).map(c => c.ref)
  const controls = MIDNIGHT_CELLS.filter(c => !midnightDecisive(c)).map(c => c.ref)
  const against = (pred: Readonly<Record<string, MidnightToken>>) => ({ decisive: decisive.filter(r => i.displayFormat[r] !== pred[r]), controls: controls.filter(r => i.displayFormat[r] !== pred[r]) })
  const vs = Object.fromEntries([
    ...MIDNIGHT_READINGS.map(r => [r, against(midnightPredictions(MIDNIGHT_WORLDS[r]))] as const),
    ['load-day', against(midnightPredictions(MIDNIGHT_INSTANT1))] as const,
    ['post-recalc', against(midnightPredictions(MIDNIGHT_INSTANT3))] as const,
  ]) as InstantFacts['vs']
  return {
    localDates: [i.localDateBefore, i.localDateAfter], startedAt: i.startedAt, nowBefore: i.nowBefore, nowAfter: i.nowAfter,
    todaySentinel: i.cellValues[MIDNIGHT_SENTINELS.today] ?? '', vs,
    unknownTokens: Object.values(i.displayFormat).filter(t => !['red', 'green', 'yellow', 'none'].includes(t)).length,
  }
}

const sha256 = (b: Uint8Array) => createHash('sha256').update(b).digest('hex')

export interface NightReport {
  readonly recorded: MidnightDecision
  /** `decideAcrossMidnight` re-run on the committed sidecar (no `screen`, as recorded). */
  readonly recomputed: MidnightDecision
  /** The sidecar's saved workbook hash against the committed saved workbook, and its night against the manifest's. */
  readonly provenance: { savedSha256: string; savedFileMatches: boolean; manifestAnchorLocalDate: string; screenshotHashesMatch: boolean; frameSize: readonly [number, number] }
  readonly instants: readonly InstantFacts[]
  readonly sentinel: { i1ToI2Moved: boolean; duringI2Moved: boolean; i2ToI3Moved: boolean }
  readonly preRegisteredScreen: Readonly<Record<NightFrame, { measurable: boolean; markerPixels: number }>>
  readonly postCapture: Readonly<Record<NightFrame, {
    markerPixels: number; grid: { x0: number; y0: number; cw: number; ch: number } | { reason: string }; chrome: { ok: boolean; mean: Rgb } | null
    tokens: Record<string, MidnightToken | 'unknown'> | null; maxDistance: number | null
    overlays: ReturnType<typeof nightOverlays> | null
  }>>
  /** Per pair: the whole-frame difference, the designated cells whose rectangle differs at all, whose sampled band differs
   * at all, and whose sampled band differs by more than FILL_TOLERANCE (a fill-token change). */
  readonly diffs: Readonly<Record<string, { frame: FrameDiff; cells: string[]; bands: string[]; fillBands: string[] }>>
  /** Post-capture tokens of each frame against the DisplayFormat of the instant it belongs to and against the load day. */
  readonly screenVs: Readonly<Record<NightFrame, { vsOwnDisplayFormat: string[]; vsLoadDay: string[]; vsPostRecalc: string[] }>>
  /** The unmodified decision fed the post-capture screen tokens (a counterfactual, never a registration). */
  readonly counterfactual: MidnightDecision
}

export function nightReport(root = REPO_ROOT): NightReport {
  const sidecar = JSON.parse(readFileSync(resolve(root, NIGHT_SIDECAR), 'utf8')) as NightSidecar
  const bytes = Object.fromEntries(NIGHT_FRAMES.map(f => [f, readFileSync(resolve(root, nightFramePath(f)))])) as Record<NightFrame, Buffer>
  const pngs = Object.fromEntries(NIGHT_FRAMES.map(f => [f, decodePngSync(bytes[f])!])) as Record<NightFrame, DecodedPng>
  const [i1, i2, i3] = sidecar.instants
  const preRegisteredColours = MIDNIGHT_SCREEN_RENDERINGS.marker
  const preRegisteredScreen = Object.fromEntries(NIGHT_FRAMES.map(f => [f, { measurable: screenTokens(pngs[f]) !== undefined, markerPixels: markerPixelCount(pngs[f], preRegisteredColours) }])) as NightReport['preRegisteredScreen']
  const grids: Partial<Record<NightFrame, NightGrid>> = {}
  const postCapture = Object.fromEntries(NIGHT_FRAMES.map(f => {
    const g = locateNightGrid(pngs[f], [NIGHT_MARKER_RENDERING])
    if ('reason' in g) return [f, { markerPixels: markerPixelCount(pngs[f], [NIGHT_MARKER_RENDERING]), grid: g, chrome: null, tokens: null, maxDistance: null, overlays: null }]
    grids[f] = g
    const chrome = nightChrome(pngs[f], g)
    const samples = sampleNightCells(pngs[f], g)
    return [f, {
      markerPixels: g.markerPixels, grid: { x0: g.x0, y0: g.y0, cw: g.cw, ch: g.ch }, chrome,
      tokens: chrome.ok ? Object.fromEntries(Object.entries(samples).map(([r, s]) => [r, s.token])) : null,
      maxDistance: Math.max(...Object.values(samples).map(s => s.distance)),
      overlays: nightOverlays(pngs[f], g),
    }]
  })) as NightReport['postCapture']
  const g1 = grids.i1!
  const pair = (a: NightFrame, b: NightFrame) => ({ frame: frameDiff(pngs[a], pngs[b]), cells: cellsChanged(pngs[a], pngs[b], g1), bands: bandsChanged(pngs[a], pngs[b], g1), fillBands: bandsChanged(pngs[a], pngs[b], g1, FILL_TOLERANCE) })
  const diffs = {
    'i1 vs i1-after': pair('i1', 'i1-after'),
    'i1 vs i2': pair('i1', 'i2'),
    'i2 vs i2-after': pair('i2', 'i2-after'),
    'i2-after vs i3': pair('i2-after', 'i3'),
    'i2 vs i3': pair('i2', 'i3'),
  }
  const load = midnightPredictions(MIDNIGHT_INSTANT1), post = midnightPredictions(MIDNIGHT_INSTANT3)
  const ownDf: Record<NightFrame, Readonly<Record<string, MidnightToken>>> = { i1: i1!.displayFormat, 'i1-after': i1!.displayFormat, i2: i2!.displayFormat, 'i2-after': i2!.displayFormat, i3: i3!.displayFormat }
  const refs = MIDNIGHT_CELLS.map(c => c.ref)
  const screenVs = Object.fromEntries(NIGHT_FRAMES.map(f => {
    const t = postCapture[f].tokens
    const off = (p: Readonly<Record<string, string>>) => refs.filter(r => t?.[r] !== p[r])
    return [f, { vsOwnDisplayFormat: off(ownDf[f]), vsLoadDay: off(load), vsPostRecalc: off(post) }]
  })) as NightReport['screenVs']
  const asScreen = (f: NightFrame) => (postCapture[f].tokens ?? undefined) as Readonly<Record<string, MidnightToken>> | undefined
  const counterfactual = decideAcrossMidnight({
    anchorLocalDate: sidecar.anchorLocalDate, timeZone: sidecar.timeZone,
    instants: [{ ...i1!, screen: asScreen('i1'), screenAfter: asScreen('i1-after') }, { ...i2!, screen: asScreen('i2'), screenAfter: asScreen('i2-after') }, i3 && { ...i3, screen: asScreen('i3') }],
  })
  return {
    recorded: sidecar.decision,
    recomputed: decideAcrossMidnight({ anchorLocalDate: sidecar.anchorLocalDate, timeZone: sidecar.timeZone, instants: [i1!, i2!, i3] }),
    provenance: {
      savedSha256: sidecar.savedSha256,
      savedFileMatches: sha256(readFileSync(resolve(root, NIGHT_SAVED))) === sidecar.savedSha256,
      manifestAnchorLocalDate: (JSON.parse(readFileSync(resolve(root, 'tests/fixtures/xlsx-cf/manifest.json'), 'utf8')) as { cases: Array<{ id: string; clockRequirement?: { anchorLocalDate: string } }> })
        .cases.find(c => c.id === 'stage1-clock-across-midnight')?.clockRequirement?.anchorLocalDate ?? '',
      screenshotHashesMatch: NIGHT_FRAMES.every(f => sidecar.screenshots[nightFramePath(f)] === sha256(bytes[f])),
      frameSize: [pngs.i1.width, pngs.i1.height],
    },
    instants: sidecar.instants.map(instantFacts),
    sentinel: { i1ToI2Moved: !sameSentinel(i1!.nowAfter, i2!.nowBefore), duringI2Moved: !sameSentinel(i2!.nowBefore, i2!.nowAfter), i2ToI3Moved: !sameSentinel(i2!.nowAfter, i3!.nowBefore) },
    preRegisteredScreen, postCapture, diffs, screenVs, counterfactual,
  }
}

if (import.meta.main) console.log(JSON.stringify(nightReport(), null, 1))
