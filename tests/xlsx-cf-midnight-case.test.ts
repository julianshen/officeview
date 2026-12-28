// @vitest-environment node
/**
 * The across-midnight follow-up (brief cf-midnight, Phase 1 tasks 4-7): `stage1-clock-across-midnight`, pre-registered and
 * registrable, its capture and its decision, before any capture. Checked here:
 * - the layout: every pair of readings separated by >= 3 decisive cells at instant 2, controls equal in every world,
 *   instant 3 the post-recalculation world, markers and literal serials following the night the case is built for;
 * - production against the model (the rehearsal): the generated workbook loaded at 23:55 on D and prepared at 00:05 on
 *   D+1 under each injected reading paints that reading's predictions (full-recalc: its TODAY() cells withheld, the
 *   pre-committed narrowing), unregistered it withholds the clock and TODAY() cells and paints the clock-free column, and
 *   on the load day every world paints instant 1's predictions;
 * - the decision: each planted reading selects exactly itself; a no-match plant, a redraw-dependent screen, a recalculating
 *   readout, a wrong night or an unsound instant 3 register nothing;
 * - the capture run (dry, injected clock, Excel, ioreg and screenshots): the order of its steps, its refusals and aborts.
 */
import { heard } from './helpers/cf-words'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { deflateSync } from 'node:zlib'
import { resolve } from 'node:path'
import { OfficePackage } from '../src/core/zip'
import { parseXlsx } from '../src/xlsx/parse'
import { prepareCfTextScope } from '../src/xlsx/cf/text'
import { cfDocumentEvaluationOf } from '../src/xlsx/cf/formula'
import { CF_ACROSS_MIDNIGHT_CAP, injectCfAcrossMidnightReadings } from '../src/xlsx/cf/midnight'
import { withInjectedCfEvidence } from '../src/xlsx/cf/evidence'
import { generateCaseArchive } from '../scripts/cf-refs/generate'
import { CF_CASES } from '../scripts/cf-refs/cases'
import {
  MIDNIGHT_CASE_ID, MIDNIGHT_CELLS, MIDNIGHT_INSTANT1, MIDNIGHT_INSTANT3, MIDNIGHT_MARKER, MIDNIGHT_READINGS, MIDNIGHT_RULES, MIDNIGHT_SENTINELS, MIDNIGHT_TOKEN_FILL, MIDNIGHT_WORLDS,
  decideAcrossMidnight, midnightDecisive, midnightMarkers, midnightPredictions, midnightSeparating, midnightSerial,
  type MidnightCapture, type MidnightReading, type MidnightToken, type MidnightWorld,
} from '../scripts/cf-refs/midnight-case'
import { MidnightAbort, MIDNIGHT_NOT_FRONT, MIDNIGHT_NOT_OPEN, midnightListingScript, midnightLocateScript, parseWorkbookListing, realMidnightDeps, runMidnightPreflight, type MidnightWorkbookEntry, midnightFrontCheckScript, midnightReadoutScript, midnightSchedule, midnightSetupScript, runMidnightCapture, screenTokens, type MidnightCaptureDeps } from '../scripts/cf-refs/capture-midnight'
import { decodePngSync } from '../scripts/cf-refs/verify'

const ZONE = 'Asia/Taipei'
const previousTz = process.env.TZ
beforeAll(() => { process.env.TZ = ZONE })
afterAll(() => { if (previousTz === undefined) delete process.env.TZ; else process.env.TZ = previousTz })
const NIGHT = '2026-12-03'
const template = CF_CASES.find(c => c.id === MIDNIGHT_CASE_ID)!
const caseFor = (iso: string) => ({ ...template, clockRequirement: { ...template.clockRequirement!, anchorLocalDate: iso, anchorSerial: midnightSerial(iso), staleSavedTodaySerial: midnightSerial(iso) - 5 }, markers: midnightMarkers(iso) })

describe('the layout (midnight-case.ts)', () => {
  it('is the last Stage 1 case, registrable, owning clock:across-midnight, well under 300 cells', () => {
    const stage1 = CF_CASES.filter(c => c.stage === 1)
    expect(stage1.at(-1)!.id).toBe(MIDNIGHT_CASE_ID)
    expect(template.acrossMidnight?.capabilityId).toBe(CF_ACROSS_MIDNIGHT_CAP)
    expect(template.question).toContain('registrable')
    expect(template.markers.every(m => m.capabilityId.startsWith(`${CF_ACROSS_MIDNIGHT_CAP}:`))).toBe(true)
    expect(new Set(template.markers.map(m => m.capabilityId)).size).toBe(MIDNIGHT_RULES.length)
    expect(MIDNIGHT_CELLS.length * 2 + 4).toBeLessThan(300)
  })
  it('separates every pair of readings at instant 2 at >= 3 decisive cells', () => {
    const pairs = [['frozen', 'rules-tick'], ['frozen', 'full-recalc'], ['rules-tick', 'full-recalc']] as const
    expect(Object.fromEntries(pairs.map(([a, b]) => [`${a}/${b}`, midnightSeparating(a, b)]))).toEqual({
      'frozen/rules-tick': ['B3', 'B4', 'C2', 'C3', 'D4', 'D5', 'E3', 'E4', 'H2', 'H3', 'H4', 'H5'],
      'frozen/full-recalc': ['B3', 'B4', 'C2', 'C3', 'D4', 'D5', 'E3', 'E4', 'F2', 'F3', 'F4', 'F5', 'G2', 'G3'],
      'rules-tick/full-recalc': ['F2', 'F3', 'F4', 'F5', 'G2', 'G3', 'H2', 'H3', 'H4', 'H5'],
    })
    for (const [a, b] of pairs) expect(midnightSeparating(a, b).length).toBeGreaterThanOrEqual(3)
    expect(MIDNIGHT_CELLS.filter(midnightDecisive).length).toBe(18)
  })
  it('predicts every cell under every world (the recipe table)', () => {
    const row = (w: MidnightWorld) => MIDNIGHT_CELLS.map(c => `${c.ref}:${midnightPredictions(w)[c.ref]}`).filter(s => !s.endsWith(':none')).join(' ')
    expect(row(MIDNIGHT_INSTANT1)).toBe('B3:red C2:green D4:yellow E3:red F2:green F4:yellow G3:red H2:red H4:yellow J3:green J5:green')
    expect(row(MIDNIGHT_WORLDS.frozen)).toBe(row(MIDNIGHT_INSTANT1))
    expect(row(MIDNIGHT_WORLDS['rules-tick'])).toBe('B4:red C3:green D5:yellow E4:red F2:green F4:yellow G3:red H3:green H5:green J3:green J5:green')
    expect(row(MIDNIGHT_WORLDS['full-recalc'])).toBe('B4:red C3:green D5:yellow E4:red F3:green F5:yellow G2:red H2:red H4:yellow J3:green J5:green')
    expect(row(MIDNIGHT_INSTANT3)).toBe(row(MIDNIGHT_WORLDS['full-recalc']))
  })
  it('controls (far dates under a clock rule, the clock-free column, the never-matching dates) are the same in every world and instant', () => {
    const controls = MIDNIGHT_CELLS.filter(c => !midnightDecisive(c))
    expect(controls.map(c => c.ref)).toEqual(['B2', 'B5', 'C4', 'C5', 'D2', 'D3', 'E2', 'E5', 'I2', 'I3', 'I4', 'I5', 'J2', 'J3', 'J4', 'J5'])
    for (const c of controls) {
      const t = new Set([MIDNIGHT_INSTANT1, MIDNIGHT_INSTANT3, ...MIDNIGHT_READINGS.map(r => MIDNIGHT_WORLDS[r])].map(w => midnightPredictions(w)[c.ref]))
      expect(t.size, c.ref).toBe(1)
    }
  })
  it('the generated workbook follows the night it is built for: literal dates, cellIs serials and markers', async () => {
    for (const iso of [NIGHT, '2027-01-31']) {
      const doc = await parseXlsx(await OfficePackage.load(await generateCaseArchive(MIDNIGHT_CASE_ID, iso)), { evaluation: { now: () => Date.parse(`${iso}T23:50:00+08:00`) } })
      const sheet = doc.sheets[0]!
      const D = midnightSerial(iso)
      const value = (ref: string) => sheet.rows.flatMap(r => r.cells).find(c => c.ref === ref)?.value
      expect([value('B2'), value('B3'), value('B4'), value('B5')]).toEqual([D - 1, D, D + 1, D + 2])
      expect([value('F2'), value('F4'), value('F5')]).toEqual([D, D + 1, D - 1])
      expect(sheet.conditionalFormatting!.rules.length).toBe(MIDNIGHT_RULES.length)
      const f3 = midnightMarkers(iso).find(m => m.sqref === 'F3')!
      expect(f3.formulas).toEqual([String(D + 1)])
      const fill = sheet.rows.flatMap(r => r.cells).filter(c => MIDNIGHT_MARKER.refs.includes(c.ref as 'A1')).map(c => c.style?.fillColor?.replace('#', '').toUpperCase())
      expect(fill).toEqual(['13F7A9', '13F7A9'].map(h => expect.stringContaining(h)))
    }
  })
})

/* ------------------------------------------------------------------ */
/* Production against the model.                                       */
/* ------------------------------------------------------------------ */

const at = (iso: string, hhmm: string) => Date.parse(`${iso}T${hhmm}:00+08:00`)
const next = (iso: string) => new Date(Date.UTC(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10)) + 1)).toISOString().slice(0, 10)
const TOKEN_OF: Record<string, MidnightToken> = Object.fromEntries(Object.entries(MIDNIGHT_TOKEN_FILL).map(([t, f]) => [f, t as MidnightToken]))
/** Production's text scope at `instant` (the resident route of copy, find and accessibility): a token per ref, or `withheld`. */
async function production(iso: string, instant: number): Promise<Record<string, MidnightToken | 'withheld'>> {
  const doc = await parseXlsx(await OfficePackage.load(await generateCaseArchive(MIDNIGHT_CASE_ID, iso)), { evaluation: { now: () => at(iso, '23:50') } })
  const sheet = doc.sheets[0]!
  const scope = await prepareCfTextScope(sheet, { rects: [{ r0: 0, r1: 11, c0: 0, c1: 10 }], signal: new AbortController().signal, budget: { reserve() {}, release() {} }, documentSheets: doc.sheets, evaluation: cfDocumentEvaluationOf(doc), now: () => instant } as never)
  try {
    return Object.fromEntries(MIDNIGHT_CELLS.map(c => {
      const m = /^([A-Z])(\d+)$/.exec(c.ref)!, row = Number(m[2]) - 1, col = m[1]!.charCodeAt(0) - 65
      if (heard(scope!.describe(row, col))?.key === 'cf-unavailable') return [c.ref, 'withheld']
      const fill = scope!.effectiveStyle(row, col, undefined)?.fillColor?.replace('#', '').toUpperCase()
      return [c.ref, fill ? TOKEN_OF[fill.length === 6 ? `FF${fill}` : fill] ?? 'none' : 'none']
    }))
  } finally { scope?.dispose() }
}
async function withWorld<T>(world: 'withhold' | MidnightReading, fn: () => Promise<T>): Promise<T> {
  if (world === 'withhold') return fn()
  injectCfAcrossMidnightReadings({ [CF_ACROSS_MIDNIGHT_CAP]: world })
  try { return await withInjectedCfEvidence([CF_ACROSS_MIDNIGHT_CAP], fn) } finally { injectCfAcrossMidnightReadings(null) }
}
const TODAY_CELLS = MIDNIGHT_CELLS.filter(c => 'today' in c.value).map(c => c.ref)
const CLOCK_RULE_CELLS = MIDNIGHT_CELLS.filter(c => { const r = MIDNIGHT_RULES[c.rule]!.rule; return r.kind !== 'cellIs' }).map(c => c.ref)

describe('production against the model (the rehearsal)', () => {
  for (const world of ['withhold', ...MIDNIGHT_READINGS] as const) {
    it(`${world}: the load day paints instant 1; 00:05 on D+1 paints the world (narrowed where pre-committed)`, async () => {
      await withWorld(world, async () => {
        const load = await production(NIGHT, at(NIGHT, '23:55'))
        expect(load).toEqual(midnightPredictions(MIDNIGHT_INSTANT1))
        const after = await production(NIGHT, at(next(NIGHT), '00:05'))
        const expected: Record<string, MidnightToken | 'withheld'> = world === 'withhold'
          ? Object.fromEntries(MIDNIGHT_CELLS.map(c => [c.ref, CLOCK_RULE_CELLS.includes(c.ref) || TODAY_CELLS.includes(c.ref) ? 'withheld' : midnightPredictions(MIDNIGHT_INSTANT1)[c.ref]!]))
          : world === 'full-recalc'
            // No route recalculates a cell after load: its TODAY() cells stay withheld (the pre-committed narrowing).
            ? Object.fromEntries(MIDNIGHT_CELLS.map(c => [c.ref, TODAY_CELLS.includes(c.ref) ? 'withheld' : midnightPredictions(MIDNIGHT_WORLDS['full-recalc'])[c.ref]!]))
            : { ...midnightPredictions(MIDNIGHT_WORLDS[world]) }
        expect(after).toEqual(expected)
      })
    })
  }
})

/* ------------------------------------------------------------------ */
/* The decision.                                                        */
/* ------------------------------------------------------------------ */

type Mutable<T> = { -readonly [K in keyof T]: T[K] }
function plant(world: MidnightWorld, edit: (c: Mutable<NonNullable<MidnightCapture['instants'][number]>>) => void = () => {}): MidnightCapture {
  const obs = (w: MidnightWorld, date: string, now: string) => ({ localDateBefore: date, localDateAfter: date, displayFormat: midnightPredictions(w), screen: midnightPredictions(w), nowBefore: now, nowAfter: now, cellValues: {} })
  const recalc = world.cellDay === 1
  const i2 = obs(world, next(NIGHT), recalc ? '46359.0003' : '46358.99')
  edit(i2)
  return { anchorLocalDate: NIGHT, timeZone: ZONE, instants: [obs(MIDNIGHT_INSTANT1, NIGHT, '46358.99'), i2, obs(MIDNIGHT_INSTANT3, next(NIGHT), '46359.0042')] }
}
describe('the decision (decideAcrossMidnight)', () => {
  for (const r of MIDNIGHT_READINGS) it(`a planted ${r} registers ${r} and only it`, () => {
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS[r]))).toMatchObject({ kind: 'register', reading: r })
  })
  it('a no-match plant (one decisive cell of each reading off) registers nothing: the withhold stays', () => {
    const d = decideAcrossMidnight(plant(MIDNIGHT_WORLDS['rules-tick'], i2 => { i2.displayFormat = { ...i2.displayFormat, B4: 'none' }; i2.screen = i2.displayFormat }))
    expect(d).toMatchObject({ kind: 'nothing' })
  })
  it('a screen that disagrees with its DisplayFormat (redraw-dependent) registers nothing', () => {
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS['rules-tick'], i2 => { i2.screen = midnightPredictions(MIDNIGHT_WORLDS.frozen) }))).toMatchObject({ kind: 'nothing', reason: expect.stringContaining('redraw') })
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS.frozen, i2 => { delete (i2 as { screen?: unknown }).screen }))).toMatchObject({ kind: 'nothing', reason: expect.stringContaining('unmeasurable') })
  })
  it('a readout that recalculated, a full-recalc with no recalculation, or a frozen after one register nothing', () => {
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS.frozen, i2 => { i2.nowAfter = '46359.0001' }))).toMatchObject({ kind: 'nothing' })
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS['full-recalc'], i2 => { i2.nowBefore = '46358.99'; i2.nowAfter = '46358.99' }))).toMatchObject({ kind: 'nothing' })
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS.frozen, i2 => { i2.nowBefore = '46359.0001'; i2.nowAfter = '46359.0001' }))).toMatchObject({ kind: 'nothing' })
  })
  it('the wrong night, a control off, or an unsound instant 3 register nothing', () => {
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS.frozen, i2 => { i2.localDateAfter = NIGHT }))).toMatchObject({ kind: 'nothing' })
    expect(decideAcrossMidnight(plant(MIDNIGHT_WORLDS.frozen, i2 => { i2.displayFormat = { ...i2.displayFormat, J3: 'none' }; i2.screen = i2.displayFormat }))).toMatchObject({ kind: 'nothing' })
    const unsound = plant(MIDNIGHT_WORLDS.frozen)
    const bad: MidnightCapture = { ...unsound, instants: [unsound.instants[0], unsound.instants[1], { ...unsound.instants[2]!, displayFormat: midnightPredictions(MIDNIGHT_INSTANT1) }] }
    expect(decideAcrossMidnight(bad)).toMatchObject({ kind: 'nothing', reason: expect.stringContaining('instant 3') })
    const noI3: MidnightCapture = { ...unsound, instants: [unsound.instants[0], unsound.instants[1], undefined] }
    expect(decideAcrossMidnight(noI3)).toMatchObject({ kind: 'register', reading: 'frozen' })
  })
})

/* ------------------------------------------------------------------ */
/* The capture run, dry (injected clock, Excel, ioreg, screenshots).    */
/* ------------------------------------------------------------------ */

/** A PNG of a 1100x600 'screen' with the A1:K12 grid at (100, 60), cells 80x40, the markers and each cell's token fill. */
function screenPng(tokens: Readonly<Record<string, MidnightToken>>, markers = true, chrome = true): Uint8Array {
  const W = 1100, H = 600, x0 = 100, y0 = 60, cw = 80, ch = 40
  const rgb = Buffer.alloc(W * H * 3, 0xff)
  const paint = (col: number, row: number, hex: string) => {
    const [r, g, b] = [0, 1, 2].map(i => parseInt(hex.slice(2 + 2 * i, 4 + 2 * i), 16))
    for (let y = y0 + row * ch + 1; y < y0 + (row + 1) * ch; y++) for (let x = x0 + col * cw + 1; x < x0 + (col + 1) * cw; x++) { const i = (y * W + x) * 3; rgb[i] = r!; rgb[i + 1] = g!; rgb[i + 2] = b! }
  }
  // Excel's chrome (fix round 7): the column-header row above row 1 and the row-header column left of A, in one colour.
  if (chrome) {
    for (let y = y0 - 30; y < y0; y++) for (let x = x0 - 40; x < x0 + 11 * cw; x++) { const i = (y * W + x) * 3; rgb[i] = 22; rgb[i + 1] = 22; rgb[i + 2] = 22 }
    for (let y = y0; y < y0 + 12 * ch; y++) for (let x = x0 - 40; x < x0; x++) { const i = (y * W + x) * 3; rgb[i] = 22; rgb[i + 1] = 22; rgb[i + 2] = 22 }
  }
  if (markers) { paint(0, 0, MIDNIGHT_MARKER.fillRgb); paint(10, 11, MIDNIGHT_MARKER.fillRgb) }
  for (const [ref, t] of Object.entries(tokens)) if (t !== 'none') { const m = /^([A-Z])(\d+)$/.exec(ref)!; paint(m[1]!.charCodeAt(0) - 65, Number(m[2]) - 1, MIDNIGHT_TOKEN_FILL[t]) }
  // The marker cells span the grid's corners exactly: extend the first marker to the cell's top-left edge pixel.
  for (let x = x0; x < x0 + cw; x++) { const i = (y0 * W + x) * 3; rgb.set([0x13, 0xf7, 0xa9], i) }
  for (let y = y0; y < y0 + ch; y++) { const i = (y * W + x0) * 3; rgb.set([0x13, 0xf7, 0xa9], i) }
  const raw = Buffer.alloc((W * 3 + 1) * H)
  for (let y = 0; y < H; y++) { raw[y * (W * 3 + 1)] = 0; rgb.copy(raw, y * (W * 3 + 1) + 1, y * W * 3, (y + 1) * W * 3) }
  const crc = (buf: Buffer) => { let c = ~0; for (const b of buf) { c ^= b; for (let k = 0; k < 8; k++) c = (c >>> 1) ^ (0xedb88320 & -(c & 1)) } return ~c >>> 0 }
  const chunk = (type: string, data: Buffer) => { const len = Buffer.alloc(4); len.writeUInt32BE(data.length); const td = Buffer.concat([Buffer.from(type), data]); const c = Buffer.alloc(4); c.writeUInt32BE(crc(td)); return Buffer.concat([len, td, c]) }
  const ihdr = Buffer.alloc(13); ihdr.writeUInt32BE(W, 0); ihdr.writeUInt32BE(H, 4); ihdr[8] = 8; ihdr[9] = 2
  return new Uint8Array(Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', ihdr), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))]))
}
/** A colour as Excel's DisplayFormat returns it once the delimiters are "," (the 2026-11-29 rehearsal: `255,199,206`). */
const RGB8 = (argb: string) => [0, 1, 2].map(i => parseInt(argb.slice(2 + 2 * i, 4 + 2 * i), 16)).join(',')
/** An Excel stand-in: answers the readout from the world of the current instant (`world()`), recording every script. */
function fakeRun(options: { world: (now: number) => MidnightWorld; idle?: (now: number) => number; startAt?: number; overshootInstant2?: number; markers?: boolean; preexisting?: readonly string[]; appear?: Readonly<{ at: number; path: string }>; extra?: readonly MidnightWorkbookEntry[]; frontApp?: (now: number) => string; window?: (now: number) => string; dark?: (now: number) => string }) {
  const D = midnightSerial(NIGHT)
  let clock = options.startAt ?? at(NIGHT, '22:00')
  const scripts: Array<{ at: number; lines: string[] }> = [], shots: Array<{ at: number; path: string }> = [], files = new Map<string, Uint8Array>(), log: string[] = []
  let opened = 0, closed = 0, recalculated = false
  const closedPaths: string[] = [], openPaths: string[] = [...(options.preexisting ?? [])], systemEventCalls: Array<{ at: number; what: string }> = []
  const deps: MidnightCaptureDeps = {
    now: () => clock,
    sleepUntil: async t => { if (t > clock) clock = t + (t === midnightSchedule(NIGHT, ZONE).instant2 ? options.overshootInstant2 ?? 0 : 0) },
    ambientZone: () => ZONE,
    idleSeconds: () => options.idle?.(clock) ?? 3600,
    displayLocked: () => false,
    excel: lines => {
      scripts.push({ at: clock, lines }); clock += 2_000
      if (lines.includes('calculate')) recalculated = true
      if (lines.includes('return "front"')) return 'front'
      if (lines.includes('return "found"')) { if (openPaths.length === 0) throw new Error('execution error: the target workbook is not open (-2700)'); return 'found' }
      if (!lines.some(l => l.includes('display format'))) return 'ok'
      const w = recalculated ? MIDNIGHT_INSTANT3 : options.world(clock)
      const now = recalculated || w.cellDay === 1 ? String(D + 1.0001) : String(D + 0.99)
      const p = midnightPredictions(w)
      return [`nowBefore:::${now}:::`, ...MIDNIGHT_CELLS.map(c => `${c.ref}:::v:::${p[c.ref] === 'none' ? '255,255,255' : RGB8(MIDNIGHT_TOKEN_FILL[p[c.ref] as 'red'])}`), `${MIDNIGHT_SENTINELS.today}:::${D}:::`, `nowAfter:::${now}:::`].join('|||')
    },
    systemEvents: lines => {
      const body = lines.join('\n')
      const what = body.includes('bundle identifier') ? 'app' : body.includes('dark mode') ? 'dark' : 'window'
      systemEventCalls.push({ at: clock, what })
      return what === 'app' ? options.frontApp?.(clock) ?? 'com.microsoft.Excel' : what === 'dark' ? options.dark?.(clock) ?? 'true' : options.window?.(clock) ?? 'AXStandardWindow:::0'
    },
    listWorkbooks: () => [...(options.extra ?? []), ...[...openPaths, ...(options.appear && clock >= options.appear.at ? [options.appear.path] : [])].map(path => ({ name: path.split('/').pop()!, path }))],
    openWorkbook: (path, beforeEach) => { beforeEach('the open'); opened++; openPaths.push(path); clock += 5_000; beforeEach('a poll of Excel while it opens the workbook'); clock += 5_000; return `${MIDNIGHT_CASE_ID}.xlsx` },
    closeWorkbook: path => { closed++; closedPaths.push(path) },
    screenshot: path => { shots.push({ at: clock, path }); clock += 1_000; files.set(path, screenPng(midnightPredictions(recalculated ? MIDNIGHT_INSTANT3 : options.world(clock)), options.markers ?? true)) },
    readFile: path => files.get(path) ?? new Uint8Array(Buffer.from('saved-workbook')),
    writeFile: () => {},
    keepAwake: () => () => { log.push('released') },
    log: m => { log.push(m) },
  }
  return { deps, scripts, shots, log, closedPaths, systemEventCalls, counts: () => ({ opened, closed }) }
}

describe('the capture run (dry)', () => {
  const c = caseFor(NIGHT)
  it('schedules setup 23:45 and instant 1 23:55 on D, instant 2 00:05 on D+1 (Asia/Taipei)', () => {
    const s = midnightSchedule(NIGHT, ZONE)
    expect(new Date(s.setup).toISOString()).toBe('2026-12-03T15:45:00.000Z')
    expect(new Date(s.instant1).toISOString()).toBe('2026-12-03T15:55:00.000Z')
    expect(new Date(s.instant2).toISOString()).toBe('2026-12-03T16:05:00.000Z')
  })
  it('the screenshot classifier reads each cell\'s token, and refuses a screen without the markers', () => {
    const p = midnightPredictions(MIDNIGHT_WORLDS['rules-tick'])
    expect(screenTokens(decodePngSync(screenPng(p))!)).toEqual(p)
    expect(screenTokens(decodePngSync(screenPng(p, false))!)).toBeUndefined()
    // The same cells and markers without Excel's header chrome (a copy shown in another app): unmeasurable.
    expect(screenTokens(decodePngSync(screenPng(p, true, false))!)).toBeUndefined()
  })
  for (const r of MIDNIGHT_READINGS) it(`a planted ${r} Excel: the run orders its steps and its decision registers ${r}`, async () => {
    const midnight = at(next(NIGHT), '00:00')
    const run = fakeRun({ world: now => now < midnight ? MIDNIGHT_INSTANT1 : MIDNIGHT_WORLDS[r] })
    const { sidecar } = await runMidnightCapture(c, run.deps)
    expect(sidecar.decision).toMatchObject({ kind: 'register', reading: r })
    const target = resolve(__dirname, '..', c.saved)
    // Setup, then per instant a front check before the screenshot and before the readout (instant 3: before the readout
    // only), then the readout; every script resolves the workbook by its full path, never by name.
    const kinds = run.scripts.map(s => s.lines.includes('calculate') ? 'calculate' : s.lines.some(l => l.includes('display format')) ? 'readout' : s.lines.includes('return "front"') ? 'front' : 'setup')
    expect(kinds).toEqual(['setup', 'front', 'front', 'front', 'front', 'readout', 'front', 'front', 'front', 'front', 'readout', 'front', 'calculate', 'front', 'front'])
    expect(run.scripts[0]!.lines).toEqual(midnightSetupScript(target, 'Sheet1'))
    expect(run.scripts[1]!.lines).toEqual(midnightFrontCheckScript(target))
    expect(run.scripts[5]!.lines).toEqual(midnightReadoutScript(target, 'Sheet1', [...MIDNIGHT_CELLS.map(x => x.ref), MIDNIGHT_SENTINELS.today], false))
    for (const sc of run.scripts) expect(sc.lines.some(l => /workbook "/.test(l)), 'no workbook addressed by name').toBe(false)
    // Each instant's first screenshot precedes its readout; instant 2 starts on D+1.
    expect(run.shots[0]!.at).toBeLessThan(run.scripts[5]!.at)
    expect(run.shots[2]!.at).toBeLessThan(run.scripts[10]!.at)
    expect(run.scripts[10]!.at).toBeGreaterThanOrEqual(midnight)
    expect(run.counts()).toEqual({ opened: 1, closed: 1 })
    // Only the workbook this run opened, by its full path.
    expect(run.closedPaths).toEqual([resolve(__dirname, '..', c.saved)])
    expect(run.log).toContain('released')
  })
  it('refuses to start on another night than the case was built for, or after the setup time; opens nothing', async () => {
    for (const startAt of [at('2026-12-02', '22:00'), at(NIGHT, '23:50')]) {
      const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, startAt })
      await expect(runMidnightCapture(c, run.deps)).rejects.toBeInstanceOf(MidnightAbort)
      expect(run.counts().opened).toBe(0)
    }
  })
  it('aborts, never retries, when the user is active before instant 2\'s readout; the workbook is closed', async () => {
    const midnight = at(next(NIGHT), '00:00')
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, idle: now => (now >= midnight ? 5 : 3600) })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/user is active/)
    expect(run.scripts.filter(s => s.lines.some(l => l.includes('display format'))).length).toBe(1)
    expect(run.counts()).toEqual({ opened: 1, closed: 1 })
  })
  it('aborts, never retries, when the user becomes active between the open and the setup script; the workbook is closed (fix round 1, P2)', async () => {
    const setup = midnightSchedule(NIGHT, ZONE).setup
    // Idle at the open; active from 5 s after it (the poll while Excel opens and the setup script).
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, idle: now => (now >= setup + 4_000 ? 3 : 3600) })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/setup: the user is active.*poll/)
    expect(run.scripts.length, 'no setup script, no readout').toBe(0)
    expect(run.counts()).toEqual({ opened: 1, closed: 1 })
    // Active only after the poll: the setup script is still guarded.
    const late = fakeRun({ world: () => MIDNIGHT_INSTANT1, idle: now => (now >= setup + 9_000 ? 3 : 3600) })
    await expect(runMidnightCapture(c, late.deps)).rejects.toThrow(/setup: the user is active.*setup script/)
    expect(late.scripts.length).toBe(0)
    expect(late.counts()).toEqual({ opened: 1, closed: 1 })
  })
  it('refuses, opening and closing nothing, when a workbook of the same name is already open (fix round 2)', async () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, preexisting: [`/Volumes/someone/Documents/${MIDNIGHT_CASE_ID}.xlsx`] })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/already open/)
    expect(run.counts()).toEqual({ opened: 0, closed: 0 })
    expect(run.scripts.length).toBe(0)
  })
  for (const when of ['instant 1', 'instant 2'] as const) it(`a same-name workbook appearing after the open, before ${when}, aborts with no readout taken from it (fix round 3)`, async () => {
    const s = midnightSchedule(NIGHT, ZONE)
    const appear = { at: when === 'instant 1' ? s.instant1 - 60_000 : s.instant2 - 60_000, path: `/Volumes/someone/Desktop/${MIDNIGHT_CASE_ID}.xlsx` }
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, appear })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/expected exactly the target/)
    const readouts = run.scripts.filter(x => x.lines.some(l => l.includes('display format')))
    expect(readouts.length, 'readouts').toBe(when === 'instant 1' ? 0 : 1)
    expect(readouts.every(x => x.at < appear.at)).toBe(true)
    // No screenshot of the instant it appeared before; only the target is closed.
    expect(run.shots.filter(x => x.at >= appear.at).length).toBe(0)
    expect(run.closedPaths).toEqual([resolve(__dirname, '..', c.saved)])
  })
  it('a same-name workbook appearing between the open and the setup script aborts before the setup (fix round 3)', async () => {
    const s = midnightSchedule(NIGHT, ZONE)
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, appear: { at: s.setup + 1, path: `/tmp/x/${MIDNIGHT_CASE_ID}.xlsx` } })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/setup: expected exactly the target/)
    expect(run.scripts.length).toBe(0)
    expect(run.closedPaths).toEqual([resolve(__dirname, '..', c.saved)])
  })
  it('a guard failure before the open closes nothing (fix round 2)', async () => {
    const setup = midnightSchedule(NIGHT, ZONE).setup
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, idle: now => (now >= setup ? 3 : 3600) })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/user is active/)
    expect(run.counts()).toEqual({ opened: 0, closed: 0 })
  })
  it('aborts when instant 2 does not fall on exactly the next local day', async () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, overshootInstant2: 86_400_000 })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/instant 2: the local date/)
  })
  it('a screen without markers makes the run register nothing (unmeasurable)', async () => {
    const run = fakeRun({ world: now => now < at(next(NIGHT), '00:00') ? MIDNIGHT_INSTANT1 : MIDNIGHT_WORLDS.frozen, markers: false })
    const { sidecar } = await runMidnightCapture(c, run.deps)
    expect(sidecar.decision).toMatchObject({ kind: 'nothing' })
  })
})

/* ------------------------------------------------------------------ */
/* The committed harness under every injected registration: same day.  */
/* ------------------------------------------------------------------ */

describe('the committed clock cases under every injected registration (the same day: nothing changes)', () => {
  const ids = ['stage1-timeperiod-today-clock', 'stage1-timeperiod-today-clock-2', 'stage5-clock-today', MIDNIGHT_CASE_ID]
  for (const world of ['withhold', ...MIDNIGHT_READINGS] as const) {
    it(`${world}: cf-compare outcomes equal the unregistered ones, interactive and paged`, async () => {
      const { compareCfCase } = await import('../scripts/cf-compare')
      const { readFileSync } = await import('node:fs')
      const { resolve } = await import('node:path')
      const root = resolve(__dirname, '..')
      const manifest = JSON.parse(readFileSync(resolve(root, 'tests/fixtures/xlsx-cf/manifest.json'), 'utf8')) as { cases: Array<{ id: string }> }
      const outcomes = async () => {
        const out: Record<string, string> = {}
        for (const id of ids) for (const mode of ['interactive', 'paged'] as const) {
          const r = await compareCfCase(manifest.cases.find(c => c.id === id)! as never, mode, { rootDir: root })
          out[`${id} ${mode}`] = `${r.outcome}${r.outputHash ? ` ${r.outputHash}` : ''}`
        }
        return out
      }
      const base = await outcomes()
      expect(Object.values(base).every(o => /^(pass|recipe-pending)/.test(o)), JSON.stringify(base)).toBe(true)
      expect(await withWorld(world, outcomes)).toEqual(base)
    }, 300_000)
  }
})

/* ------------------------------------------------------------------ */
/* Excel's saved workbook (the capture-night rebuild).                  */
/* ------------------------------------------------------------------ */

describe('production on Excel\'s saved workbook: shared ca="1" followers are tainted and withheld exactly as their masters', () => {
  it('every TODAY()/NOW() cell is tainted; the load day paints instant 1; 00:05 the next day withholds the clock and TODAY() cells, J paints', async () => {
    const { readFileSync } = await import('node:fs')
    const root = resolve(__dirname, '..')
    const manifest = JSON.parse(readFileSync(resolve(root, 'tests/fixtures/xlsx-cf/manifest.json'), 'utf8')) as { cases: Array<{ id: string; saved: string; clockRequirement?: { anchorLocalDate: string } }> }
    const entry = manifest.cases.find(x => x.id === MIDNIGHT_CASE_ID)!
    const D = entry.clockRequirement!.anchorLocalDate
    const bytes = new Uint8Array(readFileSync(resolve(root, entry.saved)))
    const doc = await parseXlsx(await OfficePackage.load(bytes), { evaluation: { now: () => at(D, '23:50'), timeZone: ZONE } })
    const sheet = doc.sheets[0]!
    const formulaCells = sheet.rows.flatMap(r => r.cells).filter(x => x.formula !== undefined || x.sharedFormula !== undefined)
    // Excel's resave turned some TODAY() cells into shared groups: followers carry no formula text of their own.
    expect(formulaCells.some(x => x.sharedFormula !== undefined), 'the resave holds shared formulas').toBe(true)
    const { documentLoadClockOf } = await import('../src/xlsx/formula/loadClock')
    const taint = documentLoadClockOf(doc)!.taint
    expect(taint).not.toBe('all')
    const tainted = new Set([...(taint as ReadonlyMap<string, ReadonlySet<number>>).get(sheet.name.toLowerCase()) ?? []].map(id => refOfRcLocal(Math.floor(id / 16384), id % 16384)))
    const expected = [...MIDNIGHT_CELLS.filter(x => 'today' in x.value).flatMap(x => [x.ref, x.controlRef]), MIDNIGHT_SENTINELS.now, MIDNIGHT_SENTINELS.today].sort()
    expect(formulaCells.map(x => x.ref).sort()).toEqual(expected)
    expect([...tainted].sort()).toEqual(expected)
    // The load-time evaluation names D at every TODAY() cell, masters and followers alike.
    for (const x of formulaCells) if (x.ref !== MIDNIGHT_SENTINELS.now) {
      const cell = MIDNIGHT_CELLS.find(m => m.ref === x.ref || m.controlRef === x.ref)
      expect(x.value, x.ref).toBe(midnightSerial(D) + (cell && 'today' in cell.value ? cell.value.today : 0))
    }
    const scopeAt = async (instant: number) => {
      const scope = await prepareCfTextScope(sheet, { rects: [{ r0: 0, r1: 11, c0: 0, c1: 10 }], signal: new AbortController().signal, budget: { reserve() {}, release() {} }, documentSheets: doc.sheets, evaluation: cfDocumentEvaluationOf(doc), now: () => instant } as never)
      try {
        return Object.fromEntries(MIDNIGHT_CELLS.map(m => {
          const mm = /^([A-Z])(\d+)$/.exec(m.ref)!, row = Number(mm[2]) - 1, col = mm[1]!.charCodeAt(0) - 65
          if (heard(scope!.describe(row, col))?.key === 'cf-unavailable') return [m.ref, 'withheld']
          const fill = scope!.effectiveStyle(row, col, undefined)?.fillColor?.replace('#', '').toUpperCase()
          return [m.ref, fill ? TOKEN_OF[fill.length === 6 ? `FF${fill}` : fill] ?? 'none' : 'none']
        }))
      } finally { scope?.dispose() }
    }
    expect(await scopeAt(at(D, '23:55'))).toEqual(midnightPredictions(MIDNIGHT_INSTANT1))
    const after = await scopeAt(at(next(D), '00:05'))
    for (const m of MIDNIGHT_CELLS) {
      const want = m.group === 'free' ? midnightPredictions(MIDNIGHT_INSTANT1)[m.ref] : 'withheld'
      expect(after[m.ref], m.ref).toBe(want)
    }
  })
})
function refOfRcLocal(row: number, col: number): string { return `${String.fromCharCode(65 + col)}${row + 1}` }

/* ------------------------------------------------------------------ */
/* Fix round 4: a workbook with no path (Excel answers -50), and the   */
/* launch-time preflight.                                               */
/* ------------------------------------------------------------------ */

/** Every line reading a workbook's full name or converting it sits inside a try block (Excel raises -50 on a pathless one). */
function unguardedPathReads(lines: readonly string[]): string[] {
  let depth = 0
  const out: string[] = []
  for (const l of lines.map(x => x.trim())) {
    if (l === 'try') { depth++; continue }
    if (l === 'end try') { depth--; continue }
    if (/full name of|POSIX path of/.test(l) && depth === 0) out.push(l)
  }
  return out
}
/** A stand-in `osascript` on PATH: Excel holds one pathless workbook (an embedded PowerPoint chart) and is otherwise empty.
 * An unguarded full-name read fails with Excel's -50; the listing answers the pathless entry; the front check and the
 * locate raise their designed errors. */
const FAKE_OSASCRIPT = `#!/usr/bin/env node
const args = process.argv.slice(2), lines = []
for (let i = 0; i < args.length; i++) if (args[i] === '-e') lines.push(args[++i].trim())
if (lines[0] === 'tell application "System Events"') { const b = lines.join('\\n'); process.stdout.write((b.includes('bundle identifier') ? 'com.microsoft.Excel' : b.includes('dark mode') ? 'true' : 'no-window') + '\\n'); process.exit(0) }
// Excel 16.115: iterating the workbooks element by element raises -50 whenever a workbook is open (one is, here).
if (lines.some(l => l === 'repeat with w in workbooks')) { process.stderr.write('49:106: execution error: Microsoft Excel發生錯誤：參數錯誤。 (-50)\\n'); process.exit(1) }
let depth = 0
for (const l of lines) {
  if (l === 'try') { depth++; continue }
  if (l === 'end try') { depth--; continue }
  if (/full name of|POSIX path of/.test(l) && depth === 0) { process.stderr.write('49:201: execution error: Microsoft Excel發生錯誤：參數錯誤。 (-50)\\n'); process.exit(1) }
}
const body = lines.join('\\n')
if (body.includes('set end of out to (n')) { process.stdout.write('count:::1|||Microsoft PowerPoint 的圖表:::\\n'); process.exit(0) }
const err = body.match(/error "([^"]+)"/g) || []
if (body.includes('active workbook')) { process.stderr.write('execution error: the front workbook path is unreadable (-2700)\\n'); process.exit(1) }
if (body.includes('if wb is missing value')) { process.stderr.write('execution error: the target workbook is not open (-2700)\\n'); process.exit(1) }
process.stderr.write('fake osascript: unexpected script\\n'); process.exit(1)
`
describe('a workbook with no path, and the launch preflight (fix round 4)', () => {
  const c = caseFor(NIGHT)
  it('every script that reads a workbook path reads it inside try', () => {
    const target = resolve(__dirname, '..', c.saved)
    for (const [name, lines] of Object.entries({ listing: midnightListingScript(), front: midnightFrontCheckScript(target), locate: midnightLocateScript(target), setup: midnightSetupScript(target, 'Sheet1'), readout: midnightReadoutScript(target, 'Sheet1', ['B2'], false) })) {
      expect(unguardedPathReads(lines), name).toEqual([])
    }
    // The round-3 listing (no try) is what failed on 2026-11-28 at 23:45.
    expect(unguardedPathReads(['repeat with w in workbooks', 'set p to (full name of w as string)', 'if p does not start with "/" then set p to POSIX path of p', 'end repeat'])).toHaveLength(2)
  })
  it('the listing parses a pathless workbook as an entry with no path, and an unreadable name as no name', () => {
    expect(parseWorkbookListing('count:::3|||Microsoft PowerPoint 的圖表:::|||x.xlsx:::/a/x.xlsx|||?unreadable-name?:::')).toEqual([
      { name: 'Microsoft PowerPoint 的圖表', path: undefined }, { name: 'x.xlsx', path: '/a/x.xlsx' }, { name: undefined, path: undefined },
    ])
  })
  it('a listing whose count disagrees with its entries, or has no count, is refused; the preflight fails on it (fix round 5)', () => {
    expect(parseWorkbookListing('count:::0')).toEqual([])
    expect(() => parseWorkbookListing('count:::2|||a.xlsx:::/a/a.xlsx')).toThrow(/reports 2 workbooks but lists 1/)
    expect(() => parseWorkbookListing('a.xlsx:::/a/a.xlsx')).toThrow(/no count header/)
    const base = fakeRun({ world: () => MIDNIGHT_INSTANT1 }).deps
    expect(() => runMidnightPreflight(c, { ...base, listWorkbooks: () => parseWorkbookListing('count:::2|||Microsoft PowerPoint 的圖表:::') })).toThrow(/listing failed.*reports 2/)
  })
  it('no script iterates the workbooks element by element (Excel 16.115 raises -50 on it; fix round 5)', async () => {
    const { midnightCloseScript } = await import('../scripts/cf-refs/capture-midnight')
    const target = resolve(__dirname, '..', c.saved)
    for (const [name, lines] of Object.entries({ listing: midnightListingScript(), front: midnightFrontCheckScript(target), locate: midnightLocateScript(target), setup: midnightSetupScript(target, 'Sheet1'), readout: midnightReadoutScript(target, 'Sheet1', ['B2'], false), close: midnightCloseScript(target) })) {
      expect(lines.some(l => /repeat with \w+ in workbooks/.test(l)), name).toBe(false)
      expect(lines.some(l => /contents of w/.test(l)), name).toBe(false)
      expect(unguardedPathReads(lines), name).toEqual([])
    }
  })
  it('the stand-ins reject element iteration with the exact -50 (so the regression cannot return)', async () => {
    const { execFileSync } = await import('node:child_process')
    const { mkdtempSync, writeFileSync, chmodSync } = await import('node:fs')
    const { tmpdir } = await import('node:os')
    const d = mkdtempSync(resolve(tmpdir(), 'fake-reject-'))
    for (const [name, body] of [['a', FAKE_OSASCRIPT], ['b', FAKE_EXCEL(resolve(d, 'state.json'))]] as const) {
      writeFileSync(resolve(d, name), body); chmodSync(resolve(d, name), 0o755)
      expect(() => execFileSync(resolve(d, name), ['-e', 'tell application "Microsoft Excel"', '-e', 'repeat with w in workbooks', '-e', 'set end of out to 1', '-e', 'end repeat', '-e', 'end tell'], { encoding: 'utf8', stdio: 'pipe' }), name).toThrow(/參數錯誤。 \(-50\)/)
    }
  })
  describe('against a stand-in osascript that answers -50 for a pathless workbook', () => {
    let dir = '', previousPath: string | undefined
    beforeAll(async () => {
      const { mkdtempSync, writeFileSync, chmodSync } = await import('node:fs')
      const { tmpdir } = await import('node:os')
      dir = mkdtempSync(resolve(tmpdir(), 'fake-osascript-'))
      writeFileSync(resolve(dir, 'osascript'), FAKE_OSASCRIPT); chmodSync(resolve(dir, 'osascript'), 0o755)
      previousPath = process.env.PATH; process.env.PATH = `${dir}:${previousPath}`
    })
    afterAll(() => { process.env.PATH = previousPath })
    const deps = (): MidnightCaptureDeps => ({ ...realMidnightDeps(), idleSeconds: () => 3600, displayLocked: () => false })
    it('the stand-in reproduces the night\'s failure for an unguarded read', async () => {
      const { execFileSync } = await import('node:child_process')
      expect(() => execFileSync('osascript', ['-e', 'tell application "Microsoft Excel"', '-e', 'set p to (full name of w as string)', '-e', 'end tell'], { encoding: 'utf8', stdio: 'pipe' })).toThrow(/-50/)
    })
    it('the listing survives the pathless workbook and the preflight passes (the night\'s read-only scripts, nothing opened)', () => {
      const d = deps()
      expect(d.listWorkbooks()).toEqual([{ name: 'Microsoft PowerPoint 的圖表', path: undefined }])
      expect(runMidnightPreflight(c, d)).toEqual({ workbooks: 1 })
    })
    it('an active user at launch is refused before any Excel interaction', () => {
      const calls: string[] = []
      const d = { ...deps(), idleSeconds: () => 5, listWorkbooks: () => { calls.push('list'); return [] }, excel: (l: string[]) => { calls.push(l[0]!); return '' } }
      expect(() => runMidnightPreflight(c, d)).toThrow(/user is active at launch/)
      expect(calls).toEqual([])
    })
  })
  it('the preflight refuses a pathless workbook carrying the fixture\'s name, or one whose name cannot be read (fail closed)', () => {
    const name = c.saved.split('/').pop()!
    for (const entry of [{ name, path: undefined }, { name: undefined, path: undefined }]) {
      const d = { ...fakeRun({ world: () => MIDNIGHT_INSTANT1, extra: [entry] }).deps }
      expect(() => runMidnightPreflight(c, d)).toThrow(/may be the fixture/)
    }
  })
  it('the preflight accepts the designed refusals and fails on any other script fault', () => {
    const base = fakeRun({ world: () => MIDNIGHT_INSTANT1 }).deps
    const refusing = (m: string) => ({ ...base, excel: () => { throw new Error(`execution error: ${m} (-2700)`) } })
    expect(runMidnightPreflight(c, refusing(MIDNIGHT_NOT_FRONT))).toEqual({ workbooks: 0 })
    expect(runMidnightPreflight(c, refusing(MIDNIGHT_NOT_OPEN))).toEqual({ workbooks: 0 })
    expect(() => runMidnightPreflight(c, refusing('Microsoft Excel發生錯誤：參數錯誤。 (-50)'))).toThrow(/preflight: the front check failed/)
    expect(() => runMidnightPreflight(c, { ...base, listWorkbooks: () => { throw new Error('(-50)') } })).toThrow(/listing failed/)
  })
  it('a full run with an unrelated pathless workbook open completes; a pathless same-name one aborts before the open', async () => {
    const midnight = at(next(NIGHT), '00:00')
    const ok = fakeRun({ world: now => now < midnight ? MIDNIGHT_INSTANT1 : MIDNIGHT_WORLDS.frozen, extra: [{ name: 'Microsoft PowerPoint 的圖表', path: undefined }] })
    expect((await runMidnightCapture(c, ok.deps)).sidecar.decision).toMatchObject({ kind: 'register', reading: 'frozen' })
    const clash = fakeRun({ world: () => MIDNIGHT_INSTANT1, extra: [{ name: c.saved.split('/').pop()!, path: undefined }] })
    await expect(runMidnightCapture(c, clash.deps)).rejects.toThrow(/already open/)
    expect(clash.counts()).toEqual({ opened: 0, closed: 0 })
  })
})

/* ------------------------------------------------------------------ */
/* Rehearsal mode (--rehearse-now): the night's sequence, now.          */
/* ------------------------------------------------------------------ */

/** A stateful stand-in Excel behind `osascript` and `open` on PATH: one pathless workbook, then the fixture once opened. */
const FAKE_EXCEL = (state: string) => `#!/usr/bin/env node
const fs = require('node:fs'), STATE = ${JSON.stringify(state)}
const read = () => { try { return JSON.parse(fs.readFileSync(STATE, 'utf8')) } catch { return { open: null, calculated: false, log: [] } } }
const write = s => fs.writeFileSync(STATE, JSON.stringify(s))
const s = read(), args = process.argv.slice(2), lines = []
for (let i = 0; i < args.length; i++) if (args[i] === '-e') lines.push(args[++i].trim())
if (lines[0] === 'tell application "System Events"') { const b = lines.join('\\n'); s.log.push(b.includes('bundle identifier') ? 'se-app' : b.includes('dark mode') ? 'se-dark' : 'se-window'); write(s); process.stdout.write((b.includes('bundle identifier') ? 'com.microsoft.Excel' : b.includes('dark mode') ? 'true' : s.open ? 'AXStandardWindow:::0' : 'no-window') + '\\n'); process.exit(0) }
// Excel 16.115: element iteration of the workbooks raises -50 when any workbook is open (the pathless one always is);
// with none open it would loop zero times.
if (lines.some(l => l === 'repeat with w in workbooks')) { process.stderr.write('49:106: execution error: Microsoft Excel發生錯誤：參數錯誤。 (-50)\\n'); process.exit(1) }
let depth = 0
for (const l of lines) {
  if (l === 'try') { depth++; continue }
  if (l === 'end try') { depth--; continue }
  if (/full name of|POSIX path of/.test(l) && depth === 0) { process.stderr.write('execution error: Microsoft Excel發生錯誤：參數錯誤。 (-50)\\n'); process.exit(1) }
}
const body = lines.join('\\n')
const fail = m => { process.stderr.write('execution error: ' + m + ' (-2700)\\n'); process.exit(1) }
const target = (body.match(/if p is "([^"]+)" then/) || [])[1]
const has = target !== undefined && s.open === target
let kind = 'unknown'
if (body.includes('set end of out to (n')) kind = 'listing'
else if (body.includes('close workbook i saving no')) kind = 'close'
else if (body.includes('activate object wb')) kind = 'setup'
else if (body.includes('display format')) kind = body.includes('\\ncalculate\\n') ? 'calculate' : 'readout'
else if (body.includes('return "front"')) kind = 'front'
else if (body.includes('return "found"')) kind = 'locate'
s.log.push(kind); write(s)
if (kind === 'listing') { const items = ['Microsoft PowerPoint 的圖表:::', ...(s.open ? [s.open.split('/').pop() + ':::' + s.open] : [])]; process.stdout.write(['count:::' + items.length, ...items].join('|||') + '\\n'); process.exit(0) }
if (kind === 'front') { if (!s.open) fail('the front workbook path is unreadable'); const f = (body.match(/if ap is not "([^"]+)"/) || [])[1]; if (f !== s.open) fail('the front workbook is not the target'); process.stdout.write('front\\n'); process.exit(0) }
if (kind === 'locate') { if (!has) fail('the target workbook is not open'); process.stdout.write('found\\n'); process.exit(0) }
if (!has) fail('the target workbook is not open')
if (kind === 'close') { s.open = null; write(s); process.stdout.write('closed\\n'); process.exit(0) }
if (kind === 'setup') { process.stdout.write('ok\\n'); process.exit(0) }
if (kind === 'readout' || kind === 'calculate') {
  if (kind === 'calculate') { s.calculated = true; write(s) }
  const now = s.calculated ? '46355.0001' : '46354.99'
  const refs = [...body.matchAll(/set end of outList to \\("([A-Z]+[0-9]+)"/g)].map(m => m[1])
  process.stdout.write(['nowBefore:::' + now + ':::', ...refs.map(r => r + ':::46354:::255,255,255'), 'nowAfter:::' + now + ':::'].join('|||') + '\\n'); process.exit(0)
}
fail('unexpected script')
`
const FAKE_OPEN = (state: string) => `#!/usr/bin/env node
const fs = require('node:fs'); const s = (() => { try { return JSON.parse(fs.readFileSync(${JSON.stringify(state)}, 'utf8')) } catch { return { open: null, calculated: false, log: [] } } })()
s.open = process.argv[process.argv.length - 1]; s.log.push('open'); fs.writeFileSync(${JSON.stringify(state)}, JSON.stringify(s))
`
/** A 1x1 white PNG: a screenshot without the markers (unmeasurable), which a rehearsal records as such. */
const FAKE_SCREENCAPTURE = `#!/usr/bin/env node
require('node:fs').writeFileSync(process.argv[process.argv.length - 1], Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4//8/AAX+Av4N70a4AAAAAElFTkSuQmCC', 'base64'))
`
describe('rehearsal mode (--rehearse-now)', () => {
  const c = caseFor(NIGHT)
  it('the output directory is required and never inside the fixtures or the refs', async () => {
    const { rehearsalOutDir } = await import('../scripts/cf-refs/capture-midnight')
    expect(() => rehearsalOutDir(undefined)).toThrow(/needs --out/)
    expect(() => rehearsalOutDir(resolve(__dirname, 'fixtures/xlsx-cf/refs'))).toThrow(/inside/)
    expect(() => rehearsalOutDir(resolve(__dirname, 'fixtures/xlsx-cf/x'))).toThrow(/inside/)
    expect(() => rehearsalOutDir(resolve(__dirname, 'fixtures'))).toThrow(/inside/)
    expect(rehearsalOutDir('/tmp/rehearsal-x')).toBe('/tmp/rehearsal-x')
  })
  it('runs the night\'s sequence now with no date refusals: same scripts in the same order, instants a minute apart, screenshots only under --out', async () => {
    // Started on another day than the case's night, at 14:00: a real run refuses; a rehearsal runs.
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, startAt: at('2026-12-09', '14:00') })
    const { sidecar } = await runMidnightCapture(c, run.deps, { outDir: '/tmp/rehearsal-out' })
    expect(sidecar.rehearsal).toBe('REHEARSAL — not evidence')
    const kinds = run.scripts.map(s => s.lines.includes('calculate') ? 'calculate' : s.lines.some(l => l.includes('display format')) ? 'readout' : s.lines.includes('return "front"') ? 'front' : 'setup')
    expect(kinds).toEqual(['setup', 'front', 'front', 'front', 'front', 'readout', 'front', 'front', 'front', 'front', 'readout', 'front', 'calculate', 'front', 'front'])
    const target = resolve(__dirname, '..', c.saved)
    expect(run.scripts[0]!.lines).toEqual(midnightSetupScript(target, 'Sheet1'))
    expect(run.scripts[5]!.lines).toEqual(midnightReadoutScript(target, 'Sheet1', [...MIDNIGHT_CELLS.map(x => x.ref), MIDNIGHT_SENTINELS.today], false))
    expect(run.scripts[10]!.at - run.scripts[5]!.at).toBeGreaterThanOrEqual(60_000)
    expect(run.shots.every(x => x.path.startsWith('/tmp/rehearsal-out/'))).toBe(true)
    expect(run.shots.length).toBe(5)
    expect(run.closedPaths).toEqual([target])
    const { rehearsalSummary } = await import('../scripts/cf-refs/capture-midnight')
    const lines = rehearsalSummary(sidecar)
    expect(lines[0]).toMatch(/REHEARSAL — not evidence/)
    expect(lines.filter(l => /cells read/.test(l))).toHaveLength(3)
  })
  describe('against a stand-in Excel (osascript, open, screencapture, caffeinate on PATH)', () => {
    let dir = '', state = '', out = '', previousPath: string | undefined
    beforeAll(async () => {
      const { mkdtempSync, writeFileSync, chmodSync } = await import('node:fs')
      const { tmpdir } = await import('node:os')
      dir = mkdtempSync(resolve(tmpdir(), 'fake-excel-')); state = resolve(dir, 'state.json'); out = resolve(dir, 'out')
      for (const [name, body] of [['osascript', FAKE_EXCEL(state)], ['open', FAKE_OPEN(state)], ['screencapture', FAKE_SCREENCAPTURE], ['caffeinate', '#!/bin/sh\nexit 0\n']] as const) {
        writeFileSync(resolve(dir, name), body); chmodSync(resolve(dir, name), 0o755)
      }
      previousPath = process.env.PATH; process.env.PATH = `${dir}:${previousPath}`
    })
    afterAll(() => { process.env.PATH = previousPath })
    it('the preflight, then the whole real sequence through the production dependencies, closing the fixture by path', async () => {
      const { readFileSync, existsSync } = await import('node:fs')
      const { createHash } = await import('node:crypto')
      // Phase 2 (8c890f08): the night's capture now sits under the refs. Its bytes (sidecar and screenshots) are hashed
      // before the rehearsal and must be identical after it: the rehearsal writes nothing there.
      const refsFiles = [...c.acrossMidnight!.screenshotPaths, c.acrossMidnight!.sidecarPath]
      const refsDigest = () => refsFiles.map(p => existsSync(resolve(__dirname, '..', p)) ? createHash('sha256').update(readFileSync(resolve(__dirname, '..', p))).digest('hex') : 'absent')
      const refsBefore = refsDigest()
      let clock = at('2026-12-09', '14:00')
      const deps: MidnightCaptureDeps = { ...realMidnightDeps(), idleSeconds: () => 3600, displayLocked: () => false, now: () => clock, sleepUntil: async t => { if (t > clock) clock = t }, log: () => {} }
      expect(runMidnightPreflight(c, deps)).toEqual({ workbooks: 1 })
      const { sidecar } = await runMidnightCapture(c, deps, { outDir: out })
      const log = (JSON.parse(readFileSync(state, 'utf8')) as { log: string[]; open: string | null }).log
      // Preflight (incl. the two System Events queries), setup, then around each decision-bearing screenshot the screen
      // check (frontmost app, Excel's window, the target sheet) before and after.
      const screen = ['se-app', 'se-window', 'se-dark', 'front']
      expect(log).toEqual(['listing', 'front', 'locate', 'se-app', 'se-window', 'se-dark', 'listing', 'open', 'listing', 'listing', 'se-dark', 'setup',
        ...[1, 2].flatMap(() => ['listing', 'front', ...screen, ...screen, 'listing', 'front', 'readout']),
        'listing', 'front', 'calculate', ...screen, ...screen, 'close'])
      expect((JSON.parse(readFileSync(state, 'utf8')) as { open: string | null }).open).toBeNull()
      const instants = sidecar.instants as Array<{ cellValues: Record<string, string>; nowBefore: string; nowAfter: string }>
      expect(instants.map(i => [Object.keys(i.cellValues).length, i.nowBefore, i.nowAfter])).toEqual([[35, '46354.99', '46354.99'], [35, '46354.99', '46354.99'], [35, '46355.0001', '46355.0001']])
      for (const p of c.acrossMidnight!.screenshotPaths) expect(existsSync(resolve(out, p.split('/').pop()!)), p).toBe(true)
      // Nothing under the refs: every file there is byte-identical to before the rehearsal (the committed capture, 8c890f08).
      expect(refsDigest()).toEqual(refsBefore)
      expect(refsBefore.every(h => h !== 'absent')).toBe(true)
    })
  })
})

/* ------------------------------------------------------------------ */
/* Fix round 6: the real-Excel rehearsal of 2026-11-29 (Excel 16.115).  */
/* ------------------------------------------------------------------ */

describe('the 2026-11-29 real-Excel rehearsal (fix round 6)', () => {
  const FIX = resolve(__dirname, 'fixtures/xlsx-cf-midnight')
  it('a DisplayFormat colour is a token only as three comma-separated 0..255 ints; the concatenated form is unknown, never none', async () => {
    const { tokenOfFill } = await import('../scripts/cf-refs/capture-midnight')
    // As the round-5 readout returned them (no "," delimiter): unknown.
    for (const raw of ['255199206', '198239206', '255235156', '255255255']) expect(tokenOfFill(raw), raw).toBe('unknown')
    expect([tokenOfFill('255,199,206'), tokenOfFill('198,239,206'), tokenOfFill('255,235,156'), tokenOfFill('255,255,255'), tokenOfFill('{255, 199, 206}')]).toEqual(['red', 'green', 'yellow', 'none', 'red'])
    for (const raw of ['missing value', '', undefined, '65535,51118,52942', '255,199', '1,2,3', '256,0,0']) expect(tokenOfFill(raw), String(raw)).toBe('unknown')
  })
  it('the readout sets the "," delimiters before every colour coercion, and "|||" only for the final join', () => {
    const lines = midnightReadoutScript('/x/y.xlsx', 'Sheet1', ['B2', 'B3'], false)
    const coerce = lines.map((l, i) => [l, i] as const).filter(([l]) => l.includes('color of interior object of display format'))
    expect(coerce).toHaveLength(2)
    for (const [, i] of coerce) expect(lines.slice(0, i).reverse().find(l => l.includes("text item delimiters"))).toBe(`set AppleScript's text item delimiters to ","`)
    expect(lines.filter(l => l.includes('text item delimiters to "|||"'))).toHaveLength(1)
    expect(lines.findIndex(l => l.includes('text item delimiters to "|||"'))).toBeGreaterThan(coerce.at(-1)![1])
  })
  it('the NOW() sentinel compares as a number (Excel returned 4.635503140787E+4)', async () => {
    const { sameSentinel } = await import('../scripts/cf-refs/midnight-case')
    expect(sameSentinel('4.635503140787E+4', '4.635503140787E+4')).toBe(true)
    expect(sameSentinel('4.635503140787E+4', '46355.03140787')).toBe(true)
    expect(sameSentinel('4.635503140787E+4', '4.635503140788E+4')).toBe(false)
    expect(sameSentinel('', '')).toBe(false)
  })
  it('the real rehearsal screenshot: markers found, every designated cell read, equal to that instant\'s DisplayFormat and to the instant 1 predictions', async () => {
    const { readFileSync } = await import('node:fs')
    const png = decodePngSync(new Uint8Array(readFileSync(resolve(FIX, 'rehearsal-2026-11-29-i1-grid.png'))))!
    const screen = screenTokens(png)
    expect(screen, 'measurable').toBeDefined()
    // The round-5 readout's colours were concatenated; decoded here against the exact palette strings only (a test aid,
    // never production: production refuses that form).
    const PALETTE: Record<string, MidnightToken> = { '255199206': 'red', '198239206': 'green', '255235156': 'yellow', '255255255': 'none' }
    const raw = readFileSync(resolve(FIX, 'rehearsal-2026-11-29-i1-readout.txt'), 'utf8').trim()
    const displayFormat = Object.fromEntries(raw.split('|||').map(x => x.split(':::')).filter(([r]) => MIDNIGHT_CELLS.some(c => c.ref === r)).map(([r, , f]) => [r, PALETTE[f!] ?? 'unknown']))
    expect(Object.keys(displayFormat)).toHaveLength(MIDNIGHT_CELLS.length)
    expect(screen).toEqual(displayFormat)
    expect(displayFormat).toEqual(midnightPredictions(MIDNIGHT_INSTANT1))
  })
})

/* ------------------------------------------------------------------ */
/* Fix round 7: the screenshot comes from the target Excel window.      */
/* ------------------------------------------------------------------ */

describe('the screen check around each decision-bearing screenshot (fix round 7)', () => {
  const c = caseFor(NIGHT)
  const s = midnightSchedule(NIGHT, ZONE)
  it('the scripts are read-only queries: the frontmost application\'s bundle id, Excel\'s front window role and sheets, the target sheet', async () => {
    const { midnightFrontAppScript, midnightExcelWindowScript, MIDNIGHT_NOT_FRONT_SHEET } = await import('../scripts/cf-refs/capture-midnight')
    expect(midnightFrontAppScript().join('\n')).toMatch(/bundle identifier of first application process whose frontmost is true/)
    expect(midnightExcelWindowScript().join('\n')).toMatch(/subrole of w[\s\S]*count of sheets of w/)
    const front = midnightFrontCheckScript(resolve(__dirname, '..', c.saved), 'Sheet1')
    expect(front.join('\n')).toContain('name of active sheet')
    expect(front.join('\n')).toContain(MIDNIGHT_NOT_FRONT_SHEET)
    for (const l of [...midnightFrontAppScript(), ...midnightExcelWindowScript(), ...front]) expect(l, l).not.toMatch(/\b(activate|select|set (frontmost|value|zoom|scroll))\b/)
  })
  for (const [name, opt, pattern] of [
    ['another application frontmost before instant 1\'s screenshot', { frontApp: (now: number) => (now >= s.instant1 ? 'com.apple.Preview' : 'com.microsoft.Excel') }, /frontmost application is com.apple.Preview/],
    ['a dialog in front of Excel', { window: (now: number) => (now >= s.instant1 ? 'AXDialog:::0' : 'AXStandardWindow:::0') }, /front window is AXDialog/],
    ['a sheet attached to Excel\'s window', { window: (now: number) => (now >= s.instant1 ? 'AXStandardWindow:::1' : 'AXStandardWindow:::0') }, /front window is AXStandardWindow:::1/],
  ] as const) it(`${name}: the run aborts with no screenshot of that instant taken`, async () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, ...opt })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(pattern)
    expect(run.shots.length).toBe(0)
    expect(run.scripts.filter(x => x.lines.some(l => l.includes('display format'))).length).toBe(0)
    expect(run.closedPaths).toEqual([resolve(__dirname, '..', c.saved)])
  })
  it('Excel losing the front right after instant 2\'s screenshot aborts the run (the screenshot is not trusted)', async () => {
    let shotsTaken = 0
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, frontApp: () => (shotsTaken >= 3 ? 'com.apple.finder' : 'com.microsoft.Excel') })
    const shot = run.deps.screenshot
    run.deps.screenshot = path => { shotsTaken++; shot(path) }
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/instant 2: the frontmost application is com.apple.finder.*after the screenshot/)
    expect(run.scripts.filter(x => x.lines.some(l => l.includes('display format'))).length, 'only instant 1 read out').toBe(1)
  })
  it('a failed screen check at instant 3 omits instant 3; instants 1 and 2 still decide', async () => {
    const midnight = at(next(NIGHT), '00:00')
    let calculated = false
    const run = fakeRun({ world: now => now < midnight ? MIDNIGHT_INSTANT1 : MIDNIGHT_WORLDS.frozen, frontApp: () => (calculated ? 'com.apple.Preview' : 'com.microsoft.Excel') })
    const excel = run.deps.excel
    run.deps.excel = lines => { if (lines.includes('calculate')) calculated = true; return excel(lines) }
    const { sidecar } = await runMidnightCapture(c, run.deps)
    expect((sidecar.instants as unknown[]).length).toBe(2)
    expect(sidecar.decision).toMatchObject({ kind: 'register', reading: 'frozen' })
  })
  it('the preflight runs both System Events queries without needing Excel in front, and fails when either errors (a permission prompt surfaces at launch)', () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, frontApp: () => 'com.apple.Terminal', window: () => 'no-window' })
    expect(runMidnightPreflight(c, run.deps)).toEqual({ workbooks: 0 })
    expect(run.systemEventCalls.map(x => x.what)).toEqual(['app', 'window', 'dark'])
    const denied = { ...run.deps, systemEvents: () => { throw new Error('execution error: Not authorized to send Apple events to System Events. (-1743)') } }
    expect(() => runMidnightPreflight(c, denied)).toThrow(/frontmost-application query failed.*-1743/)
    const noAx = { ...run.deps, systemEvents: (l: string[]) => { if (l.join('\n').includes('subrole')) throw new Error('System Events got an error: osascript is not allowed assistive access. (-1719)'); return 'com.apple.Terminal' } }
    expect(() => runMidnightPreflight(c, noAx)).toThrow(/Excel window query failed.*-1719/)
  })
})

describe('the validated appearance is pinned: dark mode (fix round 8)', () => {
  const c = caseFor(NIGHT)
  const s = midnightSchedule(NIGHT, ZONE)
  it('the preflight refuses at launch when the system is not in dark mode, before opening anything', () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, dark: () => 'false' })
    expect(() => runMidnightPreflight(c, run.deps)).toThrow(/preflight: the system appearance is not dark mode/)
    expect(run.counts()).toEqual({ opened: 0, closed: 0 })
  })
  it('a light appearance before the setup script aborts before the setup; the workbook it opened is closed', async () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, dark: now => (now >= s.setup ? 'false' : 'true') })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/setup: the system appearance is not dark mode/)
    expect(run.scripts.length).toBe(0)
    expect(run.closedPaths).toEqual([resolve(__dirname, '..', c.saved)])
  })
  it('the appearance changing before instant 1\'s screenshot aborts with no screenshot taken', async () => {
    const run = fakeRun({ world: () => MIDNIGHT_INSTANT1, dark: now => (now >= s.instant1 ? 'false' : 'true') })
    await expect(runMidnightCapture(c, run.deps)).rejects.toThrow(/instant 1: the system appearance is not dark mode.*before the screenshot/)
    expect(run.shots.length).toBe(0)
  })
  it('a run in dark mode records the appearance in its sidecar', async () => {
    const midnight = at(next(NIGHT), '00:00')
    const run = fakeRun({ world: now => now < midnight ? MIDNIGHT_INSTANT1 : MIDNIGHT_WORLDS.frozen })
    const { sidecar } = await runMidnightCapture(c, run.deps)
    expect(sidecar.appearance).toBe('dark')
    expect(sidecar.decision).toMatchObject({ kind: 'register', reading: 'frozen' })
  })
})
