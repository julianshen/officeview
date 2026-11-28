/**
 * The across-midnight follow-up (brief cf-midnight): the two-instant capture of `stage1-clock-across-midnight`, one run
 * across one local midnight. The recipe is docs/validation/xlsx-cf-recipes-stage1.md §4; the decision `decideAcrossMidnight`
 * (midnight-case.ts). The orchestrator starts it in the background on the evening the workbook was built for:
 *
 *   bun scripts/cf-refs/capture-midnight.ts --case stage1-clock-across-midnight
 *   bun scripts/cf-refs/capture-midnight.ts --case stage1-clock-across-midnight --dry-run   (prints the schedule, touches nothing)
 *   bun scripts/cf-refs/capture-midnight.ts --case stage1-clock-across-midnight --preflight-only   (the launch preflight, then exits)
 *   bun scripts/cf-refs/capture-midnight.ts --case stage1-clock-across-midnight --rehearse-now --out <scratch dir>
 *     (the whole real sequence now, two instants a minute apart, written only to <scratch dir>; REHEARSAL, never evidence)
 *
 * Every real run starts with the launch preflight (`runMidnightPreflight`, fix round 4): the night's read-only scripts
 * against the real Excel, so a script fault fails at launch (exit 3), never at 23:45.
 *
 * It waits until each time itself. It never changes the system clock or a setting; it holds a display-awake assertion
 * (`caffeinate -d -i`) for its own lifetime only. Before every Excel interaction it checks that the user is idle
 * (`ioreg` HIDIdleTime) and the display unlocked, and ABORTS (never retries) otherwise: a capture cannot be retried.
 *
 * Schedule (case zone, which must be the host's zone):
 * - setup at 23:45 on D: open the saved workbook, activate it and Sheet1, zoom 100, scroll to A1, select M20 (outside the
 *   range). The last interaction before instant 1.
 * - instant 1 at 23:55 on D, instant 2 at 00:05 on D+1, each in this order: local date check; idle and lock check, then
 *   the target alone under its name, at its full path, and in front (read-only; fix round 3); the screenshot
 *   (`screencapture` of the main display: no Excel interaction); the same checks again; the readout (by full path) (one script: the NOW() sentinel,
 *   every designated cell's value and DisplayFormat fill, the NOW() sentinel again; no `calculate`, no select, no scroll);
 *   the second screenshot (recorded only: did the readout repaint?); local date check.
 * - instant 3 right after instant 2: idle check; `calculate` (Calculate Now); the readout; the screenshot.
 * Between setup and instant 3 nothing touches Excel but the instant 1 readout, which is read-only; the NOW() sentinel
 * shows whether any recalculation happened (the decision refuses a readout that moved it).
 * Then the workbook is closed without saving, the sidecar and the PNGs written, and the decision printed. Nothing is
 * registered by this script.
 */
import { createHash } from 'node:crypto'
import { execFileSync, spawn } from 'node:child_process'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { CfManifest, CfOracleCase } from './cases'
import {
  MIDNIGHT_CELLS, MIDNIGHT_SENTINELS, MIDNIGHT_TOKEN_FILL, decideAcrossMidnight,
  type MidnightCapture, type MidnightInstantObservation, type MidnightToken,
} from './midnight-case'
import { parseExcelColorToArgb } from './capture'
import { isDisplayLocked } from './build'
import { decodePngSync, type DecodedPng } from './verify'

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..')
/** Seconds of user inactivity required before every Excel interaction. */
export const MIDNIGHT_MIN_IDLE_SECONDS = 120
/** Local times (hh:mm) of the steps; instant 2 is on the next day. */
export const MIDNIGHT_TIMES = { setup: '23:45', instant1: '23:55', instant2: '00:05' } as const
const MARKER_TOLERANCE = 6, FILL_TOLERANCE = 12

export interface MidnightWorkbookEntry { readonly name: string | undefined; readonly path: string | undefined }
export interface MidnightCaptureDeps {
  now(): number
  sleepUntil(epochMs: number): Promise<void>
  /** The host's IANA zone (Excel reads the host's local time). */
  ambientZone(): string
  idleSeconds(): number
  displayLocked(): boolean
  /** Runs one script inside `tell application "Microsoft Excel"`. */
  excel(lines: string[]): string
  /** Opens the workbook, calling `beforeEach` before the `open` and before every poll of Excel while it opens (it throws to abort). */
  /** Every workbook open in Excel: its name and its POSIX full path, each undefined when Excel cannot report it (a
   * workbook with no file, such as an embedded chart's; fix round 4). */
  listWorkbooks(): MidnightWorkbookEntry[]
  /** Opens the workbook at `path` and returns its name once a workbook with exactly that full path is open; `beforeEach`
   * runs before the `open` and before every poll (it throws to abort). */
  openWorkbook(path: string, beforeEach: (what: string) => void): string
  /** Closes, without saving, the workbook whose full path is `path`, and nothing else (none open: nothing). */
  closeWorkbook(path: string): void
  /** Screenshot of the main display to `path` (no interaction with any application). */
  screenshot(path: string): void
  readFile(path: string): Uint8Array
  writeFile(path: string, data: string | Uint8Array): void
  /** Starts the display-awake assertion; returns its release. */
  keepAwake(): () => void
  log(message: string): void
}

/** The local date (YYYY-MM-DD) of an instant in a zone. */
export function localDateOf(epochMs: number, zone: string): string {
  return new Intl.DateTimeFormat('en-CA', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(new Date(epochMs))
}
const nextIso = (iso: string): string => {
  const [y, m, d] = iso.split('-').map(Number)
  return new Date(Date.UTC(y!, m! - 1, d! + 1)).toISOString().slice(0, 10)
}
/** The instant of a local wall time in a zone with a fixed offset (the case zones have no daylight saving time). */
export function zonedInstant(iso: string, hhmm: string, zone: string): number {
  const guess = Date.parse(`${iso}T${hhmm}:00Z`)
  const offsetMs = (at: number): number => {
    const p = new Intl.DateTimeFormat('en-US', { timeZone: zone, hourCycle: 'h23', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' }).formatToParts(new Date(at))
    const v = (t: string) => Number(p.find(x => x.type === t)!.value)
    return Date.UTC(v('year'), v('month') - 1, v('day'), v('hour'), v('minute'), v('second')) - at
  }
  return guess - offsetMs(guess)
}
export function midnightSchedule(anchorIso: string, zone: string): { setup: number; instant1: number; instant2: number } {
  return {
    setup: zonedInstant(anchorIso, MIDNIGHT_TIMES.setup, zone),
    instant1: zonedInstant(anchorIso, MIDNIGHT_TIMES.instant1, zone),
    instant2: zonedInstant(nextIso(anchorIso), MIDNIGHT_TIMES.instant2, zone),
  }
}

const q = (s: string) => s.replace(/\\/g, '\\\\').replace(/"/g, '\\"')
/**
 * Fix round 3: the workbook is resolved by its full path, never by name: the lines set `wb` to the one workbook whose
 * POSIX full path is `path`, and raise an error (the run aborts) when there is none.
 */
function workbookByPath(path: string): string[] {
  // Fix round 4: a workbook whose full name cannot be read (no file on disk: Excel answers -50) is not the target.
  return [
    // Fix round 5: Excel 16.115 raises -50 on `repeat with w in workbooks` whenever a workbook is open; iterate by index.
    'set wb to missing value',
    'repeat with i from 1 to (count of workbooks)',
    '  try',
    '    set p to (full name of workbook i as string)',
    '    if p does not start with "/" then set p to POSIX path of p',
    `    if p is "${q(path)}" then set wb to workbook i`,
    '  end try',
    'end repeat',
    `if wb is missing value then error "${MIDNIGHT_NOT_OPEN}"`,
  ]
}
/** The lines that raise an error unless the active (front) workbook is the one at `path`; an unreadable path raises too. */
function frontIsPath(path: string): string[] {
  return [
    'set ap to ""',
    'try',
    '  set ap to (full name of active workbook as string)',
    '  if ap does not start with "/" then set ap to POSIX path of ap',
    'on error',
    `  error "${MIDNIGHT_FRONT_UNREADABLE}"`,
    'end try',
    `if ap is not "${q(path)}" then error "${MIDNIGHT_NOT_FRONT}"`,
  ]
}
/** The errors the scripts raise by design (any other osascript failure is a script fault). */
export const MIDNIGHT_NOT_OPEN = 'the target workbook is not open'
export const MIDNIGHT_FRONT_UNREADABLE = 'the front workbook path is unreadable'
export const MIDNIGHT_NOT_FRONT = 'the front workbook is not the target'
/** The marker a listing reports for a workbook whose name cannot be read. */
const UNREADABLE_NAME = '?unreadable-name?'
/**
 * The read-only listing: one `name:::path` per workbook, the path empty when it cannot be read and the name the marker
 * when it cannot be read (fix round 4: per workbook in `try`, so one pathless workbook fails nothing).
 */
export function midnightListingScript(): string[] {
  return [
    // Fix round 5: by index (see workbookByPath); the count leads, so a listing that misses a workbook is detected.
    'set out to {}',
    'set c to (count of workbooks)',
    'set end of out to ("count:::" & (c as string))',
    'repeat with i from 1 to c',
    `  set n to "${UNREADABLE_NAME}"`,
    '  try',
    '    set n to (name of workbook i as string)',
    '  end try',
    '  set p to ""',
    '  try',
    '    set p to (full name of workbook i as string)',
    '    if p does not start with "/" then set p to POSIX path of p',
    '  on error',
    '    set p to ""',
    '  end try',
    '  set end of out to (n & ":::" & p)',
    'end repeat',
    `set AppleScript's text item delimiters to "|||"`,
    'return out as string',
  ]
}
/** Parses a listing; throws unless its leading `count:::N` equals the number of entries (fail closed). */
export function parseWorkbookListing(out: string): MidnightWorkbookEntry[] {
  const items = out.trim().split('|||')
  const head = /^count:::(\d+)$/.exec(items[0] ?? '')
  if (!head) throw new Error(`the workbook listing has no count header: ${JSON.stringify(out.slice(0, 80))}`)
  const listed = items.slice(1).filter(x => x !== '')
  if (Number(head[1]) !== listed.length) throw new Error(`the workbook listing reports ${head[1]} workbooks but lists ${listed.length}`)
  return listed.map(item => {
    const at = item.lastIndexOf(':::')
    const name = at < 0 ? item : item.slice(0, at), path = at < 0 ? '' : item.slice(at + 3)
    return { name: name === UNREADABLE_NAME ? undefined : name, path: path === '' ? undefined : path }
  })
}
/** Closes, without saving, only the workbook at `path` (by index, last first); raises MIDNIGHT_NOT_OPEN when none is. */
export function midnightCloseScript(path: string): string[] {
  return [
    'repeat with i from (count of workbooks) to 1 by -1',
    '  set p to ""',
    '  try',
    '    set p to (full name of workbook i as string)',
    '    if p does not start with "/" then set p to POSIX path of p',
    '  end try',
    `  if p is "${q(path)}" then`,
    '    close workbook i saving no',
    '    return "closed"',
    '  end if',
    'end repeat',
    `error "${MIDNIGHT_NOT_OPEN}"`,
  ]
}
/** A read-only locate: returns "found", or raises MIDNIGHT_NOT_OPEN (the launch preflight runs it before the open). */
export function midnightLocateScript(path: string): string[] {
  return [...workbookByPath(path), 'return "found"']
}
/** A read-only check: the active workbook is the target (returns "front", or raises). */
export function midnightFrontCheckScript(path: string): string[] {
  return [...frontIsPath(path), 'return "front"']
}
/** The setup script: the last interaction before instant 1. */
export function midnightSetupScript(path: string, sheet: string): string[] {
  return [
    ...workbookByPath(path),
    'activate object wb',
    `set ws to worksheet "${q(sheet)}" of wb`,
    'activate object ws',
    'set zoom of active window to 100',
    'set scroll row of active window to 1',
    'set scroll column of active window to 1',
    'select range "M20" of ws',
    ...frontIsPath(path),
    'return "ok"',
  ]
}
/** The readout: the NOW() sentinel, every cell's value and DisplayFormat fill, the sentinel again. `calculate` only at instant 3. */
export function midnightReadoutScript(path: string, sheet: string, refs: readonly string[], calculateFirst: boolean): string[] {
  const cell = (r: string): string[] => [
    `set v to ""`, `try`, `  set v to ((value of range "${q(r)}" of ws) as string)`, `end try`,
    `set df to "missing value"`, `try`, `  set df to (color of interior object of display format of range "${q(r)}" of ws as string)`, `end try`,
    `set end of outList to ("${q(r)}" & ":::" & v & ":::" & df)`,
  ]
  const sentinel = (label: string): string[] => [`set s to ""`, `try`, `  set s to ((value of range "${MIDNIGHT_SENTINELS.now}" of ws) as string)`, `end try`, `set end of outList to ("${label}" & ":::" & s & ":::")`]
  return [
    ...workbookByPath(path),
    ...frontIsPath(path),
    `set ws to worksheet "${q(sheet)}" of wb`,
    ...(calculateFirst ? ['calculate'] : []),
    'set outList to {}',
    ...sentinel('nowBefore'),
    ...refs.flatMap(cell),
    ...sentinel('nowAfter'),
    `set AppleScript's text item delimiters to "|||"`,
    'return (outList as string)',
  ]
}
export function parseMidnightReadout(out: string): { nowBefore: string; nowAfter: string; cells: Record<string, { value: string; fill: string | null }> } {
  const cells: Record<string, { value: string; fill: string | null }> = {}
  let nowBefore = '', nowAfter = ''
  for (const item of out.trim().split('|||')) {
    const [ref = '', value = '', fill = ''] = item.split(':::')
    if (ref === 'nowBefore') nowBefore = value
    else if (ref === 'nowAfter') nowAfter = value
    else if (ref) cells[ref] = { value, fill: parseExcelColorToArgb(fill) }
  }
  return { nowBefore, nowAfter, cells }
}
/** A DisplayFormat fill as a token: a DXF fill, white or no fill (none), anything else unknown (never a match). */
export function tokenOfFill(argb: string | null): MidnightToken | 'unknown' {
  if (argb === null || argb === 'FFFFFFFF') return 'none'
  for (const [t, fill] of Object.entries(MIDNIGHT_TOKEN_FILL)) if (fill === argb) return t as MidnightToken
  return 'unknown'
}

/**
 * The designated cells' tokens in a screenshot: the marker fill's bounding box is the range's A1 top-left to K12
 * bottom-right (uniform columns and rows), each cell sampled left of its text; undefined when the markers are not found
 * exactly (the screenshot is then unmeasurable).
 */
export function screenTokens(png: DecodedPng): Record<string, MidnightToken | 'unknown'> | undefined {
  const target = [0x13, 0xf7, 0xa9]
  let x0 = Infinity, y0 = Infinity, x1 = -1, y1 = -1, n = 0
  for (let y = 0; y < png.height; y++) for (let x = 0; x < png.width; x++) {
    const i = (y * png.width + x) * 4
    if (Math.abs(png.data[i]! - target[0]!) <= MARKER_TOLERANCE && Math.abs(png.data[i + 1]! - target[1]!) <= MARKER_TOLERANCE && Math.abs(png.data[i + 2]! - target[2]!) <= MARKER_TOLERANCE) {
      n++; x0 = Math.min(x0, x); y0 = Math.min(y0, y); x1 = Math.max(x1, x); y1 = Math.max(y1, y)
    }
  }
  if (n === 0) return undefined
  const cw = (x1 - x0 + 1) / 11, ch = (y1 - y0 + 1) / 12
  // Two marker cells: between 1.5 and 2 cells of marker pixels (gridlines and antialiasing take a little).
  if (cw < 8 || ch < 8 || n < 1.5 * cw * ch || n > 2.05 * cw * ch) return undefined
  const out: Record<string, MidnightToken | 'unknown'> = {}
  for (const c of MIDNIGHT_CELLS) {
    const m = /^([A-Z])(\d+)$/.exec(c.ref)!
    const col = m[1]!.charCodeAt(0) - 65, row = Number(m[2]) - 1
    let r = 0, g = 0, b = 0, k = 0
    for (let y = Math.round(y0 + (row + 0.35) * ch); y <= Math.round(y0 + (row + 0.65) * ch); y++) for (let x = Math.round(x0 + (col + 0.1) * cw); x <= Math.round(x0 + (col + 0.3) * cw); x++) {
      const i = (y * png.width + x) * 4
      r += png.data[i]!; g += png.data[i + 1]!; b += png.data[i + 2]!; k++
    }
    const avg = [r / k, g / k, b / k]
    const near = (hex: string) => [0, 1, 2].every(j => Math.abs(avg[j]! - parseInt(hex.slice(2 + 2 * j, 4 + 2 * j), 16)) <= FILL_TOLERANCE)
    out[c.ref] = near('FFFFFFFF') ? 'none' : (Object.entries(MIDNIGHT_TOKEN_FILL).find(([, f]) => near(f))?.[0] as MidnightToken | undefined) ?? 'unknown'
  }
  return out
}

export class MidnightAbort extends Error {}

/** The workbooks that could be the fixture by name: its name, or a name Excel cannot report (fail closed). */
function sameNamed(entries: readonly MidnightWorkbookEntry[], name: string): MidnightWorkbookEntry[] {
  return entries.filter(e => e.name === undefined || e.name === name || e.path?.split('/').pop() === name)
}
const describeEntries = (es: readonly MidnightWorkbookEntry[]): string => es.map(e => `${e.name ?? '<unreadable name>'} @ ${e.path ?? '<no path>'}`).join(', ')
/** Aborts unless exactly one open workbook can carry the target's name and it is readable at the target's full path. */
function assertOnlyTarget(deps: MidnightCaptureDeps, target: string, label: string): void {
  const same = sameNamed(listOrAbort(deps, label), target.split('/').pop()!)
  if (same.length !== 1 || same[0]!.path !== target) throw new MidnightAbort(`${label}: expected exactly the target ${target} open under its name, found [${describeEntries(same)}]`)
}
function listOrAbort(deps: MidnightCaptureDeps, label: string): MidnightWorkbookEntry[] {
  try { return deps.listWorkbooks() } catch (e) { throw new MidnightAbort(`${label}: the workbook listing failed (${(e as Error).message})`) }
}

/**
 * Fix round 4: the launch-time preflight, run as soon as the script starts and with `--preflight-only`. It runs, against
 * the real Excel, exactly the read-only scripts the night runs (the listing, the front check, the locate), so a script
 * fault surfaces at launch, not at 23:45. It opens, activates, selects and scrolls nothing. Idle and lock are checked
 * first, as before every Excel interaction: a user active at launch is refused (relaunch when idle). Throws
 * `MidnightAbort` on any failure; the scripts' designed refusals (not open, not front, front unreadable) are expected.
 */
export function runMidnightPreflight(c: CfOracleCase, deps: MidnightCaptureDeps): { workbooks: number } {
  const target = resolve(REPO_ROOT, c.saved)
  const guard = (what: string): void => {
    if (deps.displayLocked()) throw new MidnightAbort(`preflight: the display is locked (before ${what}); relaunch when unlocked`)
    const idle = deps.idleSeconds()
    if (!(idle >= MIDNIGHT_MIN_IDLE_SECONDS)) throw new MidnightAbort(`preflight: the user is active at launch (idle ${idle}s < ${MIDNIGHT_MIN_IDLE_SECONDS}s) before ${what}; relaunch when idle`)
  }
  guard('the workbook listing')
  const entries = listOrAbort(deps, 'preflight')
  const same = sameNamed(entries, target.split('/').pop()!)
  if (same.length > 0) throw new MidnightAbort(`preflight: a workbook that may be the fixture is already open [${describeEntries(same)}]; close it first`)
  const expectRefusal = (script: string[], ok: readonly string[], what: string): void => {
    guard(what)
    try {
      const out = deps.excel(script).trim()
      if (!ok.includes(out)) throw new MidnightAbort(`preflight: ${what} answered ${JSON.stringify(out)}`)
    } catch (e) {
      if (e instanceof MidnightAbort) throw e
      const message = (e as Error).message
      if (![MIDNIGHT_NOT_OPEN, MIDNIGHT_FRONT_UNREADABLE, MIDNIGHT_NOT_FRONT].some(m => message.includes(m))) throw new MidnightAbort(`preflight: ${what} failed (${message})`)
    }
  }
  expectRefusal(midnightFrontCheckScript(target), ['front'], 'the front check')
  expectRefusal(midnightLocateScript(target), ['found'], 'the locate')
  return { workbooks: entries.length }
}

/** One instant: checks, screenshot, readout, screenshot, checks. */
async function instant(deps: MidnightCaptureDeps, c: CfOracleCase, target: string, label: string, expectedDate: string | undefined, shots: readonly string[], calculate: boolean): Promise<MidnightInstantObservation & { startedAt: string; endedAt: string; raw: unknown }> {
  const zone = c.clockRequirement!.requiredTimeZone
  const guard = (what: string) => {
    if (deps.displayLocked()) throw new MidnightAbort(`${label}: the display is locked (${what})`)
    const idle = deps.idleSeconds()
    if (!(idle >= MIDNIGHT_MIN_IDLE_SECONDS)) throw new MidnightAbort(`${label}: the user is active (idle ${idle}s < ${MIDNIGHT_MIN_IDLE_SECONDS}s) before ${what}`)
  }
  const startedAt = deps.now()
  const localDateBefore = localDateOf(startedAt, zone)
  // A rehearsal (`expectedDate` undefined) skips only the date checks; every other step is the night's.
  if (expectedDate !== undefined && localDateBefore !== expectedDate) throw new MidnightAbort(`${label}: the local date is ${localDateBefore}, not ${expectedDate}`)
  const refs = MIDNIGHT_CELLS.map(x => x.ref)
  let screen: Record<string, MidnightToken | 'unknown'> | undefined, screenAfter: Record<string, MidnightToken | 'unknown'> | undefined
  // Fix round 3: before the screenshot and before the readout, the target must be the only workbook of its name, at its
  // full path, and the front one (read-only queries, each guarded).
  const identity = (what: string): void => {
    guard(`the workbook check before ${what}`)
    assertOnlyTarget(deps, target, `${label} (before ${what})`)
    guard(`the front check before ${what}`)
    let front: string
    try { front = deps.excel(midnightFrontCheckScript(target)) } catch (e) { throw new MidnightAbort(`${label}: the target is not the front workbook before ${what} (${(e as Error).message})`) }
    if (front.trim() !== 'front') throw new MidnightAbort(`${label}: the target is not the front workbook before ${what}`)
  }
  if (!calculate) {
    identity('the screenshot')
    deps.screenshot(resolve(REPO_ROOT, shots[0]!)); screen = screenTokens(decodePngSync(deps.readFile(resolve(REPO_ROOT, shots[0]!)))!)
  }
  identity('the readout')
  guard('the readout')
  let raw: string
  try { raw = deps.excel(midnightReadoutScript(target, c.sheet, [...refs, MIDNIGHT_SENTINELS.today], calculate)) } catch (e) { throw new MidnightAbort(`${label}: the readout refused (${(e as Error).message})`) }
  const readout = parseMidnightReadout(raw)
  const shotAfter = calculate ? shots[0]! : shots[1]!
  deps.screenshot(resolve(REPO_ROOT, shotAfter))
  screenAfter = screenTokens(decodePngSync(deps.readFile(resolve(REPO_ROOT, shotAfter)))!)
  if (calculate) { screen = screenAfter; screenAfter = undefined }
  const endedAt = deps.now()
  const localDateAfter = localDateOf(endedAt, zone)
  const displayFormat = Object.fromEntries(refs.map(r => [r, tokenOfFill(readout.cells[r]?.fill ?? null)])) as Record<string, MidnightToken>
  const cellValues = Object.fromEntries(Object.entries(readout.cells).map(([r, v]) => [r, v.value]))
  return {
    localDateBefore, localDateAfter, displayFormat,
    ...(screen ? { screen: screen as Record<string, MidnightToken> } : {}), ...(screenAfter ? { screenAfter: screenAfter as Record<string, MidnightToken> } : {}),
    nowBefore: readout.nowBefore, nowAfter: readout.nowAfter, cellValues,
    startedAt: new Date(startedAt).toISOString(), endedAt: new Date(endedAt).toISOString(), raw,
  }
}

/** The whole run. Throws `MidnightAbort` (after closing the workbook it opened) on any refused check. */
/** Seconds between the rehearsal's two instants. */
export const MIDNIGHT_REHEARSAL_GAP_MS = 60_000
/**
 * The run. `rehearsal` (`--rehearse-now`): the same sequence and the same script builders, now: setup immediately, instant
 * 1 right after it, instant 2 a minute later, instant 3 after it; the zone, start-date, setup-time and instant date checks
 * are skipped (nothing else); the screenshots go to `rehearsal.outDir`. Its sidecar is marked `rehearsal` and is never
 * evidence.
 */
export async function runMidnightCapture(c: CfOracleCase, deps: MidnightCaptureDeps, rehearsal?: Readonly<{ outDir: string }>): Promise<{ capture: MidnightCapture; sidecar: Record<string, unknown> }> {
  if (!c.acrossMidnight || !c.clockRequirement) throw new MidnightAbort(`${c.id}: not an across-midnight case`)
  const zone = c.clockRequirement.requiredTimeZone, D = c.clockRequirement.anchorLocalDate, D1 = nextIso(D)
  if (!rehearsal && deps.ambientZone() !== zone) throw new MidnightAbort(`the host zone is ${deps.ambientZone()}, not the case zone ${zone}`)
  const start = deps.now()
  if (!rehearsal && localDateOf(start, zone) !== D) throw new MidnightAbort(`the host's local date is ${localDateOf(start, zone)}, but the case was built for ${D}: rebuild it for tonight first`)
  const at = rehearsal ? { setup: start, instant1: start, instant2: Number.NaN } : midnightSchedule(D, zone)
  if (!rehearsal && start > at.setup) throw new MidnightAbort(`started at ${new Date(start).toISOString()}, after the setup time ${MIDNIGHT_TIMES.setup}`)
  const shots = rehearsal ? c.acrossMidnight.screenshotPaths.map(p => resolve(rehearsal.outDir, p.split('/').pop()!)) : c.acrossMidnight.screenshotPaths
  const release = deps.keepAwake()
  let openSent = false
  const target = resolve(REPO_ROOT, c.saved)
  try {
    await deps.sleepUntil(at.setup)
    // Fix round 1 (P2): idle and lock are checked before every Excel interaction of the setup: the open, each poll while
    // Excel opens the workbook, and the setup script. A user active at any of them aborts the run (never retried).
    const guard = (what: string): void => {
      if (deps.displayLocked()) throw new MidnightAbort(`setup: the display is locked (before ${what})`)
      const idle = deps.idleSeconds()
      if (!(idle >= MIDNIGHT_MIN_IDLE_SECONDS)) throw new MidnightAbort(`setup: the user is active (idle ${idle}s < ${MIDNIGHT_MIN_IDLE_SECONDS}s) before ${what}`)
      if (!rehearsal && localDateOf(deps.now(), zone) !== D) throw new MidnightAbort(`setup: the local date changed (before ${what})`)
    }
    // Fix round 2: refuse when a workbook of the same name is already open (it could be addressed or closed instead of
    // the fixture); only the workbook this run opened (by full path, once the open was sent) is ever closed.
    guard('the open-workbook check')
    const name = target.split('/').pop()!
    const clash = sameNamed(listOrAbort(deps, 'setup'), name)
    if (clash.length > 0) throw new MidnightAbort(`setup: a workbook named ${name} is already open [${describeEntries(clash)}]; close it first`)
    deps.openWorkbook(target, what => { guard(what); if (what === 'the open') openSent = true })
    guard('the workbook check before the setup script')
    assertOnlyTarget(deps, target, 'setup')
    guard('the setup script')
    try { deps.excel(midnightSetupScript(target, c.sheet)) } catch (e) { throw new MidnightAbort(`setup: the setup script refused (${(e as Error).message})`) }
    deps.log(`setup done at ${new Date(deps.now()).toISOString()}`)
    await deps.sleepUntil(at.instant1)
    const i1 = await instant(deps, c, target, 'instant 1', rehearsal ? undefined : D, [shots[0]!, shots[1]!], false)
    deps.log(`instant 1 done at ${i1.endedAt}`)
    await deps.sleepUntil(rehearsal ? deps.now() + MIDNIGHT_REHEARSAL_GAP_MS : at.instant2)
    const i2 = await instant(deps, c, target, 'instant 2', rehearsal ? undefined : D1, [shots[2]!, shots[3]!], false)
    deps.log(`instant 2 done at ${i2.endedAt}`)
    let i3: Awaited<ReturnType<typeof instant>> | undefined
    try {
      i3 = await instant(deps, c, target, 'instant 3', rehearsal ? undefined : D1, [shots[4]!], true)
    } catch (e) {
      if (!(e instanceof MidnightAbort)) throw e
      deps.log(`instant 3 not taken: ${e.message}`)
    }
    const strip = (o: Awaited<ReturnType<typeof instant>>): MidnightInstantObservation => ({ localDateBefore: o.localDateBefore, localDateAfter: o.localDateAfter, displayFormat: o.displayFormat, ...(o.screen ? { screen: o.screen } : {}), ...(o.screenAfter ? { screenAfter: o.screenAfter } : {}), nowBefore: o.nowBefore, nowAfter: o.nowAfter, cellValues: o.cellValues })
    const capture: MidnightCapture = { anchorLocalDate: D, timeZone: zone, instants: [strip(i1), strip(i2), i3 ? strip(i3) : undefined] }
    const sha = (p: string) => createHash('sha256').update(deps.readFile(resolve(REPO_ROOT, p))).digest('hex')
    const sidecar = {
      ...(rehearsal ? { rehearsal: 'REHEARSAL — not evidence' } : {}),
      caseId: c.id, anchorLocalDate: D, timeZone: zone, savedSha256: createHash('sha256').update(deps.readFile(resolve(REPO_ROOT, c.saved))).digest('hex'),
      instants: [i1, i2, ...(i3 ? [i3] : [])],
      screenshots: Object.fromEntries(shots.filter((_p, i) => i < 4 || i3).map(p => [p, sha(p)])),
      decision: decideAcrossMidnight(capture),
    }
    return { capture, sidecar }
  } finally {
    if (openSent) { try { deps.closeWorkbook(target) } catch (e) { deps.log(`close failed: ${String(e)}`) } }
    release()
  }
}

/** The rehearsal's output directory: required, and never inside the fixtures tree or the refs directory. */
export function rehearsalOutDir(dir: string | undefined): string {
  if (!dir) throw new MidnightAbort('--rehearse-now needs --out <dir> (a scratch directory)')
  const abs = resolve(dir)
  for (const forbidden of [resolve(REPO_ROOT, 'tests/fixtures'), resolve(REPO_ROOT, 'tests/fixtures/xlsx-cf/refs')]) {
    if (abs === forbidden || abs.startsWith(`${forbidden}/`)) throw new MidnightAbort(`--out ${abs} is inside ${forbidden}: a rehearsal never writes evidence paths`)
  }
  return abs
}
/** What each readout of a rehearsal returned, for the console. */
export function rehearsalSummary(sidecar: Record<string, unknown>): string[] {
  const out = ['REHEARSAL — not evidence (nothing is written to the refs or the manifest)']
  const instants = (sidecar.instants ?? []) as Array<{ cellValues: Record<string, string>; displayFormat: Record<string, string>; nowBefore: string; nowAfter: string; screen?: unknown; startedAt: string }>
  instants.forEach((i, k) => {
    const filled = Object.values(i.displayFormat).filter(t => t !== 'none').length
    out.push(`instant ${k + 1} at ${i.startedAt}: ${Object.keys(i.cellValues).length} cells read, ${filled} with a DXF fill, NOW() ${i.nowBefore} -> ${i.nowAfter}, screen ${i.screen ? 'measured' : 'unmeasurable'}`)
  })
  if (instants.length < 3) out.push('instant 3 not taken (see the log above)')
  out.push(`decision (rehearsal, not evidence): ${JSON.stringify(sidecar.decision)}`)
  return out
}

const osaExcel = (lines: readonly string[], timeout = 120_000): string =>
  execFileSync('osascript', ['-e', 'tell application "Microsoft Excel"', ...lines.flatMap(l => ['-e', l]), '-e', 'end tell'], { encoding: 'utf8', timeout }).trim()
const readWorkbooks = (): MidnightWorkbookEntry[] => parseWorkbookListing(osaExcel(midnightListingScript(), 30_000))

/** The production dependencies (real clock, osascript, ioreg, screencapture, caffeinate). */
export function realMidnightDeps(): MidnightCaptureDeps {
  return {
    now: () => Date.now(),
    sleepUntil: async (t: number) => { while (Date.now() < t) await new Promise(r => setTimeout(r, Math.min(30_000, Math.max(50, t - Date.now())))) },
    ambientZone: () => Intl.DateTimeFormat().resolvedOptions().timeZone,
    idleSeconds: () => {
      try {
        const out = execFileSync('ioreg', ['-c', 'IOHIDSystem', '-d', '4'], { encoding: 'utf8', timeout: 5_000 })
        const m = /"HIDIdleTime" = (\d+)/.exec(out)
        return m ? Number(m[1]) / 1e9 : 0
      } catch { return 0 }
    },
    displayLocked: () => isDisplayLocked(),
    excel: lines => osaExcel(lines),
    listWorkbooks: () => readWorkbooks(),
    openWorkbook: (path, beforeEach) => {
      const name = path.split('/').pop()!
      beforeEach('the open')
      execFileSync('open', ['-a', 'Microsoft Excel', path])
      const deadline = Date.now() + 60_000
      for (;;) {
        beforeEach('a poll of Excel while it opens the workbook')
        if (readWorkbooks().some(e => e.path === path)) return name
        if (Date.now() > deadline) throw new MidnightAbort(`open ${name} timed out`)
        execFileSync('sleep', ['0.5'])
      }
    },
    closeWorkbook: path => {
      osaExcel(midnightCloseScript(path), 30_000)
    },
    screenshot: path => { mkdirSync(dirname(path), { recursive: true }); execFileSync('screencapture', ['-x', '-m', '-t', 'png', path], { timeout: 30_000 }) },
    readFile: path => new Uint8Array(readFileSync(path)),
    writeFile: (path, data) => { mkdirSync(dirname(path), { recursive: true }); writeFileSync(path, data) },
    keepAwake: () => {
      const child = spawn('caffeinate', ['-d', '-i', '-w', String(process.pid)], { stdio: 'ignore', detached: false })
      return () => { try { child.kill() } catch { /* already gone */ } }
    },
    log: m => console.log(`[cf-refs/capture-midnight] ${m}`),
  }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const args = process.argv.slice(2)
  const id = args.includes('--case') ? args[args.indexOf('--case') + 1] : 'stage1-clock-across-midnight'
  const manifest = JSON.parse(readFileSync(resolve(REPO_ROOT, 'tests/fixtures/xlsx-cf/manifest.json'), 'utf8')) as CfManifest
  const c = manifest.cases.find(x => x.id === id)
  if (!c?.acrossMidnight || !c.clockRequirement) throw new Error(`${id}: not an across-midnight case`)
  const at = midnightSchedule(c.clockRequirement.anchorLocalDate, c.clockRequirement.requiredTimeZone)
  console.log(`[cf-refs/capture-midnight] ${id} built for ${c.clockRequirement.anchorLocalDate} (${c.clockRequirement.requiredTimeZone}): setup ${new Date(at.setup).toISOString()}, instant 1 ${new Date(at.instant1).toISOString()}, instant 2 ${new Date(at.instant2).toISOString()}, instant 3 right after`)
  if (args.includes('--dry-run')) process.exit(0)
  const rehearse = args.includes('--rehearse-now')
  let outDir: string | undefined
  if (rehearse) {
    try { outDir = rehearsalOutDir(args.includes('--out') ? args[args.indexOf('--out') + 1] : undefined) } catch (e) { console.error(`[cf-refs/capture-midnight] ${(e as Error).message}`); process.exit(4) }
    console.log('[cf-refs/capture-midnight] ======== REHEARSAL — not evidence ========')
  }
  const deps = realMidnightDeps()
  // Fix round 4: the launch-time preflight (the night's read-only scripts against the real Excel), before any wait.
  try {
    const { workbooks } = runMidnightPreflight(c, deps)
    console.log(`[cf-refs/capture-midnight] preflight ok: ${workbooks} workbook(s) listed; the front check and the locate answered as designed`)
  } catch (e) {
    console.error(`[cf-refs/capture-midnight] PREFLIGHT FAILED: ${(e as Error).message} (nothing opened; fix and relaunch)`)
    process.exit(3)
  }
  if (args.includes('--preflight-only')) process.exit(0)
  if (rehearse) {
    try {
      const { sidecar } = await runMidnightCapture(c, deps, { outDir: outDir! })
      deps.writeFile(resolve(outDir!, 'rehearsal.json'), `${JSON.stringify(sidecar, null, 2)}\n`)
      for (const line of rehearsalSummary(sidecar)) console.log(`[cf-refs/capture-midnight] ${line}`)
      console.log(`[cf-refs/capture-midnight] rehearsal written to ${outDir}`)
    } catch (e) {
      console.error(`[cf-refs/capture-midnight] REHEARSAL ABORTED: ${(e as Error).message}`)
      process.exit(2)
    }
    process.exit(0)
  }
  try {
    const { sidecar } = await runMidnightCapture(c, deps)
    deps.writeFile(resolve(REPO_ROOT, c.acrossMidnight.sidecarPath), `${JSON.stringify(sidecar, null, 2)}\n`)
    console.log(`[cf-refs/capture-midnight] decision: ${JSON.stringify(sidecar.decision)}`)
  } catch (e) {
    console.error(`[cf-refs/capture-midnight] ABORTED: ${(e as Error).message} (do not retry; record it)`)
    process.exit(2)
  }
}
