/**
 * Runs benchmark cases as real VBA in desktop Excel for Mac and records the cells afterwards.
 *
 * One generated workbook is open at a time and Excel must hold no other workbook: the benchmark's procedures
 * write to whichever sheet is active. Every script addresses the workbook by its unique name and checks its path.
 * Nothing is saved, no Excel setting is changed, and the only prompt answered is the macro question for the
 * generated workbook itself.
 */
import { execFileSync } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { existsSync, mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { basename, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { caseAction, type VbaCase } from '../tests/helpers/vba-cases'
import { excelCase, functionCells, SHEET } from './vba-excel-project'
import { osa, q, runScript, waitFor } from './xlsx-refs/excel'

const ROOT = realpathSync(join(dirname(fileURLToPath(import.meta.url)), '..'))
const SETTLE = '1'
const STEP_MS = 30_000
const ENABLE = ['啟用巨集', 'Enable Macros']
const ERRORS: Record<string, string> = {
  2000: '#NULL!', 2007: '#DIV/0!', 2015: '#VALUE!', 2023: '#REF!', 2029: '#NAME?', 2036: '#NUM!', 2042: '#N/A',
}

export type Cell = { kind: 'number' | 'text' | 'boolean' | 'error' | 'blank'; value: number | string | boolean | null; text: string; formula: boolean }
export type Snapshot = Record<string, Record<string, Cell>>
export interface Capture {
  id: string
  /** Cells as Excel loaded the workbook, before the action. */
  before: Snapshot
  after: Snapshot
  state: string
  action: string
}

const unhex = (hex: string) => String.fromCharCode(...(hex.match(/.{4}/g) ?? []).map(h => parseInt(h, 16)))
function bits(hex: string): number {
  const view = new DataView(new ArrayBuffer(8))
  view.setBigUint64(0, BigInt('0x' + hex))
  return view.getFloat64(0)
}
export function parseProbe(out: string): Record<string, Cell> {
  const cells: Record<string, Cell> = {}
  for (const line of out.split('\n')) {
    if (!line) continue
    const [address, kind, payload, text, formula] = line.split('\t')
    const shown = unhex(text)
    const cell = (k: Cell['kind'], value: Cell['value']) => { cells[address] = { kind: k, value, text: shown, formula: formula === 'f' } }
    if (kind === 'n') cell('number', bits(payload))
    else if (kind === 's') cell('text', unhex(payload))
    else if (kind === 'b') cell('boolean', payload === '1')
    else if (kind === 'x') cell('error', ERRORS[payload] ?? 'error ' + payload)
    else if (kind === 'e') cell('blank', null)
    else throw Error('Excel reported a value type the probe does not carry: ' + line)
  }
  return cells
}

/**
 * Excel may keep its untouched startup workbook: never saved and unmodified. Anything else stops the run.
 * Returns the number of such blank workbooks.
 */
const BLANKS = [
  'set blanks to 0',
  'repeat with i from 1 to (count of workbooks)',
  'set other to workbook i',
  'set f to (full name of other as string)',
  'if f does not contain "/" and f does not contain ":" then',
  'if not (saved of other) then error "a blank workbook was modified"',
  'set blanks to blanks + 1',
  'end if',
  'end repeat',
]
const ours = (path: string) => [
  ...BLANKS,
  'if (count of workbooks) is not blanks + 1 then error "another workbook is open"',
  `set wb to workbook "${q(basename(path))}"`,
  'set p to (full name of wb as string)',
  'if p does not start with "/" then set p to POSIX path of p',
  `if p is not "${q(path)}" then error "the workbook path is not ours"`,
  'if (name of active workbook) is not (name of wb) then error "our workbook is not the active one"',
]
const empty = () => runScript([...BLANKS, 'return (count of workbooks) - blanks']) === '0'
/** True once `name` is gone. A saved workbook that is not `name` stops the run instead of counting as a wait. */
const closed = (name: string) => runScript([
  ...BLANKS,
  'repeat with i from 1 to (count of workbooks)',
  'set f to (full name of workbook i as string)',
  `if (f contains "/" or f contains ":") and (name of workbook i) is not "${q(name)}" then error "another workbook is open"`,
  'end repeat',
  'return (count of workbooks) - blanks',
]) === '0'
/** Saved workbooks Excel lists; undefined while Excel cannot say, so a caller waits instead of guessing. */
const savedNames = () => {
  const out = osa(['tell application "Microsoft Excel" to get name of every workbook'], 10_000)
  return out === 'missing value' ? undefined : out.split(', ').filter(n => /\.xls/i.test(n))
}

/**
 * Looks for the macro question and, when `own` is given, answers it in the same script, but only if a document
 * window carries one of the `own` titles and every other document window is in `known`. While the question is up
 * Excel answers no workbook query, but the workbook it asks about already has a window named after the file.
 * Returns the document windows and what happened to the question.
 */
function macroPrompt(own?: string[], known: string[] = []): { windows: string[]; prompt: 'none' | 'showing' | 'answered' | 'foreign' } {
  const list = (items: string[]) => '{' + items.map(n => '"' + q(n) + '"').join(', ') + '}'
  const out = osa([
    'tell application "System Events" to tell process "Microsoft Excel"',
    'set titles to {}', 'set target to missing value',
    'repeat with w in windows',
    'if (subrole of w) is "AXStandardWindow" then set end of titles to (name of w as string)',
    'repeat with b in (buttons of w)',
    `if target is missing value and (name of b) is in ${list(ENABLE)} then set target to contents of b`,
    'end repeat', 'end repeat',
    'set state to "none"',
    'if target is not missing value then',
    'set state to "showing"',
    ...(own ? [
      'set mine to false', 'set strange to false',
      'repeat with t in titles',
      `if (contents of t) is in ${list(own)} then`, 'set mine to true',
      `else if (contents of t) is not in ${list(known)} then`, 'set strange to true', 'end if',
      'end repeat',
      'if mine and not strange then', 'click target', 'set state to "answered"', 'else', 'set state to "foreign"', 'end if',
    ] : []),
    'end if',
    'set AppleScript\'s text item delimiters to linefeed',
    'return "state:" & state & linefeed & (titles as text)', 'end tell',
  ], 20_000).split('\n')
  return { prompt: out[0].slice(6) as 'none', windows: out.slice(1).filter(Boolean) }
}

const FOREIGN = /another workbook|blank workbook was modified|path is not ours|not the active one|not for this workbook/
const STALLED = /timed out|ETIMEDOUT/

/**
 * Why an input failed. `foreign` means Excel held something that is not this run's, so nothing may be forced.
 * `stalled` means Excel stopped answering. `held` is the temporary folder Excel may still have open.
 */
export class CaseError extends Error {
  readonly kind: 'foreign' | 'stalled' | 'failed'
  constructor(message: string, cause: unknown, readonly held?: string) {
    super(message)
    // A failed command's message repeats the whole script, so only what the command printed is read.
    const said = (each: unknown) => {
      const failure = each as { stderr?: string; code?: string } | null
      return typeof failure?.stderr === 'string' ? failure.stderr + (failure.code ?? '') : String(each)
    }
    const text = [cause].flat().map(said).join('\n')
    this.kind = FOREIGN.test(text) ? 'foreign' : STALLED.test(text) ? 'stalled' : 'failed'
  }
}

export function excelReady(): void {
  const excel = existsSync('/Applications/Microsoft Excel.app') ? '/Applications/Microsoft Excel.app' : 'Microsoft Excel'
  if (osa(['application "' + excel + '" is running']) !== 'true') throw Error('Start Excel with no workbook open first')
  if (!empty()) throw Error('Excel has an open workbook; nothing was opened')
}

export async function runCase(item: VbaCase): Promise<Capture> {
  const bytes = await excelCase(item)
  const dir = mkdtempSync(join(ROOT, '.vba-native-'))
  const name = `ov-${randomUUID()}.xlsm`, path = join(dir, name)
  const macro = (procedure: string, ...args: string[]) =>
    `run VB macro "'${q(name)}'!${procedure}"` + args.map((a, i) => ` arg${i + 1} "${q(a)}"`).join('')
  const sheets = [SHEET, ...(item.lines ? [item.lines.name] : [])]
  const snapshot = (): Snapshot => Object.fromEntries(sheets.map(sheet =>
    [sheet, parseProbe(runScript([...ours(path), 'return ' + macro('OvProbe.OvProbeSheet', sheet)], STEP_MS))]))
  let mayBeOpen = false
  try {
    writeFileSync(path, bytes, { flag: 'wx', mode: 0o600 })
    const start = macroPrompt()
    if (start.prompt !== 'none') throw Error('the macro question is not for this workbook')
    const earlier = start.windows
    execFileSync('open', ['-g', '-a', 'Microsoft Excel', path])
    mayBeOpen = true
    // The macro question is answered once, and only while this workbook's window is the one new window.
    const stem = name.replace(/\.xlsm$/, '')
    let answered = false
    waitFor(() => {
      let names: string[] | undefined
      try { names = savedNames() } catch { /* Excel answers nothing while the question is up */ }
      if (names?.some(each => each !== name)) throw Error('another workbook was opened during the run')
      if (names?.length === 1) return true
      const { prompt } = answered ? macroPrompt() : macroPrompt([stem, name], earlier)
      if (prompt === 'foreign' || (answered && prompt === 'showing')) throw Error('the macro question is not for this workbook')
      if (prompt === 'answered') answered = true
      return false
    }, 'open ' + name, 60_000)
    const before = snapshot()
    const action = caseAction(item)
    if ('button' in item.target) runScript([...ours(path), macro('Book.' + item.entry)], STEP_MS)
    else {
      // Entering each saved formula makes Excel call the function with the project fully loaded.
      for (const [cell, formula] of functionCells(item))
        runScript([...ours(path), `set formula of (range "${cell}" of worksheet "${SHEET}" of wb) to "=${q(formula)}"`], STEP_MS)
    }
    const after = snapshot()
    const state = runScript([...ours(path), 'return ' + macro('OvProbe.OvProbeState')])
    runScript([...ours(path), 'close wb saving no'])
    waitFor(() => closed(name), 'close ' + name)
    mayBeOpen = false
    execFileSync('sleep', [SETTLE])
    return { id: item.id, before, after, state, action }
  } catch (error) {
    if (mayBeOpen) {
      try {
        runScript([...ours(path), 'close wb saving no'], 20_000)
        waitFor(() => closed(name), 'close ' + name, 20_000)
        mayBeOpen = false
      } catch (cleanup) {
        throw new CaseError(`${item.id}: ${error}; cleanup failed: ${cleanup}; Excel may still hold ${path}`, [error, cleanup], dir)
      }
    }
    throw new CaseError(item.id + ': ' + error, error)
  } finally {
    if (!mayBeOpen) rmSync(dir, { recursive: true, force: true })
  }
}
