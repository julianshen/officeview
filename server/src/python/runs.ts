/**
 * The stream server's Python runs: which workbooks have fresh results, and
 * the one place a run is started from.
 *
 * A run belongs to a workbook as one content policy shows it, not to a
 * session: viewers of the same workbook share one run and its results. (No
 * run reads anything that differs by viewer yet. When host data sources
 * arrive, a run that used one is keyed to that viewer's permissions.)
 *
 * A workbook shown with a run's results is a document of its own, with its
 * own reference (`pythonDocRef`), so nothing rendered from the saved
 * workbook is ever served for it, or the other way round.
 */
import { createHash } from 'node:crypto'
import type { PythonRunMode } from '../../../src/xlsx/pythonPlan'
import type { PythonJobReport, PythonJobResult, PythonPatch } from './job'
import type { PythonJobRequest } from './job-worker'
import { PYTHON_JOB_WORKER } from '../paths'

export type PythonOutcome =
  /** Fresh results to show. */
  | { state: 'ready'; id: string; patch: PythonPatch; report: PythonJobReport; bytes: number }
  /** Nothing to show in place of the saved results: the workbook has no Python to run, or the run produced nothing. */
  | { state: 'nothing'; why: string; report?: PythonJobReport }

export type PythonJob = (request: PythonJobRequest) => Promise<PythonJobResult>

export interface PythonRunsOptions {
  mode: PythonRunMode
  runner: string
  region?: string
  /** Runs prepared at once; the rest wait their turn. The runner service has its own limit on sandboxes. */
  maxRuns?: number
  /** Runs that may wait for a turn, and the workbook bytes they may hold between them. Past either, a workbook is
   * not run now: it shows its saved results, and a later open asks again. */
  maxWaiting?: number
  maxWaitingBytes?: number
  /** Memory for kept results. The least recently used are dropped first. */
  cacheBytes?: number
  /** A run may take this long, workbook read included, before it is given up. */
  deadlineMs?: number
  /** TEST-ONLY seam: what runs a job (default: a thread of its own, `job-worker.ts`). */
  job?: PythonJob
}

/** The reference of a workbook shown with one run's results: unlike the saved workbook's, and unlike another run's. */
export function pythonDocRef(docRef: string, id: string): string {
  return createHash('sha256').update(`officeview-python\n${docRef}\n${id}\n`).digest('hex').slice(0, docRef.length || 24)
}

function size(patch: PythonPatch): number {
  let n = 256
  for (const entry of patch.entries) {
    n += 96
    if (entry.result.type === 'grid') for (const line of entry.result.values) for (const value of line) n += typeof value === 'string' ? 2 * value.length + 24 : 24
    else if (entry.result.type === 'scalar' && typeof entry.result.value === 'string') n += 2 * entry.result.value.length
  }
  return n
}

function threadJob(deadlineMs: number): PythonJob {
  return (request) => new Promise<PythonJobResult>((resolve, reject) => {
    const worker = new Worker(PYTHON_JOB_WORKER)
    const timer = setTimeout(() => { worker.terminate(); reject(new Error('the run was given up: it took too long')) }, deadlineMs)
    const done = () => { clearTimeout(timer); worker.terminate() }
    worker.onmessage = (event: MessageEvent) => { done(); const data = event.data as PythonJobResult | { failed: string }; if ('failed' in data) reject(new Error(data.failed)); else resolve(data) }
    worker.onerror = (event: ErrorEvent) => { done(); reject(new Error(event.message || 'the run thread failed')) }
    worker.postMessage(request)
  })
}

export class PythonRuns {
  readonly mode: PythonRunMode
  private readonly kept = new Map<string, PythonOutcome>()
  private readonly running = new Map<string, Promise<PythonOutcome>>()
  private readonly waiting: Array<() => void> = []
  private waitingBytes = 0
  private active = 0
  private readonly maxWaiting: number
  private readonly maxWaitingBytes: number
  /** Workbooks not run because too many were already waiting. */
  turnedAway = 0
  private keptBytes = 0
  private readonly job: PythonJob
  private readonly maxRuns: number
  private readonly cacheBytes: number
  /** Runs started, for tests and diagnostics. */
  started = 0

  constructor(private readonly options: PythonRunsOptions) {
    this.mode = options.mode
    this.maxRuns = Math.max(1, options.maxRuns ?? 2)
    this.cacheBytes = options.cacheBytes ?? 256 * 1024 * 1024
    this.maxWaiting = Math.max(0, options.maxWaiting ?? 16)
    this.maxWaitingBytes = options.maxWaitingBytes ?? 256 * 1024 * 1024
    this.job = options.job ?? threadJob(options.deadlineMs ?? 120_000)
  }

  private key(docRef: string, contentPolicy: string): string { return `${docRef}|${contentPolicy}` }

  /** What is already known for this workbook, without starting anything. */
  known(docRef: string, contentPolicy: 'visible-only' | 'full'): PythonOutcome | undefined {
    const key = this.key(docRef, contentPolicy), found = this.kept.get(key)
    if (found) { this.kept.delete(key); this.kept.set(key, found) }
    return found
  }

  /** The workbook's run: the one in progress, the one kept, or a new one. Never rejects. */
  run(docRef: string, contentPolicy: 'visible-only' | 'full', bytes: Uint8Array): Promise<PythonOutcome> {
    const key = this.key(docRef, contentPolicy)
    const known = this.known(docRef, contentPolicy)
    if (known) return Promise.resolve(known)
    let running = this.running.get(key)
    if (!running) {
      // A waiting run holds its workbook's bytes, so the line has a length and a weight. A workbook that finds it
      // full is not run now, and nothing is remembered: the next open asks again.
      if (this.active >= this.maxRuns && (this.waiting.length >= this.maxWaiting || this.waitingBytes + bytes.length > this.maxWaitingBytes)) {
        this.turnedAway++
        return Promise.resolve({ state: 'nothing', why: 'busy' })
      }
      running = this.turn(bytes.length, () => this.once(bytes, contentPolicy)).then((outcome) => { this.running.delete(key); this.keep(key, outcome); return outcome })
      this.running.set(key, running)
    }
    return running
  }

  private async turn<T>(weight: number, work: () => Promise<T>): Promise<T> {
    if (this.active >= this.maxRuns) {
      this.waitingBytes += weight
      try { await new Promise<void>(resolve => this.waiting.push(resolve)) } finally { this.waitingBytes -= weight }
    }
    this.active++
    try { return await work() } finally { this.active--; this.waiting.shift()?.() }
  }

  private async once(bytes: Uint8Array, contentPolicy: 'visible-only' | 'full'): Promise<PythonOutcome> {
    this.started++
    let result: PythonJobResult
    try { result = await this.job({ bytes, contentPolicy, mode: this.mode, runner: this.options.runner, ...(this.options.region ? { region: this.options.region } : {}) }) }
    catch { return { state: 'nothing', why: 'failed' } }
    if ('refused' in result) return { state: 'nothing', why: result.refused }
    if (result.patch.entries.length === 0) return { state: 'nothing', why: result.report.ended ?? 'nothing-to-run', report: result.report }
    const id = createHash('sha256').update(JSON.stringify(result.patch)).digest('hex').slice(0, 16)
    return { state: 'ready', id, patch: result.patch, report: result.report, bytes: size(result.patch) }
  }

  private keep(key: string, outcome: PythonOutcome): void {
    // A run that never reached a sandbox, or was cut short with nothing to show, is tried again by the next open.
    if (outcome.state === 'nothing' && (outcome.why === 'failed' || outcome.why === 'busy' || outcome.report?.ended !== undefined)) return
    const bytes = outcome.state === 'ready' ? outcome.bytes : 64
    if (bytes > this.cacheBytes) return
    this.kept.set(key, outcome)
    this.keptBytes += bytes
    for (const [old, entry] of this.kept) {
      if (this.keptBytes <= this.cacheBytes) break
      if (old === key) continue
      this.kept.delete(old)
      this.keptBytes -= entry.state === 'ready' ? entry.bytes : 64
    }
  }
}
