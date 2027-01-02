/**
 * One run of a workbook's Python cells against one sandbox (sandbox design,
 * "Run protocol" and "Limits"). This drives the steps and enforces the time
 * limits; it does not start a sandbox. Whatever starts one hands it over as a
 * `Sandbox`: bytes in, bytes out, and a way to kill it.
 *
 * The sandbox is not trusted to keep time, to stop, or to speak in turn. The
 * clocks here are the server's, a limit that passes kills the sandbox, and a
 * frame nobody asked for ends the run. A run that has ended stays ended: the
 * sandbox is killed once and no later step reaches it.
 */
import { type CellStep, decodeHello, decodeResult, encodeFrame, FrameReader, type Hello, ProtocolError, type StepResult } from './protocol'

/** The byte channel to one sandbox. `read` resolves with the next bytes it wrote, or null once it has closed its output. */
export interface Sandbox {
  write(bytes: Uint8Array): void | Promise<void>
  read(): Promise<Uint8Array | null>
  /** Ends the sandbox at once. Safe to call more than once. */
  kill(): void
}

export interface RunLimits {
  /** From the start of the run to its last answer. */
  runMs: number
  /** One cell's script. */
  cellMs: number
  /** From the start to the sandbox's greeting: start-up, before any workbook code. */
  helloMs: number
}
export const RUN_LIMITS: RunLimits = { runMs: 30_000, cellMs: 15_000, helloMs: 10_000 }

/** Why a run stopped before its cells were done. */
export type RunEnd =
  /** One cell ran over its limit. That cell is `#TIMEOUT!`. */
  | 'cell-timeout'
  /** The whole run ran over its limit. */
  | 'run-timeout'
  /** The sandbox broke the protocol: treat everything it has not yet answered as not run. */
  | 'protocol'
  /** The sandbox closed its output or died, for example when it ran out of memory. */
  | 'exited'
  /** The sandbox never greeted. */
  | 'no-hello'

export type CellOutcome =
  /** The sandbox answered. `ms` is the server's measure, not the sandbox's. */
  | { result: StepResult; ms: number }
  | { ended: RunEnd; detail: string }

export interface RunClock { now(): number }

export class PythonRun {
  private readonly reader = new FrameReader()
  private waiting: ((frame: Uint8Array | null) => void) | null = null
  private over: { ended: RunEnd; detail: string } | null = null
  private deadline = 0
  private runTimer: ReturnType<typeof setTimeout> | undefined
  hello: Hello | null = null

  private constructor(private readonly sandbox: Sandbox, private readonly limits: RunLimits, private readonly clock: RunClock) {}

  /**
   * Waits for the sandbox's greeting and sends the workbook's start-up code. The start-up code gets no answer of its
   * own: if it never returns, the first cell's limit catches it.
   */
  static async open(sandbox: Sandbox, init: { code: string; date1904: boolean }, limits: RunLimits = RUN_LIMITS, clock: RunClock = Date): Promise<PythonRun> {
    const run = new PythonRun(sandbox, limits, clock)
    run.deadline = clock.now() + limits.runMs
    // The run's limit holds whether or not a step is waiting: start-up code that never returns, or threads a cell
    // left running, are stopped at the limit even if no further cell is ever sent.
    run.runTimer = setTimeout(() => { run.end('run-timeout', `the run passed ${limits.runMs} ms`) }, limits.runMs)
    const greeting = run.expect(Math.min(limits.helloMs, limits.runMs), 'no-hello')
    void run.pump()
    const frame = await greeting
    if (frame) {
      try {
        run.hello = decodeHello(frame)
        await run.send(encodeFrame({ step: 'init', protocol: 1, code: init.code, date1904: init.date1904 }))
      } catch (error) { run.end('protocol', describe(error)) }
    } else if (run.over?.ended === 'exited') run.over = { ended: 'no-hello', detail: run.over.detail }
    return run
  }

  /** Why the run ended early, or null while it can still take a cell. */
  get ended(): { ended: RunEnd; detail: string } | null { return this.over }

  async cell(step: Omit<CellStep, 'step'>): Promise<CellOutcome> {
    if (this.over) return this.over
    const started = this.clock.now(), left = this.deadline - started
    if (left <= 0) return this.end('run-timeout', `the run passed ${this.limits.runMs} ms`)
    // The wait begins before the step is sent, so that no answer can arrive unasked.
    const whole = left <= this.limits.cellMs
    const answer = this.expect(whole ? left : this.limits.cellMs, whole ? 'run-timeout' : 'cell-timeout')
    try { await this.send(encodeFrame({ step: 'cell', ...step })) } catch (error) { this.end('exited', describe(error)) }
    const frame = await answer
    if (!frame) return this.over!
    try { return { result: decodeResult(frame, step.id), ms: this.clock.now() - started } } catch (error) { return this.end('protocol', describe(error)) }
  }

  /** Ends the run. A sandbox is never reused, so it is killed whether or not it would have stopped by itself. */
  close(): void {
    if (!this.over) this.end('exited', 'the run was closed')
  }

  private async send(bytes: Uint8Array): Promise<void> { await this.sandbox.write(bytes) }

  /**
   * Reads the sandbox's output for as long as the run lives, whether or not a step is waiting. Bytes that arrive
   * while no step waits were not asked for, and end the run: read only on demand, an early frame would sit in the
   * pipe and be taken for the answer to the next step.
   */
  private async pump(): Promise<void> {
    for (;;) {
      let chunk: Uint8Array | null
      try { chunk = await this.sandbox.read() } catch (error) { this.end('exited', describe(error)); break }
      if (this.over) break
      if (chunk === null) { this.end('exited', this.reader.pending ? 'the sandbox stopped in the middle of a frame' : 'the sandbox stopped'); break }
      if (!this.waiting) { this.end('protocol', 'bytes nobody asked for'); break }
      let frames: Uint8Array[]
      try { frames = this.reader.push(chunk) } catch (error) { this.end('protocol', describe(error)); break }
      if (frames.length > 1 || (frames.length === 1 && this.reader.pending)) { this.end('protocol', 'more than one frame for one step'); break }
      if (frames.length === 1) { const give = this.waiting; this.waiting = null; give(frames[0]) }
    }
    this.waiting?.(null)
    this.waiting = null
  }

  /** The next frame, or null with the run ended: on time out (as `late`), on a closed output, or on a broken protocol. */
  private expect(ms: number, late: RunEnd): Promise<Uint8Array | null> {
    if (this.over) return Promise.resolve(null)
    return new Promise(resolve => {
      const timer = setTimeout(() => { this.end(late, `no answer in ${ms} ms`) }, ms)
      this.waiting = frame => { clearTimeout(timer); resolve(frame) }
    })
  }

  private end(ended: RunEnd, detail: string): { ended: RunEnd; detail: string } {
    if (!this.over) {
      this.over = { ended, detail }
      clearTimeout(this.runTimer)
      this.sandbox.kill()
      const give = this.waiting
      this.waiting = null
      give?.(null)
    }
    return this.over
  }
}

function describe(error: unknown): string {
  if (error instanceof ProtocolError) return error.message || error.code
  return error instanceof Error ? error.message : String(error)
}
