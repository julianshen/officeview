/**
 * Resident viewer kernel: the worker-side command dispatcher (spec §10.2,
 * plans S4.1/S4.2). It owns one DocumentSession per open docId, maps session
 * outcomes to typed replies and accounts every ArrayBuffer copy and transfer.
 *
 * S4.2 publication rules: every request is bound at receipt to the session
 * instance (document epoch) current for its docId; a reply or progress is
 * published only while that same epoch is open and, for view-owned commands,
 * the captured owner is still current. Messages arrive FIFO, so binding at
 * receipt is exact. A new sort/filter whose owner is current supersedes older
 * in-flight drafts on the same sheet; a new value query replaces an older one
 * on the same column; close cancels everything of its document. Cancelled
 * replies name their reason in a diagnostic.
 *
 * Queries abort with a terminal, diagnosed cancellation after 120 seconds.
 * Paged reads, overview, viewport and workbook search use bounded resident
 * commands; continuations and projections stay in the worker.
 *
 * No worker globals: worker-entry.ts is a thin adapter, and tests drive the
 * kernel in-process (directly, or through connectInProcess, which reproduces
 * structured-clone/transfer semantics including buffer detachment).
 */
import type {
  CacheIdentity, FilterKeySet, OperationRefusal, ProfileId, SourceHandle, ViewCommitDelta, WorkerCommand, WorkerCommandKind,
  WorkerCommandOwner, WorkerDiagnostic, WorkerOwner, WorkerReply,
} from '../xlsx/view/contracts'
import type { XlsxDocument } from '../xlsx/types'
import {
  CANCEL_MESSAGES, displayBitsetsFromVisibility, MAX_REQUEST_ID_UNITS, isUint16Array, refusalReply, reply, transferablesOf, TransferAccounting,
  type CancelReason, type CommandOf, type ReplyBody, type TransferLedger,
} from './viewerProtocol'
import {
  DocumentSession, VIEW_OPERATION_STAGES, type CommittedView, type OperationOutcome, type PrepareOutcome, type SessionOptions,
  type WorkbookSource,
  workbookIndexKey,
} from './viewerSession'
import { createObjectWorkbookSource } from './viewerObjectSource'
import { createWorkerFilterEvaluator } from './viewerFilterEvaluator'
import { MAX_ROWS } from '../xlsx/view/coordinates'
import { awaitAbortable, bindQueryDeadline } from './viewerAbort'
import { accountQueryBytes } from './viewerQueryBudget'
import { admitReply, replyLimitEnvelope, replyLimitRefusal } from './viewerReplyLimit'
import { StopWalk, walkAdmission, walkPayload } from './replyMeasure'
import { CheckpointBudget } from '../xlsx/view/scheduler'
import { smallTreeBytes } from '../xlsx/view/payloadBytes'
import type { PoolCharge } from '../xlsx/view/tileCache'
import { regionOption } from '../xlsx/region'

export type { CancelReason } from './viewerProtocol'

class KeySetQuota extends Error {
  /** No requiredBytes: the keys' accounting workspace itself did not fit. */
  constructor(readonly requiredBytes: number | undefined, readonly limitBytes: number) { super('Filter keys exceed the worker memory budget') }
}

export const QUERY_DEADLINE_MS = 120_000
/** Longest one cooperative yield of background work waits behind foreground
 * (viewport/active-cell) commands: background keeps a minimum time share, so a
 * slow foreground command cannot run its 120 s deadline out while it is parked. */
export const FOREGROUND_YIELD_WAIT_MS = 250

/** A typed open refusal (admission or storage); the open replies with its code. */
export class OpenRefusal extends Error {
  constructor(readonly code: string, message: string) { super(message); this.name = 'OpenRefusal' }
}
const OPEN_FAILURE_CODES: ReadonlySet<string> = new Set(['resource-limit', 'unsupported', 'parse-error', 'storage-error', 'quota'])
export type ReplySink = (reply: WorkerReply, transfer: ArrayBuffer[]) => void
export interface ViewerKernelEnv {
  /** Parses package bytes once per open; the only parse entry point. */
  parse(bytes: Uint8Array, region?: string): Promise<XlsxDocument>
  /** Optional source override (S1 paged adapters, instrumented tests). */
  openSource?(handle: SourceHandle, docId: string, signal: AbortSignal): Promise<WorkbookSource>
  /** Instrumentation seam between dispatch and emission (tests pin the final
   * ownership recheck by closing a document exactly here). */
  afterDispatch?(command: WorkerCommand): void | Promise<void>
  /** 'in-thread' is the no-worker fallback for small admitted documents: the
   * same chunked kernels, but paged (large-mode) sources are refused. */
  host?: 'worker' | 'in-thread'
  /** Blob opens run admission first (S1.2); false keeps the parse-only path. */
  admitBlobs?: boolean
  /** Paged-import storage and limit overrides (tests inject fakes). */
  pageStorage?: import('../xlsx/storage/sourcePages').PageStorageEnv
  importLimits?: import('../xlsx/storage/importSession').ImportLimitOverrides
}
/** Recently finished request owners kept so a late cancel can still answer
 * with its target's owner (bounded; oldest dropped first). */
const FINISHED_OWNERS_LIMIT = 1024
export interface KernelStats { opens: number; parses: number; sourceReads: number }
export interface KernelLifecycleStats { sessions: number; inflight: number; opening: number; retainedBytes: number; transientBytes: number }
interface InFlight {
  command: WorkerCommand
  controller: AbortController
  owner: WorkerOwner
  kind: WorkerCommandKind
  /** Session (document epoch) current for the command's docId at receipt. */
  session: DocumentSession | undefined
  /** Supersession scope: a newer current command with the same key aborts this. */
  key: string | undefined
  reason?: CancelReason
  /** The pivot handle this open created (R2-3: its cleanup releases that handle, not whatever holds the key later). */
  pivotOpenCreated?: object
}
type Report = (completed: number, total: number) => void

const errorReply = <K extends WorkerCommandKind>(
  command: CommandOf<K>, owner: WorkerCommandOwner<K>, code: string, retryable: boolean, diagnostics: readonly WorkerDiagnostic[] = [],
): WorkerReply<K> => reply(command, owner, { kind: 'error', code, retryable } as unknown as ReplyBody<K>, diagnostics)

/** The document a non-open command addresses (undefined when malformed). */
function documentOf(command: Exclude<WorkerCommand, { kind: 'cancel' | 'open' }>): string | undefined {
  if ('docId' in command) return command.docId
  const owner = (command as { owner?: { docId?: unknown } }).owner
  return typeof owner?.docId === 'string' ? owner.docId : undefined
}
/** Supersession scope of a command whose owner is current at receipt: view
 * drafts per sheet, value queries per column (range replacement). A stale
 * command never supersedes a current one. */
function supersessionKey(command: Exclude<WorkerCommand, { kind: 'cancel' }>, session: DocumentSession | undefined): string | undefined {
  if (session && command.kind === 'search' && workbookIndexKey(command.owner) === workbookIndexKey(session.workbookOwner())) return JSON.stringify(['search', session.epoch, command.owner.docId])
  if (!session) return undefined
  if (command.kind === 'pivotApply' || command.kind === 'pivotOpen') return JSON.stringify(['pivot', session.epoch, command.docId, command.sheetId, command.pivot])
  if (command.kind === 'controlApply') return JSON.stringify(['linked-control', session.epoch, command.docId])
  if (command.kind !== 'sort' && command.kind !== 'filter' && command.kind !== 'valueQuery') return undefined
  if (!session.isCurrent(command.owner)) return undefined
  const scope = [session.epoch, command.owner.docId, command.owner.sheetId]
  return JSON.stringify(command.kind === 'valueQuery' ? ['query', ...scope, command.query?.col] : ['view', ...scope])
}
/** Owner captured from the command itself (§10.2); cancel uses its target's. */
function capturedOwner(command: WorkerCommand, inflight?: InFlight): WorkerOwner {
  switch (command.kind) {
    case 'open': case 'close': case 'pivotOpen': case 'pivotApply': case 'pivotCommit': case 'pivotFormulaStatus': case 'pivotRelease':
    case 'controlApply': case 'controlCommit': case 'controlCancel': return { docId: command.docId }
    case 'cancel': return inflight?.owner ?? { docId: '' }
    default: return command.owner
  }
}

export class ViewerKernel {
  private readonly sessions = new Map<string, DocumentSession>()
  private readonly inflight = new Map<string, InFlight>()
  private readonly opening = new Set<string>()
  private readonly finished = new Map<string, WorkerOwner>()
  private readonly accounting = new TransferAccounting()
  /** Sources opened through the paged route: their views live here, so filter
   * rules are evaluated here too (S5.4); object sessions keep the S9 transport. */
  private readonly pagedSources = new WeakSet<WorkbookSource>()
  /** Value-list keys shipped with in-flight filter commands, per document and
   * reference-counted: overlapping commands (a superseded draft and its
   * replacement) may ship the same committed ref, and one finishing must not
   * remove the keys the other still evaluates. */
  private readonly keySets = new Map<string, Map<string, { set: FilterKeySet; holders: number; charge: PoolCharge }>>()
  private readonly foreground = new Set<AbortSignal>()
  private readonly foregroundWaiters = new Set<() => void>()
  /**
   * Park a background kernel while foreground reads run (§10.2 priority);
   * foreground signals pass straight through. A background kernel waits only
   * behind the commands in flight when it yielded, and for at most
   * FOREGROUND_YIELD_WAIT_MS. Commands arriving later never extend this wait,
   * so continuous scrolling cannot starve background work into its deadline
   * (S13.3 MINOR-1): each yield waits for one bounded generation, then the
   * kernel runs its next slice and the following yield takes a new snapshot.
   */
  private async waitForForeground(signal: AbortSignal): Promise<void> {
    // Foreground work never parks behind other foreground work: a viewport's
    // own cooperative projection yields through this hook as well.
    if (this.foreground.has(signal)) return
    const generation = [...this.foreground]
    const pendingIn = () => generation.some(other => this.foreground.has(other) && !other.aborted)
    if (!pendingIn() || signal.aborted) return
    let expired = false, timer: ReturnType<typeof setTimeout> | undefined, wakeAll: (() => void) | undefined
    try {
      timer = setTimeout(() => { expired = true; wakeAll?.() }, FOREGROUND_YIELD_WAIT_MS)
      while (pendingIn() && !expired) {
        await awaitAbortable(new Promise<void>(resolve => {
          const wake = () => { signal.removeEventListener('abort', wake); this.foregroundWaiters.delete(wake); wakeAll = undefined; resolve() }
          wakeAll = wake
          this.foregroundWaiters.add(wake)
          signal.addEventListener('abort', wake, { once: true })
        }), signal)
      }
    } finally { clearTimeout(timer) }
  }
  private epochs = 0
  readonly stats: KernelStats = { opens: 0, parses: 0, sourceReads: 0 }

  constructor(private readonly env: ViewerKernelEnv, private readonly options: SessionOptions = {}) {}

  session(docId: string): DocumentSession | undefined { return this.sessions.get(docId) }
  ledger(): TransferLedger { return this.accounting.snapshot() }
  /** S4.3 lifecycle ledger: open sessions, pending requests and the pooled
   * bytes of every open document (a closed document contributes nothing). */
  lifecycleStats(): KernelLifecycleStats {
    let retainedBytes = 0, transientBytes = 0
    for (const session of this.sessions.values()) {
      const memory = session.memoryStats()
      retainedBytes += memory.retainedBytes
      transientBytes += memory.transientBytes
    }
    return { sessions: this.sessions.size, inflight: this.inflight.size, opening: this.opening.size, retainedBytes, transientBytes }
  }

  /** Handles one command, emitting its replies through `post`. Never throws:
   * unexpected failures become an error reply for the command's owner. */
  async handle(command: WorkerCommand, post: ReplySink): Promise<void> {
    // FC-T2 invariant. A drawings read whose grant is valid (a safe integer
    // >= replyLimitEnvelope(command); requestIds are at most
    // MAX_REQUEST_ID_UNITS units) never gets a reply posted that measures
    // (exactly: measurePayloadBytes, its workspace admitted) more than its
    // grant, and each posted reply carries that size as replyBytes: the FINAL reply
    // (diagnostics, cancel reason, catch paths included) is measured here,
    // before transferablesOf and the sink's clone/postMessage, and one over the
    // grant or too large to measure is replaced by the payload-free quota reply
    // (<= the envelope). A malformed grant is a protocol violation main never
    // sends; it is answered once, without running the provider, by a
    // payload-free error reply whose size depends only on the request id and
    // owner (also <= the envelope).
    const grantedSparklines = command.kind === 'read' && command.query?.op === 'sparklines'
    const grantedRegionStyles = command.kind === 'read' && command.query?.op === 'regionStyles'
    const grantedPivotDisplay = command.kind === 'read' && command.query?.op === 'pivotDisplay'
    const grantedConditionalFormatting = command.kind === 'read' && command.query?.op === 'conditionalFormatting'
    const sparklineLimit = command.kind === 'read' && command.query?.op === 'sparklines' ? command.query.grantBytes : undefined
    const regionStyleLimit = command.kind === 'read' && command.query?.op === 'regionStyles' ? command.query.grantBytes : undefined
    const pivotDisplayLimit = command.kind === 'read' && command.query?.op === 'pivotDisplay' ? command.query.grantBytes : undefined
    const conditionalFormattingLimit = command.kind === 'read' && command.query?.op === 'conditionalFormatting' ? command.query.grantBytes : undefined
    const limit = command.kind === 'read' && command.query?.op === 'drawings' ? command.query.replyByteLimit : sparklineLimit ?? regionStyleLimit ?? pivotDisplayLimit ?? conditionalFormattingLimit
    let checked = grantedSparklines || grantedRegionStyles || grantedPivotDisplay || grantedConditionalFormatting || limit !== undefined
    // Worker shares of a finished result (its outgoing clone) end only once the
    // reply carrying it was posted, or once this command ended without it.
    const outgoing: (() => void)[] = []
    let ended = false
    const retain = (release: () => void) => { if (ended) release(); else outgoing.push(release) }
    // `control`: the emitting site built `out` itself, with no provider result.
    // `transfer`: the walker already collected it (a measured provider result).
    const emit = (out: WorkerReply, control = false, transfer?: ArrayBuffer[]) => {
      // A provider result measured by the walker (within its grant) carries its
      // transfer list; it is not measured again.
      if (checked && out.requestId === command.requestId && !transfer) {
        // The walk's workspace is a transient share of the document pool,
        // admitted chunk by chunk before it grows and released after the walk.
        const workspace = this.sessions.get((command as CommandOf<'read'>).owner.docId)?.memory.charge()
        try { out = admitReply(command as CommandOf<'read'>, out, limit!, walkAdmission(workspace), control) }
        finally { workspace?.release() }
      } else if (out.replyBytes === undefined) {
        // A kernel-built reply is a small tree: stamped without a walk. A
        // provider result arrives here already stamped (see publish).
        const stamped = { ...out, replyBytes: 0 }
        const bytes = smallTreeBytes(stamped)
        if (bytes !== undefined) { stamped.replyBytes = bytes; out = stamped }
      }
      const transfers = transfer ?? transferablesOf(out)
      this.accounting.transfer(transfers)
      post(out, transfers)
    }
    let entry: InFlight | undefined
    let deadline: ReturnType<typeof setTimeout> | undefined
    let report: ReturnType<ViewerKernel['reporter']> | undefined
    let dispatched: WorkerReply | undefined
    try {
      // An over-long id cannot be answered within any bound; no client sends one.
      if (typeof command.requestId !== 'string' || command.requestId.length > MAX_REQUEST_ID_UNITS) return
      if (command.kind === 'cancel') { emit(this.cancel(command)); return }
      if ((grantedSparklines || grantedRegionStyles || grantedPivotDisplay || grantedConditionalFormatting) && limit === undefined) {
        checked = false
        const sparkline = grantedSparklines
        emit(errorReply(command, capturedOwner(command) as never, 'resource-limit', false, [{ code: sparkline ? 'sparkline-grant-required' : grantedPivotDisplay ? 'pivot-display-grant-required' : grantedConditionalFormatting ? 'cf-grant-required' : 'table-style-grant-required', message: sparkline ? 'Sparkline reads require a receiver byte grant' : grantedPivotDisplay ? 'Pivot display reads require a receiver byte grant' : grantedConditionalFormatting ? 'Conditional formatting reads require a receiver byte grant' : 'Table style reads require a receiver byte grant' }]), true)
        return
      }
      if (this.inflight.has(command.requestId)) {
        emit(errorReply(command, capturedOwner(command) as never, 'invalid-cursor', false, [{ code: 'duplicate-request', message: 'requestId is already in flight' }]), true)
        return
      }
      if (checked && !(Number.isSafeInteger(limit) && limit! >= replyLimitEnvelope(command as CommandOf<'read'>))) {
        checked = false
        emit(errorReply(command, capturedOwner(command) as never, 'resource-limit', false))
        return
      }
      const docId = command.kind === 'open' ? undefined : documentOf(command)
      const session = docId === undefined ? undefined : this.sessions.get(docId)
      const key = supersessionKey(command, session)
      if (key !== undefined) {
        for (const other of this.inflight.values()) {
          if (other.key === key && (command.kind !== 'search' || command.cursor === undefined)) this.abort(other, command.kind === 'valueQuery' ? 'range-replaced' : 'superseded')
        }
      }
      entry = { controller: new AbortController(), owner: capturedOwner(command), kind: command.kind, command, session, key }
      this.inflight.set(command.requestId, entry)
      const expired = new AbortController()
      bindQueryDeadline(entry.controller.signal, expired.signal)
      if (command.kind === 'viewport' || command.kind === 'read' && command.query.op === 'cell') this.foreground.add(entry.controller.signal)
      if (command.kind !== 'open' && command.kind !== 'close') {
        const captured = entry
        deadline = setTimeout(() => { this.abort(captured, 'query-timeout'); expired.abort() }, QUERY_DEADLINE_MS)
      }
      report = this.reporter(command, entry, emit)
      const work = this.dispatch(command, entry.controller.signal, report, retain, handle => { entry!.pivotOpenCreated = handle })
      const out = command.kind === 'open' || command.kind === 'close' ? await work : await awaitAbortable(work, command.kind === 'sort' || command.kind === 'filter' ? entry.controller.signal : expired.signal)
      dispatched = out
      const after = this.env.afterDispatch?.(command)
      if (after) {
        try { await awaitAbortable(Promise.resolve(after), expired.signal) }
        catch (cause) {
          // A landed view commit is irreversible. Deliver its actual current
          // outcome even if its instrumentation/publication wait expires.
          if (!(expired.signal.aborted && out.kind === 'complete' && out.result.kind === 'view')) throw cause
        }
      }
      report.close()
      const source = docId ? this.sessions.get(docId)?.source : undefined
      const status = source?.valueStatus?.()
      const conclude = (final: WorkerReply): WorkerReply => this.withReason(final.kind === 'complete' && status?.policy === 'cached' ? { ...final, diagnostics: [
        ...final.diagnostics.filter(d => d.code !== 'cached-value-policy'),
        ...(source?.openDiagnostics ?? []).filter(d => d.code !== 'cached-value-policy' && !final.diagnostics.some(existing => existing.code === d.code && existing.message === d.message)),
        { code: 'cached-value-policy', message: status.message! },
      ] } : final, entry!)
      const final = this.finalCheck(command, out, entry)
      // Of a read's replies, only a complete one carries the provider's result;
      // every other kind (cancelled, stale, error) is built by the kernel.
      if (final !== out || out.kind !== 'complete') emit(conclude(final), final.kind !== 'complete')
      // An open's reply walks against the document session it just installed.
      else await this.publish(command, out, conclude(out), command.kind === 'open' ? command.docId : docId, entry, emit, checked ? limit : undefined)
    } catch (cause) {
      if (entry?.controller.signal.aborted) {
        emit(this.withReason(reply(command as never, entry.owner as never, { kind: 'cancelled' }), entry), true)
        return
      }
      if (cause instanceof KeySetQuota) {
        emit(reply(command as never, capturedOwner(command) as never, { kind: 'quota', resource: 'memory', ...(cause.requiredBytes === undefined ? {} : { requiredBytes: cause.requiredBytes }), limitBytes: cause.limitBytes }), true)
        return
      }
      emit(errorReply(command, capturedOwner(command) as never, 'page-error', false, [{
        code: 'worker-exception', message: cause instanceof Error ? cause.message : String(cause),
      }]), true)
    } finally {
      ended = true
      for (const release of outgoing.splice(0)) release()
      clearTimeout(deadline)
      report?.close()
      if (entry?.controller.signal.aborted && dispatched?.kind === 'complete' && dispatched.result.kind === 'search' && dispatched.result.nextCursor) {
        entry.session?.releaseSearch(dispatched.result.nextCursor)
      }
      if (command.kind === 'pivotApply' && entry?.controller.signal.aborted) {
        entry.session?.cancelPivotApply(command.sheetId, command.pivot, command.revision)
      }
      if (command.kind === 'controlApply' && entry?.controller.signal.aborted) entry.session?.cancelControlApply(command.revision)
      if (command.kind === 'pivotOpen' && entry?.controller.signal.aborted && entry.pivotOpenCreated) {
        entry.session?.pivotReleaseHandle(command.sheetId, command.pivot, entry.pivotOpenCreated)
      }
      if (entry) {
        this.foreground.delete(entry.controller.signal)
        // Wake on every removal, not just a full drain: parked kernels wait on
        // the generation they found, and re-check it here.
        for (const wake of [...this.foregroundWaiters]) wake()
        this.inflight.delete(command.requestId)
        this.finished.set(command.requestId, entry.owner)
        if (this.finished.size > FINISHED_OWNERS_LIMIT) this.finished.delete(this.finished.keys().next().value as string)
      }
    }
  }
  /** Posts a provider result (spec §10.2): the one payload walker measures it
   * (stamped as `replyBytes`, the measure main charges, counted in it) and
   * collects its transferables in the same pass, its workspace admitted to the
   * document pool. While it walks, each checkpoint asks whether the outcome
   * would still be published (finalCheck: cancellation, owner, the committed
   * view rule) and stops it otherwise. The owner check runs once more after
   * the walk, immediately before posting. A walk the pool refuses posts a
   * typed retryable refusal and none of the result's data. A granted drawings
   * read (FC-T2, `grant`) keeps its semantics: a reply measuring more than the
   * grant is replaced by the payload-free quota refusal naming its size, and
   * one too large to measure now by the sizeless quota refusal. */
  private async publish(command: Exclude<WorkerCommand, { kind: 'cancel' }>, out: WorkerReply, answer: WorkerReply, docId: string | undefined, entry: InFlight,
    emit: (out: WorkerReply, control?: boolean, transfer?: ArrayBuffer[]) => void, grant?: number): Promise<void> {
    const published = () => this.finalCheck(command, out, entry) === out
    const workspace = docId === undefined ? undefined : this.sessions.get(docId)?.memory.charge()
    const injected = this.walkYield('reply')
    const budget = new CheckpointBudget(() => { if (!published()) throw new StopWalk() }, undefined, injected ? { yield: injected } : {}, 'reply')
    let delivered = false
    try {
      const sized = { ...answer, replyBytes: 0 }
      const run = walkPayload(sized, walkAdmission(workspace), budget)
      let outcome = run instanceof Promise ? await run : run
      // A sort/filter view has committed: its delta must be delivered (the
      // committed-delta rule). If the pool cannot admit the measuring
      // workspace, measure it without deduplication in constant workspace: an
      // over-estimate (shared parts counted at each occurrence), so main's
      // charge stays conservative.
      if (outcome.kind === 'refused' && (command.kind === 'sort' || command.kind === 'filter') && published()) {
        const again = walkPayload(sized, () => true, budget, { dedupe: false })
        outcome = again instanceof Promise ? await again : again
      }
      const final = this.finalCheck(command, out, entry)
      if (final !== out) { emit(this.withReason(final, entry), true); return }
      if (grant !== undefined) {
        const read = command as CommandOf<'read'>
        if (outcome.kind !== 'measured') { emit(replyLimitRefusal(read, undefined, grant), true); return }
        if (outcome.bytes > grant) { emit(replyLimitRefusal(read, outcome.bytes, grant), true); return }
      } else if (command.kind === 'controlApply' && outcome.kind === 'measured' && outcome.bytes > command.grantBytes) {
        emit(reply(command, capturedOwner(command), { kind: 'quota', resource: 'memory', requiredBytes: outcome.bytes, limitBytes: command.grantBytes }), true)
        return
      } else if (outcome.kind !== 'measured') {
        emit(errorReply(command, capturedOwner(command) as never, 'resource-limit', true, [{ code: 'reply-workspace', message: 'The reply could not be measured within the worker memory budget; retry' }]), true)
        return
      }
      if (outcome.kind !== 'measured') return
      sized.replyBytes = outcome.bytes
      emit(sized, false, outcome.transfer)
      delivered = true
    } finally {
      budget.dispose(); workspace?.release()
      // A staged pivot result is owned by the worker until its receiver sees
      // the reply. If publication is cancelled or its bounded walk refuses,
      // discard that unreachable candidate (and an unreachable newly-opened
      // handle) here rather than waiting for a later release/close.
      if (!delivered && (command.kind === 'pivotApply' || command.kind === 'pivotOpen')) {
        const result = out.kind === 'complete' ? out.result : undefined
        const session = this.sessions.get(command.docId)
        if (command.kind === 'pivotApply' && result?.kind === 'pivotApply') {
          session?.cancelPivotApply(command.sheetId, command.pivot, command.revision)
        } else if (command.kind === 'pivotOpen' && result?.kind === 'pivotOpen' && entry.pivotOpenCreated) {
          session?.pivotReleaseHandle(command.sheetId, command.pivot, entry.pivotOpenCreated)
        }
      }
      if (!delivered && command.kind === 'controlApply') this.sessions.get(command.docId)?.cancelControlApply(command.revision)
    }
  }
  /** The kernel's injected yield for a walk phase (tests), else undefined (the host's). */
  private walkYield(phase: string): (() => Promise<void>) | undefined {
    const injected = this.options.yield
    return injected ? () => injected(phase) : undefined
  }
  private abort(entry: InFlight, reason: CancelReason): void {
    if (entry.controller.signal.aborted) return
    entry.reason = reason
    entry.controller.abort(reason)
  }
  /** Progress publication guard (§10.4): only completed-batch counts, strictly
   * increasing, never after cancellation, after the terminal reply, outside the
   * bound epoch or once the captured view owner is superseded. */
  private reporter(command: Exclude<WorkerCommand, { kind: 'cancel' }>, entry: InFlight, emit: (out: WorkerReply) => void): Report & { close(): void } {
    let last = -1, open = true
    const report = ((completed: number, total: number) => {
      if (!open || entry.controller.signal.aborted || completed <= last || completed > total) return
      if (command.kind !== 'sort' && command.kind !== 'filter' && command.kind !== 'prepareColumns') return
      const session = entry.session
      if (!session || this.sessions.get(command.owner.docId) !== session || !session.isCurrent(command.owner)) return
      last = completed
      emit(reply(command, command.owner, { kind: 'progress', completed, total } as ReplyBody<typeof command.kind>))
    }) as Report & { close(): void }
    report.close = () => { open = false }
    return report
  }
  /** Cancelled replies carry the abort reason so the UI can say why. */
  private withReason(out: WorkerReply, entry: InFlight): WorkerReply {
    if (out.kind !== 'cancelled' || !entry.reason || out.diagnostics.length) return out
    return { ...out, diagnostics: [{ code: entry.reason, message: CANCEL_MESSAGES[entry.reason] }] }
  }
  /** Last ownership check, immediately before emission (§10.1): a completion is
   * never published for a cancelled request, a closed or replaced document epoch
   * or an owner a newer commit superseded. Sort/filter completions already
   * committed their view; they are withheld when their epoch is gone or a newer
   * commit replaced their delta (the client then learns the newer state). */
  private finalCheck(command: Exclude<WorkerCommand, { kind: 'cancel' }>, out: WorkerReply, entry: InFlight): WorkerReply {
    if (out.kind !== 'complete') return out
    const signal = entry.controller.signal
    const live = (docId: string) => entry.session !== undefined && !entry.session.isClosed && this.sessions.get(docId) === entry.session
    switch (command.kind) {
      case 'open':
        return this.sessions.has(command.docId) ? out : reply(command, { docId: command.docId }, { kind: 'cancelled' })
      case 'close':
        return out
      case 'pivotOpen': case 'pivotApply': case 'pivotCommit': case 'pivotFormulaStatus': case 'pivotRelease':
        // An installed commit is a fact the main thread must hear (T31 M-2): a late cancel never turns it into `cancelled`.
        if (signal.aborted && !(command.kind === 'pivotCommit' && out.result.kind === 'pivotCommit' && !('refused' in out.result))) return reply(command, { docId: command.docId }, { kind: 'cancelled' })
        return live(command.docId) ? out : errorReply(command, { docId: command.docId }, 'stale-source', false, [{ code: 'unknown-document', message: 'Document closed' }])
      case 'controlApply': case 'controlCommit': case 'controlCancel':
        if (signal.aborted && !(command.kind === 'controlCommit' && out.result.kind === 'controlCommit')) return reply(command, { docId: command.docId }, { kind: 'cancelled' })
        return live(command.docId) ? out : errorReply(command, { docId: command.docId }, 'stale-source', false, [{ code: 'unknown-document', message: 'Document closed' }])
      case 'sort':
      case 'filter': {
        // The command owner is superseded by its own commit; the committed
        // delta's owner must still be the sheet's current one, so a delta that a
        // newer commit replaced before emission is never published.
        const delta = out.result.kind === 'view' ? out.result.delta : undefined
        return live(command.owner.docId) && delta !== undefined && entry.session!.isCurrent(delta.owner)
          ? out : this.stale(command, command.owner)
      }
      case 'activateSheet': {
        if (signal.aborted) return reply(command, command.owner, { kind: 'cancelled' })
        return live(command.owner.docId) ? out : errorReply(command, command.owner, 'stale-source', false, [{ code: 'unknown-document', message: 'Document closed' }])
      }
      case 'prepareColumns':
      case 'viewport':
      case 'valueQuery': {
        if (signal.aborted) return reply(command, command.owner, { kind: 'cancelled' })
        return live(command.owner.docId) && entry.session!.isCurrent(command.owner) ? out : this.stale(command, command.owner)
      }
      case 'read': {
        // A read finishing after cancel, close, replacement or a newer commit is withheld (§10.1).
        if (signal.aborted) return reply(command, command.owner, { kind: 'cancelled' })
        if (command.query?.op === 'releaseScan' || command.query?.op === 'releaseSearch') return out
        return live(command.owner.docId) && entry.session!.isCurrent(command.owner)
          ? out : errorReply(command, command.owner, 'stale-source', true, [{ code: 'stale-owner', message: 'Command owner is not the current committed view' }])
      }
      case 'search': {
        if (signal.aborted) return reply(command, command.owner, { kind: 'cancelled' })
        return live(command.owner.docId) && workbookIndexKey(command.owner) === workbookIndexKey(entry.session!.workbookOwner())
          ? out : errorReply(command, command.owner, 'stale-source', true, [{ code: 'stale-owner', message: 'Workbook search owner changed' }])
      }
      default:
        return out
    }
  }

  private async dispatch(command: Exclude<WorkerCommand, { kind: 'cancel' }>, signal: AbortSignal, report: Report, retain: (release: () => void) => void, onPivotOpenCreated?: (handle: object) => void): Promise<WorkerReply> {
    switch (command.kind) {
      case 'open': return this.open(command, signal)
      case 'close': return this.close(command)
      case 'pivotOpen':
      case 'pivotApply':
      case 'pivotCommit':
      case 'pivotFormulaStatus':
      case 'pivotRelease': {
        const session = this.sessions.get(command.docId)
        const owner = { docId: command.docId }
        if (!session || session.isClosed) return errorReply(command as never, owner, 'stale-source', false, [{ code: 'unknown-document', message: 'Document is not open' }])
        if (!session.hasSheet(command.sheetId)) return errorReply(command as never, owner, 'stale-source', false, [{ code: 'unknown-sheet', message: `No sheet ${command.sheetId}` }])
        if (command.kind === 'pivotRelease') {
          for (const [requestId, other] of this.inflight) {
            const pending = other.command
            if (requestId !== command.requestId && (pending.kind === 'pivotOpen' || pending.kind === 'pivotApply')
              && pending.docId === command.docId && pending.sheetId === command.sheetId && pending.pivot === command.pivot) this.abort(other, 'superseded')
          }
        }
        let outcome
        switch (command.kind) {
          case 'pivotOpen': outcome = await session.pivotOpen(command.sheetId, command.pivot, command.grantBytes, signal, command.fitGrantBytes); if (outcome.kind === 'open' && outcome.created && outcome.handle) onPivotOpenCreated?.(outcome.handle); break
          case 'pivotApply': outcome = session.pivotApply(command.sheetId, command.pivot, command.baseRevision, command.revision, command.delta, command.grantBytes, command.fitGrantBytes); break
          case 'pivotCommit': outcome = await session.pivotCommit(command.sheetId, command.pivot, command.revision, signal); break
          case 'pivotFormulaStatus': {
            const status = await session.pivotFormulaStatus(signal)
            if (signal.aborted) return reply(command, owner, { kind: 'cancelled' } as never)
            return reply(command, owner, { kind: 'complete', result: { kind: 'pivotFormulaStatus', ...(status === undefined ? {} : { hasFormulaCellsOutsidePivots: status }) } } as never)
          }
          case 'pivotRelease': outcome = session.pivotRelease(command.sheetId, command.pivot); break
        }
        if (outcome.kind === 'cancelled') return reply(command as never, owner, { kind: 'cancelled' } as never)
        if (outcome.kind === 'quota') return reply(command as never, owner, { kind: 'quota', resource: 'memory', limitBytes: outcome.limitBytes, ...(outcome.requiredBytes === undefined ? {} : { requiredBytes: outcome.requiredBytes }) } as never)
        if (outcome.kind === 'refused') return errorReply(command as never, owner, 'operation-refused', false, [{ code: outcome.feature, message: outcome.message }])
        const result = outcome.kind === 'open' ? { kind: 'pivotOpen', revision: outcome.revision, def: outcome.def, menu: outcome.menu, ...(outcome.cells ? { cells: outcome.cells } : {}) }
          : outcome.kind === 'apply' ? { kind: 'pivotApply', revision: outcome.revision, ...(outcome.notice ? { notice: outcome.notice } : {}), ...(outcome.atSaved ? { atSaved: true } : {}), def: outcome.def, menu: outcome.menu, rects: outcome.rects, protectedRects: outcome.protectedRects, overlayExtent: outcome.overlayExtent, merges: outcome.merges, usedRows: outcome.usedRows, usedCols: outcome.usedCols, charts: outcome.charts, ...(outcome.cells ? { cells: outcome.cells } : {}) }
          : outcome.kind === 'commit' ? { kind: 'pivotCommit', revision: outcome.revision, valueGen: outcome.valueGen, ...(outcome.hasFormulaCellsOutsidePivots === undefined ? {} : { hasFormulaCellsOutsidePivots: outcome.hasFormulaCellsOutsidePivots }) }
          : outcome.kind === 'stale' ? (command.kind === 'pivotCommit' ? { kind: 'pivotCommit', refused: 'stale' } : undefined)
          : { kind: 'pivotRelease', released: outcome.released, ...(outcome.valueGen === undefined ? {} : { valueGen: outcome.valueGen }) }
        if (!result) return errorReply(command as never, owner, 'stale-source', true, [{ code: 'pivot-revision-stale', message: 'The pivot revision is stale.' }])
        return reply(command as never, owner, { kind: 'complete', result } as never)
      }
      case 'controlApply': case 'controlCommit': case 'controlCancel': {
        const session = this.sessions.get(command.docId), owner = { docId: command.docId }
        if (!session || session.isClosed) return errorReply(command as never, owner, 'stale-source', false, [{ code: 'unknown-document', message: 'Document is not open' }])
        const outcome = command.kind === 'controlApply'
          ? await session.controlApply(command.revision, command.grantBytes, command.selection, command.targets, signal)
          : command.kind === 'controlCommit' ? session.controlCommit(command.revision, signal) : { kind: 'controlCancel' as const, cancelled: session.cancelControlApply(command.revision) }
        if (outcome.kind === 'cancelled') return reply(command as never, owner, { kind: 'cancelled' } as never)
        if (outcome.kind === 'quota') return reply(command as never, owner, { kind: 'quota', resource: 'memory', limitBytes: outcome.limitBytes, requiredBytes: outcome.requiredBytes } as never)
        if (outcome.kind === 'refused') return errorReply(command as never, owner, 'operation-refused', false, [{ code: outcome.feature, message: outcome.message }])
        if (outcome.kind === 'stale') return errorReply(command as never, owner, 'stale-source', true, [{ code: 'pivot-control-revision-stale', message: 'The linked-control revision is stale.' }])
        return reply(command as never, owner, { kind: 'complete', result: outcome } as never)
      }
      case 'activateSheet': {
        // Activation selects resident state; it publishes nothing that depends on
        // view generations, so the document owner is the relevant check. An
        // evicted view (S4.3) is rebuilt under its unchanged identity first, and
        // the active sheet switches only once that succeeded: a refused rebuild
        // leaves the previous (resident, protected) sheet active.
        const session = this.sessions.get(command.owner.docId)
        if (!session || session.isClosed) return errorReply(command, command.owner, 'stale-source', false, [{ code: 'unknown-document', message: 'Document is not open' }])
        if (!session.hasSheet(command.sheetId)) return errorReply(command, command.owner, 'stale-source', false, [{ code: 'unknown-sheet', message: `No sheet ${command.sheetId}` }])
        const resident = await session.ensureView(command.sheetId, signal)
        switch (resident.kind) {
          case 'resident':
            if (session.isClosed) return errorReply(command, command.owner, 'stale-source', false, [{ code: 'unknown-document', message: 'Document closed' }])
            // Ruling S3-AK: a changed pivot on another sheet keeps its session and overlay (only saved views are released).
            session.releasePivotsExcept(command.sheetId, true)
            for (const other of this.inflight.values()) if ((other.kind === 'pivotOpen' || other.kind === 'pivotApply')
              && other.command.kind !== 'cancel' && 'sheetId' in other.command && other.command.sheetId !== command.sheetId
              && other.owner.docId === command.owner.docId) this.abort(other, 'superseded')
            session.activate(command.sheetId)
            return reply(command, command.owner, { kind: 'complete', result: { kind: 'activateSheet', sheetId: command.sheetId, layout: session.layout(command.sheetId) } }, resident.diagnostics ?? [])
          case 'cancelled': return reply(command, command.owner, { kind: 'cancelled' })
          case 'stale': return errorReply(command, command.owner, 'stale-source', true, [{ code: 'view-rebuild-stale', message: 'The sheet view changed while it was being rebuilt' }])
          case 'incomplete': return reply(command, command.owner, { kind: 'incomplete', missing: resident.missing })
          case 'quota': return reply(command, command.owner, { kind: 'quota', resource: 'memory', limitBytes: resident.limitBytes, requiredBytes: resident.requiredBytes })
          case 'error': return errorReply(command, command.owner, resident.error.code === 'operation-refused' ? 'page-error' : resident.error.code, resident.error.retryable, [{ code: 'view-rebuild-failed', message: resident.error.message }])
        }
      }
      case 'prepareColumns': {
        const session = this.current(command.owner)
        if (!session) return this.stale(command, command.owner)
        if (!isUint16Array(command.cols)) {
          return errorReply(command, command.owner, 'invalid-coordinate', false, [{ code: 'invalid-columns', message: 'cols must be a Uint16Array of column indexes' }])
        }
        // The zero-batch acknowledgment comes from the session once this batch is
        // admitted past the serialized preparation queue, never while queued.
        const outcome = await session.prepareColumns(command.owner, [...command.cols], signal, { progress: report })
        if (outcome.kind === 'resource-limit') return errorReply(command, command.owner, 'resource-limit', false, [{ code: 'prepare-batch-limit', message: outcome.message }])
        if (outcome.kind !== 'complete') return this.failed(command, command.owner, outcome)
        // Last check before emission: never complete for a cancelled request or
        // an owner that a newer commit (or close) superseded meanwhile.
        if (signal.aborted) return reply(command, command.owner, { kind: 'cancelled' })
        if (!session.isCurrent(command.owner)) return this.stale(command, command.owner)
        // The command buffer arrived as the worker's own; reply with a fresh copy
        // so a resident list is never detached by the outgoing transfer.
        const cols = command.cols.slice()
        this.accounting.copy(cols.byteLength)
        return reply(command, command.owner, { kind: 'complete', result: { kind: 'prepareColumns', cols } })
      }
      case 'sort':
      case 'filter': {
        const session = this.current(command.owner)
        if (!session) return this.stale(command, command.owner)
        report(0, VIEW_OPERATION_STAGES)
        const hooks = { progress: report }
        let shipped: string[] = []
        const incoming = session.memory.charge()
        let outcome: OperationOutcome
        try {
          if (command.kind === 'filter' && command.keySets?.length) {
            // Key accounting through the one payload walker: checkpointed
            // (cancellation, owner), admitted to the pool, awaited (spec §10.2).
            const live = () => {
              if (signal.aborted) throw new DOMException('Filter cancelled', 'AbortError')
              if (!this.current(command.owner)) throw new StopWalk()
            }
            // One budget for both passes: their work is one operation's.
            const injected = this.walkYield('query')
            const pass = new CheckpointBudget(live, undefined, injected ? { yield: injected } : {}, 'query')
            try {
              const bytes = await this.keyBytes(session, command.keySets, pass)
              if (bytes === 'stale') return this.stale(command, command.owner)
              if (bytes === undefined || !incoming.set(bytes)) throw new KeySetQuota(bytes, session.memory.limitBytes)
              const installed = await this.installKeys(command.owner.docId, command.keySets, pass)
              if (installed === 'stale') return this.stale(command, command.owner)
              shipped = installed
            } finally { pass.dispose() }
          }
          outcome = command.kind === 'sort'
            ? await session.sort(command.owner, command.spec, signal, hooks)
            : await session.filter(command.owner, command.spec, command.nowMs, signal, hooks)
        } finally { this.removeKeys(command.owner.docId, shipped); incoming.release() }
        if (outcome.kind === 'committed') {
          return reply(command, command.owner, { kind: 'complete', result: { kind: 'view', delta: this.delta(outcome.view) } } as ReplyBody<typeof command.kind>)
        }
        if (outcome.kind === 'refused') return refusalReply(command, command.owner, outcome.refusal, refusalDiagnostics(outcome.refusal))
        return this.failed(command, command.owner, outcome)
      }
      case 'valueQuery': {
        const session = this.current(command.owner)
        if (!session) return this.stale(command, command.owner)
        const page = await session.valueQuery(command.owner, command.query, signal)
        if ('kind' in page) {
          return page.kind === 'cancelled' ? reply(command, command.owner, { kind: 'cancelled' }) : this.stale(command, command.owner)
        }
        if (signal.aborted) return reply(command, command.owner, { kind: 'cancelled' })
        if (!session.isCurrent(command.owner)) return this.stale(command, command.owner)
        return reply(command, command.owner, { kind: 'complete', result: { kind: 'valueQuery', page } })
      }
      case 'read': {
        if (command.query?.op === 'releaseScan' || command.query?.op === 'releaseSearch') {
          // Cleanup is document-owned: it must succeed after a newer commit too.
          const session = this.sessions.get(command.owner.docId)
          const released = command.query.op === 'releaseScan' ? session?.releaseScan(command.query.cursor) ?? false : session?.releaseSearch(command.query.cursor) ?? false
          return reply(command, command.owner, { kind: 'complete', result: { kind: 'read', result: { op: command.query.op, released } } })
        }
        const session = this.current(command.owner)
        if (!session) return errorReply(command, command.owner, 'stale-source', true, [{ code: 'stale-owner', message: 'Command owner is not the current committed view' }])
        const out = await session.read(command.owner, command.query, signal, retain, command.query.op === 'sparklines' || command.query.op === 'regionStyles' || command.query.op === 'pivotDisplay' || command.query.op === 'conditionalFormatting' ? replyLimitEnvelope(command) : undefined)
        if ('kind' in out) {
          return out.kind === 'cancelled' ? reply(command, command.owner, { kind: 'cancelled' })
            : errorReply(command, command.owner, 'stale-source', true, [{ code: 'stale-owner', message: 'Command owner is not the current committed view' }])
        }
        return reply(command, command.owner, { kind: 'complete', result: { kind: 'read', result: out } })
      }
      case 'viewport': {
        const session = this.current(command.owner)
        if (!session) return this.stale(command, command.owner)
        const out = await session.viewport(command.owner, command.window, signal, command.scope)
        return 'result' in out ? reply(command, command.owner, { kind: 'complete', result: out.result }, out.diagnostics) : this.failed(command, command.owner, out)
      }
      case 'search': {
        const session = this.sessions.get(command.owner.docId)
        if (!session) return errorReply(command, command.owner, 'stale-source', false)
        const out = await session.search(command.owner, command.query, command.cursor, signal)
        if ('kind' in out) return this.failed(command, command.owner, out)
        return reply(command, command.owner, { kind: 'complete', result: { kind: 'search', items: out.hits, unavailableCount: out.unavailableCount, page: out, ...(out.cursor ? { nextCursor: out.cursor } : {}) } })
      }
      default: {
        // Unknown kinds (malformed or newer clients) get a typed error, never undefined.
        const unknown = command as unknown as { kind: unknown; requestId: string; owner?: WorkerOwner; docId?: unknown }
        const owner = unknown.owner ?? { docId: typeof unknown.docId === 'string' ? unknown.docId : '' }
        return errorReply(unknown as never, owner as never, 'unsupported', false, [{ code: 'unknown-command', message: `Unknown command kind ${String(unknown.kind)}` }])
      }
    }
  }

  private async open(command: CommandOf<'open'>, signal: AbortSignal): Promise<WorkerReply> {
    const owner = { docId: command.docId }
    if (typeof command.docId !== 'string' || !command.docId) return errorReply(command, owner, 'invalid-cursor', false, [{ code: 'invalid-document-id', message: 'docId must be a nonempty string' }])
    if (this.sessions.has(command.docId) || this.opening.has(command.docId)) {
      return errorReply(command, owner, 'unsupported', false, [{ code: 'duplicate-document', message: 'docId is already open or opening' }])
    }
    if (this.env.host === 'in-thread' && command.source?.kind === 'paged') {
      // No-worker mode admits small documents only; large paged sources need the
      // resident worker and its page storage (spec §§4.2, 10.2).
      return errorReply(command, owner, 'unsupported', false, [{ code: 'worker-required', message: 'Large paged sources require the resident viewer worker' }])
    }
    // The opening owner is tracked so close (or cancel) can abandon it: an open
    // that finishes after close releases its source and never installs a session.
    this.opening.add(command.docId)
    let source: WorkbookSource
    try {
      const region = typeof command.region === 'string' ? regionOption(command.region) : 'en-US'
      source = await this.openSource(command.source, command.docId, signal, command.profile, region === 'en-US' ? undefined : region)
    } catch (cause) {
      if (signal.aborted) return reply(command, owner, { kind: 'cancelled' })
      // Typed refusals (admission limits, storage, quota) reply with their code;
      // nothing is opened and no blank document is published.
      const code = (cause as { code?: unknown } | null)?.code
      if (cause instanceof OpenRefusal || (typeof code === 'string' && OPEN_FAILURE_CODES.has(code))) {
        const typed = String(code)
        return errorReply(command, owner, typed, typed === 'storage-error' || typed === 'quota', [{ code: 'open-refused', message: (cause as Error).message }])
      }
      throw cause
    } finally {
      this.opening.delete(command.docId)
    }
    if (signal.aborted) { await source.release(); return reply(command, owner, { kind: 'cancelled' }) }
    let session: DocumentSession
    const evaluator = !this.options.filterEvaluator && this.pagedSources.has(source)
      ? { filterEvaluator: createWorkerFilterEvaluator(stamp => this.keysFor(stamp.docId), source.formatting?.()) } : {}
    try {
      session = new DocumentSession(command.docId, source, { ...this.options, ...evaluator, waitForForeground: signal => this.waitForForeground(signal), profile: command.profile, epoch: ++this.epochs })
    } catch (cause) {
      // Ownership never transferred: release what open acquired.
      await source.release()
      // S13.4: binding the document pool refuses typed when it cannot hold the
      // source's construction charges or memory-held pages (spec §12.4).
      if ((cause as { reason?: unknown } | null)?.reason === 'memory-budget') {
        return errorReply(command, owner, 'resource-limit', false, [{ code: 'import-memory-budget', message: (cause as Error).message }])
      }
      throw cause
    }
    this.sessions.set(command.docId, session)
    this.stats.opens++
    const formatting = source.formatting?.()
    return reply(command, owner, { kind: 'complete', result: { kind: 'open', valuePolicy: source.valuePolicy, sheets: source.sheets,
      ...(source.macros ? { macros: source.macros } : {}),
      ...(formatting ? { formatting } : {}) } }, source.openDiagnostics ?? [])
  }
  /** Open is the only place source bytes are read or parsed. A blob is copied
   * into worker memory exactly once (accounted), parsed, then dropped. */
  private async openSource(handle: SourceHandle, docId: string, signal: AbortSignal, profile: ProfileId = 'D', region?: string): Promise<WorkbookSource> {
    if (this.env.openSource) return this.env.openSource(handle, docId, signal)
    switch (handle.kind) {
      case 'object': return createObjectWorkbookSource(handle.document, docId)
      case 'blob': {
        let openDiagnostics: WorkerDiagnostic[] = []
        if (this.env.admitBlobs !== false && this.env.host !== 'in-thread') {
          // Admission reads only the central directory and (for object
          // candidates) one bounded verification pass; a paged decision never
          // copies the blob into worker memory (S1.2).
          const { openLargeBlob } = await import('./viewerLargeSource')
          // The progressive import is background work: it parks at its source
          // reads while foreground commands run, a bounded wait each time (§10.2).
          const routed = await openLargeBlob(handle.blob, docId, { profile, ...(region ? { region } : {}), signal, limits: this.env.importLimits, storage: this.env.pageStorage, beforeRead: importSignal => this.waitForForeground(importSignal) })
          if (routed.kind === 'paged') { this.pagedSources.add(routed.source); return routed.source }
          if (routed.kind === 'refuse') throw new OpenRefusal(routed.code, routed.message)
          openDiagnostics = routed.diagnostics
        }
        this.stats.sourceReads++
        const bytes = await handle.blob.arrayBuffer()
        this.accounting.copy(bytes.byteLength)
        this.stats.parses++
        const source = createObjectWorkbookSource(await this.env.parse(new Uint8Array(bytes), region), docId)
        return openDiagnostics.length ? { ...source, openDiagnostics: [...(source.openDiagnostics ?? []), ...openDiagnostics] } : source
      }
      default: throw new RangeError('Paged source handles are delivered by S1.2')
    }
  }
  private async close(command: CommandOf<'close'>): Promise<WorkerReply> {
    const owner = { docId: command.docId }
    // Abort first, including a pending open of this docId, before deciding.
    let abandonedOpen = false
    for (const [requestId, entry] of this.inflight) {
      if (requestId === command.requestId || entry.owner.docId !== command.docId) continue
      if (entry.kind === 'open') abandonedOpen = true
      this.abort(entry, 'document-closed')
    }
    const session = this.sessions.get(command.docId)
    if (!session) {
      return abandonedOpen
        ? reply(command, owner, { kind: 'complete', result: { kind: 'close' } })
        : errorReply(command, owner, 'stale-source', false, [{ code: 'unknown-document', message: 'Document is not open' }])
    }
    this.sessions.delete(command.docId)
    await session.release()
    return reply(command, owner, { kind: 'complete', result: { kind: 'close' } })
  }
  /** Acknowledges cancellation of an in-flight request immediately; the target
   * stops at its next cooperative check and finishes with its own cancelled
   * reply (reason `cancel-requested`), or with its commit if it already landed. */
  private cancel(command: CommandOf<'cancel'>): WorkerReply {
    const target = this.inflight.get(command.targetRequestId)
    if (!target) {
      // Defined outcome for a target that already finished (its reply may still
      // be queued): an error carrying the target's owner. A target this worker
      // never saw has no owner; the reply then uses the document-less owner.
      const done = this.finished.get(command.targetRequestId)
      return done
        ? errorReply(command, done, 'stale-source', false, [{ code: 'target-finished', message: 'The target request already finished' }])
        : errorReply(command, { docId: '' }, 'stale-source', false, [{ code: 'unknown-request', message: 'No such request' }])
    }
    this.abort(target, 'cancel-requested')
    return reply(command, target.owner, { kind: 'cancelled' })
  }
  /** Installs well-formed shipped keys for one filter command; returns their ids. */
  /** queryPayloadBytes of filter keys through the one walker, admitted to the
   * session pool: undefined when the pool refused the workspace, 'stale' when
   * the command owner changed during the walk. */
  private async keyBytes(session: DocumentSession, value: unknown, pass: CheckpointBudget): Promise<number | undefined | 'stale'> {
    try {
      const accounted = accountQueryBytes(value, session.memory.limitBytes, () => {}, session.memory, undefined, pass)
      return accounted instanceof Promise ? await accounted : accounted
    } catch (cause) {
      if (cause instanceof StopWalk) return 'stale'
      throw cause
    }
  }
  private async installKeys(docId: string, keySets: readonly FilterKeySet[] | undefined, pass: CheckpointBudget): Promise<string[] | 'stale'> {
    if (!Array.isArray(keySets) || !keySets.length) return []
    let map = this.keySets.get(docId)
    if (!map) this.keySets.set(docId, map = new Map())
    const installed: string[] = []
    try {
      for (const set of keySets) {
        const run = set?.run
        if (typeof set?.refId !== 'string' || typeof set.scope !== 'string' || !run || !Number.isSafeInteger(run.count) || run.count < 0
          || !isTyped(run.kinds, 'Uint8Array') || !isTyped(run.numbers, 'Float64Array') || !Array.isArray(run.texts)
          || run.kinds.length < run.count || run.numbers.length < run.count || run.texts.length < run.count) continue
        if (installed.includes(set.refId)) continue
        const held = map.get(set.refId)
        // A committed ref is immutable: a second holder shares the installed keys.
        if (held) held.holders++
        else {
          const session = this.sessions.get(docId)!
          const bytes = await this.keyBytes(session, set, pass)
          if (bytes === 'stale') { this.removeKeys(docId, installed); return 'stale' }
          // The walk may have paused: re-read the map, where another install
          // of this ref may have landed meanwhile.
          map = this.keySets.get(docId) ?? new Map()
          this.keySets.set(docId, map)
          const raced = map.get(set.refId)
          if (raced) raced.holders++
          else {
            const charge = session.memory.charge()
            if (bytes === undefined || !charge.set(bytes)) { charge.release(); throw new KeySetQuota(bytes, session.memory.limitBytes) }
            map.set(set.refId, { set, holders: 1, charge })
          }
        }
        installed.push(set.refId)
      }
      return installed
    } catch (cause) { this.removeKeys(docId, installed); throw cause }
  }
  private removeKeys(docId: string, refIds: readonly string[]): void {
    const map = this.keySets.get(docId)
    if (!map) return
    for (const refId of refIds) {
      const held = map.get(refId)
      if (held && --held.holders <= 0) { held.charge.release(); map.delete(refId) }
    }
    if (!map.size) this.keySets.delete(docId)
  }
  private keysFor(docId: string): ReadonlyMap<string, FilterKeySet> {
    const map = this.keySets.get(docId)
    return new Map([...map?.entries() ?? []].map(([refId, held]) => [refId, held.set]))
  }
  private current(owner: CacheIdentity): DocumentSession | undefined {
    const session = this.sessions.get(owner.docId)
    return session && session.isCurrent(owner) ? session : undefined
  }
  private stale<K extends 'prepareColumns' | 'sort' | 'filter' | 'valueQuery' | 'viewport'>(command: CommandOf<K>, owner: CacheIdentity): WorkerReply<K> {
    return errorReply(command, owner as WorkerCommandOwner<K>, 'stale-source', true, [{ code: 'stale-owner', message: 'Command owner is not the current committed view' }])
  }
  private failed<K extends 'prepareColumns' | 'sort' | 'filter' | 'viewport' | 'search'>(
    command: CommandOf<K>, owner: WorkerCommandOwner<K>,
    outcome: Exclude<OperationOutcome, { kind: 'committed' | 'refused' }> | Exclude<PrepareOutcome, { kind: 'complete' | 'resource-limit' }>,
  ): WorkerReply<K> {
    const own = owner as WorkerCommandOwner<K>
    switch (outcome.kind) {
      case 'stale': return errorReply(command, own, 'stale-source', true, [{ code: 'stale-owner', message: 'Command owner is not current' }])
      case 'cancelled': return reply(command, own, { kind: 'cancelled' } as unknown as ReplyBody<K>)
      case 'incomplete':
        return reply(command, own, { kind: 'incomplete', missing: outcome.missing } as unknown as ReplyBody<K>,
          'diagnostics' in outcome ? outcome.diagnostics ?? [] : [])
      case 'quota': return reply(command, own, {
        kind: 'quota', resource: 'memory', limitBytes: outcome.limitBytes, requiredBytes: outcome.requiredBytes,
      } as unknown as ReplyBody<K>, 'diagnostics' in outcome ? outcome.diagnostics ?? [] : [])
      case 'error': return errorReply(command, own, outcome.error.code === 'operation-refused' ? 'page-error' : outcome.error.code, outcome.error.retryable, [{ code: 'source-error', message: outcome.error.message }])
    }
  }
  /** Deep copy of plain wire data: every typed array becomes an accounted copy,
   * so a later transfer can never detach resident state (e.g. selection rows). */
  private wireCopy<T>(value: T): T {
    if (ArrayBuffer.isView(value)) {
      const copy = (value as unknown as Uint8Array).slice()
      this.accounting.copy(copy.byteLength)
      return copy as unknown as T
    }
    if (Array.isArray(value)) return value.map(entry => this.wireCopy(entry)) as unknown as T
    if (typeof value === 'object' && value !== null) {
      const out: Record<string, unknown> = {}
      for (const [key, entry] of Object.entries(value)) out[key] = this.wireCopy(entry)
      return out as T
    }
    return value
  }
  /** Compact transferable delta. Resident order/mask buffers stay with the
   * session; the delta carries accounted copies that are then transferred.
   * Wire conventions: `metrics` are SOURCE-space dimension overlays (immutable
   * source dimensions; the client projects them through `bands`, as
   * createSheetMetrics does); `visibility` lists display slots outside every
   * bitset as visible; `counts.total` is the logical row axis (1,048,576), not a
   * filter range, and `counts.visible` its visible display slots. S9.1 record
   * counts ("N of M records") need a body/filter-range total, which the frozen
   * ViewCommitDelta has no field for: that is a reviewed additive contract
   * change for S9.1, deliberately not made here. */
  private delta(view: CommittedView): ViewCommitDelta {
    const bands = view.order.bands.map(band => {
      const sourceAtOffset = band.sourceAtOffset.slice()
      const displayOffsetOfSource = band.displayOffsetOfSource.slice()
      this.accounting.copy(sourceAtOffset.byteLength)
      this.accounting.copy(displayOffsetOfSource.byteLength)
      return { r0: band.r0, r1: band.r1, sourceAtOffset, displayOffsetOfSource }
    })
    return {
      bands,
      visibility: displayBitsetsFromVisibility(view.visibility, this.accounting),
      metrics: { rows: view.geometry.rowOverrides.map(i => ({ ...i })), cols: view.geometry.colOverrides.map(i => ({ ...i })) },
      counts: { visible: view.visibility.rank(view.visibility.logicalCount), total: MAX_ROWS },
      selection: this.wireCopy(view.selection),
      owner: view.identity,
      workbookOwner: view.workbookOwner,
    }
  }
}
/** Realm-independent typed-array tag check (commands are structured clones). */
const isTyped = (value: unknown, tag: 'Uint8Array' | 'Float64Array'): boolean => Object.prototype.toString.call(value) === `[object ${tag}]`
function refusalDiagnostics(refusal: OperationRefusal): WorkerDiagnostic[] {
  const message = 'message' in refusal ? refusal.message : `Operation refused: ${refusal.reason}`
  return [{ code: `refused-${refusal.reason}`, message }]
}

/** In-process port with real worker message semantics: commands and replies are
 * structured-cloned and their transfer lists detach the sender's buffers. */
export interface InProcessPort {
  postMessage(message: unknown, transfer: Transferable[]): void
  addEventListener(type: 'message', listener: (event: { data: unknown }) => void): void
  removeEventListener(type: 'message', listener: (event: { data: unknown }) => void): void
  /** Resolves once every command posted so far has finished. */
  idle(): Promise<void>
}
export function connectInProcess(kernel: ViewerKernel): InProcessPort {
  const listeners = new Set<(event: { data: unknown }) => void>()
  const pending = new Set<Promise<void>>()
  return {
    postMessage(message, transfer) {
      const command = structuredClone(message, { transfer: transfer as ArrayBuffer[] }) as WorkerCommand
      const task = kernel.handle(command, (out, replyTransfer) => {
        const data = structuredClone(out, { transfer: replyTransfer })
        for (const listener of listeners) listener({ data })
      })
      pending.add(task)
      void task.finally(() => pending.delete(task))
    },
    addEventListener(_type, listener) { listeners.add(listener) },
    removeEventListener(_type, listener) { listeners.delete(listener) },
    async idle() { while (pending.size) await Promise.all([...pending]) },
  }
}
/** No-worker fallback for small admitted documents: the same resident kernel
 * and chunked cooperative kernels on the calling thread, behind the same
 * message semantics as a worker. Paged sources are refused (worker-required). */
export function createInThreadPort(env: Omit<ViewerKernelEnv, 'host'>, options: SessionOptions = {}): InProcessPort {
  return connectInProcess(new ViewerKernel({ ...env, host: 'in-thread' }, options))
}
