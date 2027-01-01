/**
 * On-demand formatted display-text lane for filter evaluation (plan S8.1; spec
 * §7 "Which values a condition evaluates", §12.4).
 *
 * Only a text condition on a text/mixed column reads the formatted display text
 * of numeric/date/boolean cells; classification, number/date conditions and
 * value lists use raw values. So the lane is built only for such a rule, once
 * per (source stamp, style owner, column, body band), and reused by later rules
 * and applies while both owners are unchanged. A lane of a dead valueGen or
 * style owner is dropped on the next request for that sheet.
 *
 * Storage is one Uint32 dictionary id per body row plus each unique display
 * string, charged like a prepared column (PREPARED_COLUMN_OVERHEAD and
 * PREPARED_STRING_OVERHEAD). Every byte is admitted through a budget before it
 * is allocated and released when the lane is dropped:
 * - worker: the session's prepared-column budget, the SAME counter as the sort
 *   and filter prepared columns (passed per request). The session evicts across
 *   both kinds by recency and evicts a lane through its retain callback; this
 *   cache never evicts on its behalf. A retained lane's bytes move onto its
 *   pool entry, which uncharges them. The running prepare batch's raw staging
 *   counts in the same admission and evicts idle lanes before it grows, so
 *   staging, retained and leased lanes never overlap past the budget.
 *   Session close keeps a leased lane (and a lane still building) charged
 *   until its reader or build ends.
 * - main thread / standalone: a budget given to the constructor (the controls
 *   caches' main-ledger share), or a local ledger of `limitBytes`. This cache
 *   then evicts its own unleased least-recently-used lanes before refusing.
 * Refusal is ValueIndexError('quota'). A lane an evaluation reads is leased and
 * never evicted for room.
 */
import type { ColumnRule } from '../xlsx/view/contracts'
import { shownNumber, shownNumberText, type ColumnClassification } from '../xlsx/view/filter'
import { ValueIndexError } from '../xlsx/view/valueRuns'
import { PREPARED_BUDGETS, PREPARED_COLUMN_OVERHEAD, PREPARED_STRING_OVERHEAD } from './viewerSession'
import type { FormatAllocation } from '../xlsx/formula/format'
import { withFormatWorkspace, type FormatBudget } from '../xlsx/view/formatWorkspace'

/** Bytes per body row: the Uint32 dictionary id (0 = no display text). */
export const DISPLAY_LANE_SLOT_BYTES = 4

/** `only`: a lane that keeps a cell's text only when it is one of these, from
 * `shownNumberTexts`. Such a lane costs its row slots and those few strings. */
export interface DisplayLaneKey { docId: string; sheetId: string; valueGen: number; styleOwner: object; col: number; r0: number; r1: number; only?: readonly string[] }
/** Formatted text by body offset (row - r0); undefined for text/blank/error cells. */
export interface DisplayTextLane { readonly bytes: number; text(offset: number): string | undefined }
export interface DisplayLaneSink {
  add(offset: number, text: string): void
  /** Synchronous builders and add() overlap under the lane's aggregate budget. */
  format<T>(run: (allocation: FormatAllocation) => T): T
}
/** Byte admission: `reserve` throws ValueIndexError('quota') and changes nothing
 * when the bytes cannot fit. A budget that also bounds dense lanes by count
 * (the worker's prepared maxColumns) takes one slot per build before any byte,
 * kept by the retained lane; `releaseSlot` returns an unretained build's slot. */
export interface DisplayLaneBudget {
  reserve(bytes: number): void
  release(bytes: number): void
  acquireSlot?(): void
  releaseSlot?(): void
}
/** A retained outer-pool entry; `pin` shields it from eviction while leased. */
export interface DisplayLanePoolEntry { release(): void; pin?(): () => void }
/** Retains a completed lane under `key` and takes over the charge of its
 * reserved bytes; onRelease runs when the owner evicts it or closes. */
export type DisplayLaneRetain = (key: string, bytes: number, onRelease: () => void) => DisplayLanePoolEntry | null
/** A lane in use by one evaluation: it is not evicted for room until released. */
export interface DisplayLaneLease { readonly lane: DisplayTextLane; release(): void }
export interface DisplayLaneAdmission {
  /** The session's shared prepared-column budget; the session owns eviction. */
  budget?: DisplayLaneBudget
  retain?: DisplayLaneRetain
  /** Transient builders use the aggregate worker pool, outside retained lanes. */
  workspace?: FormatBudget
}

/** Spec §7: only text conditions read display text, and only of non-text cells
 * in a text/mixed column (a text condition never matches a number elsewhere). */
export function needsDisplayText(rule: ColumnRule, classification: ColumnClassification): boolean {
  return classification.kind === 'text' && readsText(rule)
}
function readsText(rule: ColumnRule): boolean {
  return rule.kind === 'text' || (rule.kind === 'compound' && (readsText(rule.first) || readsText(rule.second)))
}

/** The operands, as `shownNumberText`, that the Equals and Does Not Equal
 * number conditions of a rule look for among the number cells of its column,
 * sorted; empty when the rule has no such condition or the column has no
 * number cell. */
export function shownNumberTexts(rule: ColumnRule, classification: ColumnClassification): string[] {
  if (classification.kind === 'loading' || classification.kind === 'empty' || !classification.hasNumeric) return []
  const texts = new Set<string>()
  for (const part of rule.kind === 'compound' ? [rule.first, rule.second] : [rule])
    if (part.kind === 'number' && (part.op === 'eq' || part.op === 'neq') && Number.isFinite(part.first)) texts.add(shownNumberText(part.first))
  return [...texts].sort()
}
/** The lane a rule reads. `fill` says whether to build one. `pick` maps a
 * cell's formatted text to what the lane stores: the whole text for a text
 * rule, or for a number-only rule the operand the text reads as, in its one
 * canonical spelling, so that such a lane holds at most two strings. */
export function displayDemand(rule: ColumnRule, classification: ColumnClassification): { fill: boolean; only?: readonly string[]; pick(text: string): string | undefined } {
  if (needsDisplayText(rule, classification)) return { fill: true, pick: text => text }
  const only = shownNumberTexts(rule, classification)
  if (!only.length) return { fill: false, pick: () => undefined }
  const operands = new Map(only.map(text => [Number(text), text]))
  return { fill: true, only, pick: text => { const shown = shownNumber(text); return shown === undefined ? undefined : operands.get(shown) } }
}

interface Entry {
  key: DisplayLaneKey
  lane: DisplayTextLane
  bytes: number
  pins: number
  budget: DisplayLaneBudget
  pooled?: DisplayLanePoolEntry
  /** Dropped from lookup while leased: still charged until the last lease ends. */
  retired: boolean
}

/** A fixed-size ledger for standalone use (tests, embedders without a budget). */
function localBudget(limitBytes: number): DisplayLaneBudget {
  let used = 0
  return {
    reserve(bytes) {
      if (used + bytes > limitBytes) {
        throw new ValueIndexError('quota', `Formatted display text needs more than the ${limitBytes}-byte display-lane budget; narrow the filter range or use a values filter.`,
          { resource: 'memory', requiredBytes: used + bytes, limitBytes })
      }
      used += bytes
    },
    release(bytes) { used -= bytes },
  }
}

export class DisplayTextLaneCache {
  /** Cap of the local ledger (unused when a budget is given). */
  readonly limitBytes: number
  /** Completed builds (observability for tests and measurements). */
  builds = 0
  /** Map insertion order is recency order (oldest first). */
  private readonly entries = new Map<string, Entry>()
  private readonly styleIds = new WeakMap<object, number>()
  private nextStyleId = 1
  private readonly own: DisplayLaneBudget
  /** Charged bytes of retained and retired-but-leased lanes plus builds in progress. */
  private held = 0
  private closed = false
  private drained: (() => void) | null = null

  constructor(options: { limitBytes?: number; budget?: DisplayLaneBudget } = {}) {
    this.limitBytes = options.limitBytes ?? PREPARED_BUDGETS.D.maxBytes
    this.own = options.budget ?? localBudget(this.limitBytes)
  }
  get bytes(): number { return this.held }
  get size(): number { return this.entries.size }

  /** The lane of `key`, built by `fill` when absent. Hold the lease for the
   * evaluation that reads it and release it in a finally. */
  async lease(key: DisplayLaneKey, fill: (sink: DisplayLaneSink) => Promise<void>, admission: DisplayLaneAdmission = {}): Promise<DisplayLaneLease> {
    if (this.closed) throw new ValueIndexError('cancelled', 'Display text lanes closed')
    if (admission.retain && !admission.budget) throw new RangeError('A retained display lane needs the budget its retainer uncharges')
    const count = key.r1 - key.r0 + 1
    if (!Number.isSafeInteger(count) || count < 0) throw new RangeError('Invalid display lane band')
    // Lanes of a dead value generation or style owner are unreachable.
    this.invalidate(other => other.docId === key.docId && other.sheetId === key.sheetId && (other.valueGen !== key.valueGen || other.styleOwner !== key.styleOwner))
    const id = this.keyOf(key)
    // An idle restricted lane serves only its own operands, and a formatter's
    // scratch reservation cannot evict it, so it goes when another is asked
    // for. A leased lane stays, and so does one a session pool retains: the
    // session evicts those itself.
    if (key.only) for (const [other, entry] of [...this.entries]) if (entry.key.only && other !== id && entry.pins === 0 && !entry.pooled) this.drop(other)
    const hit = this.entries.get(id)
    if (hit) {
      this.entries.delete(id)
      this.entries.set(id, hit)
      return this.pin(hit)
    }
    const budget = admission.budget ?? this.own
    // A session budget evicts across prepared columns and lanes itself.
    const evictsOwn = admission.budget === undefined
    let building = 0, committed = false, slot = false
    const reserve = (bytes: number) => {
      for (;;) {
        try { budget.reserve(bytes); break } catch (error) {
          if (!(error instanceof ValueIndexError && error.code === 'quota') || !evictsOwn || !this.evictOne(budget)) throw error
        }
      }
      this.held += bytes
      building += bytes
    }
    try {
      budget.acquireSlot?.()
      slot = budget.acquireSlot !== undefined
      // The IDs are admitted before they are allocated (and before any fill).
      reserve(PREPARED_COLUMN_OVERHEAD + count * DISPLAY_LANE_SLOT_BYTES)
      const ids = new Uint32Array(count)
      const strings: string[] = ['']
      const dictionary = new Map<string, number>()
      await fill({
        format: run => withFormatWorkspace(admission.workspace ?? { reserve, release: bytes => { building -= bytes; this.held -= bytes; budget.release(bytes) } }, run),
        add: (offset, text) => {
          if (!Number.isSafeInteger(offset) || offset < 0 || offset >= count) throw new RangeError('Display lane offset outside its band')
          let index = dictionary.get(text)
          if (index === undefined) {
            reserve(text.length * 2 + PREPARED_STRING_OVERHEAD)
            index = strings.length
            strings.push(text)
            dictionary.set(text, index)
          }
          ids[offset] = index
        },
      })
      if (this.closed) throw new ValueIndexError('cancelled', 'Display text lanes closed')
      // A concurrent build of the same key committed first: reuse it (it may be
      // leased) and discard this one, so a key is built and charged once.
      const raced = this.entries.get(id)
      if (raced) return this.pin(raced)
      const bytes = building
      const lane: DisplayTextLane = { bytes, text: offset => { const index = ids[offset]; return index ? strings[index] : undefined } }
      const entry: Entry = { key: { ...key }, lane, bytes, pins: 0, budget, retired: false }
      if (admission.retain) {
        const pooled = admission.retain(id, bytes, () => this.drop(id))
        if (!pooled) throw new ValueIndexError('quota', 'The worker memory budget cannot retain the formatted display text.', { resource: 'memory', requiredBytes: bytes })
        entry.pooled = pooled
      }
      this.entries.set(id, entry)
      committed = true
      this.builds++
      return this.pin(entry)
    } finally {
      if (!committed) {
        this.held -= building
        budget.release(building)
        if (slot) budget.releaseSlot?.()
        this.checkDrained()
      }
    }
  }
  /** Drops (and uncharges) every lane, or those matching the predicate. A
   * leased lane is dropped too: its owner is dead or the cache is closing. */
  invalidate(predicate?: (key: DisplayLaneKey) => boolean): void {
    for (const [id, entry] of [...this.entries]) if (!predicate || predicate(entry.key)) this.drop(id)
  }
  /** Drops every lane and refuses new ones. A lane still leased stays charged
   * until its last lease ends; `onDrained` runs once nothing is charged. */
  close(onDrained?: () => void): void {
    this.closed = true
    this.drained = onDrained ?? null
    this.invalidate()
    this.checkDrained()
  }
  private checkDrained(): void {
    if (!this.drained || this.held !== 0) return
    const done = this.drained
    this.drained = null
    done()
  }
  /** Evicts the least-recently-used unleased lane charged to `budget`. */
  private evictOne(budget: DisplayLaneBudget): boolean {
    for (const [id, entry] of this.entries) {
      if (entry.pins === 0 && entry.budget === budget) { this.drop(id); return true }
    }
    return false
  }
  private pin(entry: Entry): DisplayLaneLease {
    entry.pins++
    const unpinPool = entry.pooled?.pin?.()
    let done = false
    return {
      lane: entry.lane,
      release: () => {
        if (done) return
        done = true
        entry.pins--
        unpinPool?.()
        if (entry.retired && entry.pins === 0) this.uncharge(entry)
      },
    }
  }
  /** Removes a lane from lookup (owner drop, invalidation, pool release). A
   * leased lane is retired: its reader still holds the bytes, so they stay
   * charged until the last lease ends. */
  private drop(id: string): void {
    const entry = this.entries.get(id)
    if (!entry) return
    this.entries.delete(id)
    if (entry.pins > 0) { entry.retired = true; return }
    this.uncharge(entry)
  }
  /** The single uncharge point of a lane's bytes (and its count slot). */
  private uncharge(entry: Entry): void {
    this.held -= entry.bytes
    // A retained lane's bytes (and slot) moved onto its pool entry, which uncharges them.
    if (entry.pooled) entry.pooled.release()
    else { entry.budget.release(entry.bytes); entry.budget.releaseSlot?.() }
    this.checkDrained()
  }
  private keyOf(key: DisplayLaneKey): string {
    let style = this.styleIds.get(key.styleOwner)
    if (style === undefined) { style = this.nextStyleId++; this.styleIds.set(key.styleOwner, style) }
    return JSON.stringify([key.docId, key.sheetId, key.valueGen, style, key.col, key.r0, key.r1, ...(key.only ? [key.only] : [])])
  }
}
