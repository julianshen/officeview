/**
 * The remote view's find state (the bar's query and its search answer), held outside React: one store per viewer,
 * written at once by the person's handlers and by the viewer controller alike, and read with useSyncExternalStore.
 * No edit waits in React's update queue, so none is applied late, on another base state or with another document.
 *
 * The state belongs to one visit of one document. `carried` is the one rule for a document change: the render that
 * sees another document shows its result, and `adopt` commits the same result when that document commits.
 */

/** Who made the query's last edit. */
export type FindOwner = 'person' | 'controller'

export interface FindState<H> {
  open: boolean
  query: string
  cs: boolean
  /** Counts the query and case edits (the search runs per edit). */
  rev: number
  owner: FindOwner
  hits: ReadonlyArray<H>
  done: { total: number; truncated: boolean } | undefined
  failure: { code: string; message: string } | undefined
  active: number
  /** The revision whose search has its final answer (or failed), in this visit. */
  settled: number | undefined
}

/** The store's snapshot: the state, the document it belongs to and the visit of it (A, B, then A is three visits). */
export interface FindHeld<H> {
  doc: unknown
  visit: number
  state: FindState<H>
}

/** The answer fields of a search, written by the one search owner (the view's search effect). */
export type FindAnswer<H> = Partial<Pick<FindState<H>, 'hits' | 'done' | 'failure' | 'active' | 'settled'>>

export interface FindStore<H> {
  get(): FindHeld<H>
  subscribe(listener: () => void): () => void
  /** `doc` committed: the state becomes that visit's (a no-op while the same visit lasts). */
  adopt(doc: unknown): void
  /** A query or case edit: a new revision, its answer cleared at once. `open`, when given, moves in the same write. */
  edit(query: string, cs: boolean, owner: FindOwner, open?: boolean): void
  setOpen(open: boolean): void
  setActive(i: number): void
  /** Writes answer fields if `visit` is still the current one and, when given, `rev` the current revision. */
  answer(visit: number, rev: number | undefined, patch: FindAnswer<H>): void
}

const NONE: ReadonlyArray<never> = []

/**
 * The state as another document takes it over. A query the person typed stays, and is searched there. A query the
 * controller set belongs to its document: the bar closes, and nothing is searched. No answer carries over.
 */
export function carried<H>(s: FindState<H>): FindState<H> {
  const asked = s.owner === 'controller' && s.query !== ''
    ? { open: false, query: '', cs: false, rev: s.rev + 1, owner: 'person' as const }
    : { open: s.open, query: s.query, cs: s.cs, rev: s.rev, owner: s.owner }
  return { ...asked, hits: NONE, done: undefined, failure: undefined, active: 0, settled: undefined }
}

/** The find state to show for `doc`: the held one in its own visit, else what `adopt` will make of it. */
export function shownFor<H>(held: FindHeld<H>, doc: unknown): FindState<H> {
  return held.doc === doc ? held.state : carried(held.state)
}

const equal = (a: unknown, b: unknown) => Object.is(a, b) || (Array.isArray(a) && Array.isArray(b) && a.length === 0 && b.length === 0)

export function createFindStore<H>(): FindStore<H> {
  let held: FindHeld<H> = { doc: undefined, visit: 0, state: { open: false, query: '', cs: false, rev: 0, owner: 'person', hits: NONE, done: undefined, failure: undefined, active: 0, settled: undefined } }
  const listeners = new Set<() => void>()
  const put = (next: FindHeld<H>) => {
    held = next
    for (const l of [...listeners]) l()
  }
  /** A snapshot is replaced only by a real change. */
  const patch = (p: Partial<FindState<H>>) => {
    const s = held.state
    const keys = Object.keys(p) as Array<keyof FindState<H>>
    if (keys.every((k) => equal(s[k], p[k]))) return
    put({ ...held, state: { ...s, ...p } })
  }
  return {
    get: () => held,
    subscribe(listener) {
      listeners.add(listener)
      return () => { listeners.delete(listener) }
    },
    adopt(doc) {
      if (held.doc === doc) return
      put({ doc, visit: held.visit + 1, state: carried(held.state) })
    },
    edit(query, cs, owner, open) {
      const s = held.state
      put({ ...held, state: { ...s, open: open ?? s.open, query, cs, rev: s.rev + 1, owner, hits: NONE, done: undefined, failure: undefined, active: 0 } })
    },
    setOpen: (open) => patch({ open }),
    setActive: (active) => patch({ active }),
    answer(visit, rev, p) {
      if (visit !== held.visit || (rev !== undefined && rev !== held.state.rev)) return
      patch(p)
    },
  }
}
