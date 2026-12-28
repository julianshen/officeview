/**
 * The remote view's find state (the bar's query and its search answer), held outside React: one store per viewer,
 * written at once by the person's handlers and by the viewer controller alike, and read with useSyncExternalStore.
 * No edit waits in React's update queue, so none is applied late, on another base state or with another document.
 *
 * The state belongs to one visit of one document. `carried` is the one rule for a document change: the render that
 * sees another document shows its result, and `adopt` commits the same result when that document commits.
 *
 * Every write names the visit it is for and is refused in any other: a handler or a controller bridge of an earlier
 * visit (the same document object shown again included) changes nothing.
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
  /** The session's code, or the view's own; the search bar words it. */
  failure: { code: string } | undefined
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
  /** True while `visit` is the current one. */
  current(visit: number): boolean
  /**
   * A query or case edit: a new revision, its answer cleared at once. `open`, when given, moves in the same write.
   * False when refused (another visit).
   */
  edit(visit: number, query: string, cs: boolean, owner: FindOwner, open?: boolean): boolean
  setOpen(visit: number, open: boolean): void
  setActive(visit: number, i: number): void
  /** Writes answer fields; `rev`, when given, must be the current revision too. */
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

/** The visit a render of `doc` belongs to: the held one, else the one `adopt` will start. */
export function visitFor<H>(held: FindHeld<H>, doc: unknown): number {
  return held.doc === doc ? held.visit : held.visit + 1
}

const equal = (a: unknown, b: unknown) => Object.is(a, b) || (Array.isArray(a) && Array.isArray(b) && a.length === 0 && b.length === 0)

export function createFindStore<H>(): FindStore<H> {
  let held: FindHeld<H> = { doc: undefined, visit: 0, state: { open: false, query: '', cs: false, rev: 0, owner: 'person', hits: NONE, done: undefined, failure: undefined, active: 0, settled: undefined } }
  const listeners = new Set<() => void>()
  const put = (next: FindHeld<H>) => {
    held = next
    for (const l of [...listeners]) l()
  }
  /** The one write path besides `adopt`: refused outside `visit`; a snapshot is replaced only by a real change. */
  const write = (visit: number, p: Partial<FindState<H>>): boolean => {
    if (visit !== held.visit) return false
    const s = held.state
    const keys = Object.keys(p) as Array<keyof FindState<H>>
    if (!keys.every((k) => equal(s[k], p[k]))) put({ ...held, state: { ...s, ...p } })
    return true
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
    current: (visit) => visit === held.visit,
    edit: (visit, query, cs, owner, open) => write(visit, { open: open ?? held.state.open, query, cs, rev: held.state.rev + 1, owner, hits: NONE, done: undefined, failure: undefined, active: 0 }),
    setOpen: (visit, open) => { write(visit, { open }) },
    setActive: (visit, active) => { write(visit, { active }) },
    answer(visit, rev, p) {
      if (rev === undefined || rev === held.state.rev) write(visit, p)
    },
  }
}
