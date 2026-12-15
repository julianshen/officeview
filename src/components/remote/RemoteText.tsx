/**
 * Stage 3a text services in the remote view (spec §4.1): the Ctrl/Cmd+F
 * search bar, search-hit and selection boxes, pointer/keyboard selection and
 * copy. Every answer comes from the server (`RemoteOfficeDoc.search/select/
 * copy`); this module never indexes text. The overlay is empty,
 * percent-positioned boxes only; the one place document text enters the DOM
 * is the visually-hidden screen-reader layer (Task 8), and only when the
 * server grants `can.textA11y` (`RemoteOfficeDoc.a11y`).
 */
import { useEffect, useLayoutEffect, useReducer, useRef, useState, type CSSProperties, type SetStateAction, type KeyboardEvent, type PointerEvent as ReactPointerEvent, type ReactElement, type ReactNode, type RefObject } from 'react'
import { copyText } from '../../core/clipboard'
import type { HighlightRect } from '../../core/overlay'
import type { Manifest } from '../../stream/manifest'
import type { RemoteOfficeDoc, RemoteRange, RemoteSearchHit } from '../../stream/remote/remote-doc'
import { TEXT_LIMITS } from '../../stream/remote/text-wire'
import { MAX_QUERY_UNITS } from '../controller/remoteBridge'
import { SearchBar } from '../viewerControls'

/** A drag issues at most one `select` per this many ms (≤ 5 per second); the final position is always sent. */
export const SELECT_INTERVAL_MS = 200
/** Typing settles this long before a search is sent. */
export const SEARCH_DEBOUNCE_MS = 200
/** Pointer travel (CSS px) below which a press is a click, not a drag. */
const DRAG_SLOP_PX = 3

/** The status-region message for a refused or failed copy. */
export function copyFailure(e: unknown, caps: Manifest['caps']['copy']): string {
  const { code, limit } = (e ?? {}) as { code?: unknown; limit?: unknown }
  const n = typeof limit === 'number' ? limit : undefined
  if (code === 'copy-too-large') {
    // A paragraph cap states its limit; the 4 MiB byte cap (or no paragraph cap) does not.
    return caps?.maxParagraphs != null && n !== undefined && n !== TEXT_LIMITS.copyBytes ? `Selection too large to copy (limit: ${n} paragraphs).` : 'Selection too large to copy.'
  }
  if (code === 'copy-quota-exhausted' && n !== undefined) return `Copy limit for this session reached (${n} paragraphs).`
  if (code === 'rate-limited') return 'Too many requests. Try again shortly.'
  if (code === 'copy-timeout') return 'This selection took too long to copy. Try a smaller selection.'
  return 'Copy failed.'
}

const A11Y_UNAVAILABLE = 'Text unavailable.'
/** A unit whose a11y fetch failed while it stays in view is retried once after this long. */
export const A11Y_RETRY_MS = 5000
/** The status-region message for a refused or failed a11y request. */
export function a11yFailure(e: unknown): string {
  const { code, limit } = (e ?? {}) as { code?: unknown; limit?: unknown }
  return code === 'copy-quota-exhausted' && typeof limit === 'number' ? `Copy limit for this session reached (${limit} paragraphs).` : A11Y_UNAVAILABLE
}

/** A failed search: the session's code (for the controller) and the bar's words. */
const searchFailure = (e: unknown): { code: string; message: string } => {
  const code = (e as { code?: unknown } | undefined)?.code
  const message = code === 'rate-limited' ? 'too many requests' : code === 'text-unavailable' ? 'search unavailable' : 'search failed'
  return { code: typeof code === 'string' ? code : 'search-failed', message }
}

const isAbort = (e: unknown) => (e as { name?: unknown } | undefined)?.name === 'AbortError'
const inField = (t: EventTarget) => t instanceof Element && !!t.closest('input, textarea, select, [contenteditable]')

export interface UnitBoxes { hits: HighlightRect[]; active: HighlightRect[]; sel: HighlightRect[] }
const NO_BOXES: UnitBoxes = { hits: [], active: [], sel: [] }

/** The find state the view's controller bridge reads and drives (controller/remoteBridge.ts). */
export interface RemoteFind {
  query(): string
  queryRev(): number
  caseSensitive(): boolean
  setQuery(q: string, caseSensitive: boolean): void
  searchSettled(): boolean
  hits(): ReadonlyArray<RemoteSearchHit>
  searchDone(): { total: number; truncated: boolean } | undefined
  searchError(): string | undefined
  activeHit(): number
  /** Makes hit i active without the bar's own reveal (the caller brings it into view). */
  setActive(i: number): void
}

export interface RemoteText {
  /** The search bar (null while closed), to mount under a positioned, non-scrolling ancestor. */
  bar: ReactElement | null
  find: RemoteFind
  /** The copy status message, if any (replaces the notice in the status region). */
  message: string | undefined
  /** Handles the view's text shortcuts; true when the event was consumed. */
  onKeyDown(e: KeyboardEvent): boolean
  /** Starts a selection drag on unit `i`; undefined when copy is off (no handler is attached). */
  onPointerDown: ((i: number, e: ReactPointerEvent<HTMLElement>) => void) | undefined
  boxes(i: number): UnitBoxes
  /** Unit `i` entered (`true`) or left the viewport. Entering requests its a11y
   * text once per mode (again after a failure); a no-op request when a11y is off. */
  a11yVisible(i: number, visible: boolean): void
  /** Unit `i`'s screen-reader layer, or null when a11y is off. */
  layer(i: number): ReactElement | null
}

/** Visually hidden, still in the accessibility tree (never display:none or aria-hidden). */
const SR_ONLY: CSSProperties = { position: 'absolute', top: 0, left: 0, width: 1, height: 1, margin: -1, padding: 0, border: 0, overflow: 'hidden', clip: 'rect(0 0 0 0)', clipPath: 'inset(50%)', whiteSpace: 'nowrap' }

type A11yMode = Manifest['caps']['a11y']
/** One a11y period: a view lifetime in one mode. It ends on unmount, a document
 * change or a mode change (a resume, R3); nothing it started lands after that. */
interface A11yPeriod {
  mode: A11yMode
  signal: AbortSignal
  /** Units asked for (in flight or answered). */
  asked: Set<number>
  /** 'focused' `unit:k` reads in flight or done. */
  reading: Set<string>
  /** The one pending delayed retry per unit, and the units that already used it since entering view. */
  timers: Map<number, ReturnType<typeof setTimeout>>
  retried: Set<number>
}
/** What the layer shows, tagged with the mode it was fetched in. */
interface A11yState { mode: A11yMode; units: ReadonlyMap<number, ReadonlyArray<string | undefined>>; texts: ReadonlyMap<string, string> }

/** A setState action, applied to the state as React finds it. */
const applied = <T,>(prev: T, action: SetStateAction<T>): T => (typeof action === 'function' ? (action as (p: T) => T)(prev) : action)
/**
 * useState whose functional updates run when React applies them, in render: useState may run one as soon as it is
 * queued (its eager bailout), which would judge a controller edit (RemoteFind) before a document committed meanwhile.
 */
function useApplied<T>(init: T): [T, (action: SetStateAction<T>) => void] {
  return useReducer(applied<T>, init)
}

/**
 * Search, selection and copy state for one remote document. `root` is the
 * scroller: it takes focus on a drag and when the search bar closes, and the
 * unit wrappers (`[data-unit-wrap]`) are found inside it.
 */
export function useRemoteText(doc: RemoteOfficeDoc, root: RefObject<HTMLElement | null>): RemoteText {
  // A resume may replace the manifest (R3: copy and a11y may change): re-render and re-derive.
  const [, setManifestRev] = useState(0)
  useEffect(() => doc.onManifestChange?.(() => setManifestRev((n) => n + 1)), [doc])
  const can = doc.manifest.can
  const units = doc.manifest.units.list

  // ── search ──
  const [open, setOpen] = useApplied(false)
  /**
   * The find query and case asked for, and the revision of the edit that asked (the search effect runs per edit);
   * `agent` when the viewer controller made that edit (find.setQuery), not the person.
   */
  type Asked = { query: string; cs: boolean; rev: number; agent?: true }
  const [asked, setAsked] = useApplied<Asked>({ query: '', cs: false, rev: 0 })
  /**
   * The viewer generation: it moves at every commit of another document (a return to the same object included). A
   * controller edit is queued with the generation it was made in, and is a no-op if React applies it in another: its
   * updates return the state as they find it.
   */
  const gen = useRef(0)
  useLayoutEffect(() => { gen.current++ }, [doc])
  /** The same as `asked`, moved by every edit before it commits (what the controller compares across its waits), with
   * the generation the edit was made in. */
  const latest = useRef<Asked & { gen: number }>({ ...asked, gen: 0 })
  const query = asked.query
  const [hits, setHits] = useApplied<RemoteSearchHit[]>([])
  const [done, setDone] = useApplied<{ total: number; truncated: boolean } | undefined>(undefined)
  const [failure, setFailure] = useApplied<{ code: string; message: string } | undefined>(undefined)
  /** The revision whose search has its final answer (or failed), for this document. */
  const [settled, setSettled] = useState<{ doc: RemoteOfficeDoc; rev: number }>()
  const [settledFor, setSettledFor] = useState(doc)
  const [active, setActive] = useApplied(0)
  const [nav, setNav] = useState(0)
  // Another document drops it in the same render, before the bridge publishes: back on a document shown before (A, B,
  // then A), an answer of A's earlier visit is not this visit's.
  if (settledFor !== doc) {
    setSettledFor(doc); setSettled(undefined)
    // A query the controller set (and that was applied) belongs to its document: on another one the bar closes, and
    // nothing is searched there. A query the person typed stays, and is searched on the new document. Computed from
    // state, so a repeated render asks the same.
    if (asked.agent && asked.query) {
      setAsked({ query: '', cs: false, rev: asked.rev + 1 }); setOpen(false)
      setHits([]); setDone(undefined); setFailure(undefined); setActive(0)
    }
  }
  // `latest` follows the committed query before this commit's bridge publishes: after the drop above, and after an edit
  // of an earlier generation (a controller edit that became a no-op); an edit of this generation not yet committed
  // stays ahead.
  useLayoutEffect(() => {
    if (asked.rev > latest.current.rev || latest.current.gen !== gen.current) latest.current = { ...asked, gen: gen.current }
  })
  const inputRef = useRef<HTMLInputElement | null>(null)
  /** Set by the person's Ctrl/Cmd+F: only they move focus into the bar as it opens. */
  const grab = useRef(false)
  const searchAc = useRef<AbortController | undefined>(undefined)
  /** The pending debounce of the committed query's search. */
  const searchTimer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined)
  /**
   * The controller's updates, bound to the generation it called in: each is a functional update that leaves the state
   * as it finds it when React applies it in another generation (another document committed meanwhile).
   */
  const ours = () => {
    const at = gen.current
    return <T,>(v: T) => (prev: T): T => (gen.current === at ? v : prev)
  }
  /**
   * A query or case edit: the search in flight stops and its hits go at once, before the debounce; so does the previous
   * query's pending debounce, which could otherwise fire before this edit commits.
   */
  const edit = (q: string, cs: boolean, agent = false) => {
    const next: Asked = { query: q, cs, rev: latest.current.rev + 1, ...(agent ? { agent: true as const } : {}) }
    latest.current = { ...next, gen: gen.current }
    clearTimeout(searchTimer.current); searchTimer.current = undefined
    searchAc.current?.abort(); searchAc.current = undefined
    const to = agent ? ours() : <T,>(v: T) => () => v
    setAsked(to(next))
    setHits(to<RemoteSearchHit[]>([])); setDone(to<typeof done>(undefined)); setFailure(to<typeof failure>(undefined)); setActive(to(0))
  }
  useEffect(() => {
    // A query change aborts the search in flight; an empty query clears without a request.
    searchAc.current?.abort(); searchAc.current = undefined
    setFailure(undefined)
    const { query, cs, rev } = asked
    const settle = () => setSettled({ doc, rev })
    if (!open || query === '') { setHits([]); setDone(undefined); settle(); return }
    if (query.length > MAX_QUERY_UNITS) { setHits([]); setDone(undefined); setFailure({ code: 'query-too-long', message: 'query too long' }); settle(); return }
    const t = searchTimer.current = setTimeout(() => {
      searchTimer.current = undefined
      const ac = new AbortController()
      searchAc.current = ac
      setHits([]); setDone(undefined); setActive(0)
      // Each onHits call carries every hit so far: replace, in document order
      // (unit, then arrival within the unit — Array#sort is stable).
      doc.search(query, { ...(cs ? { caseSensitive: true } : {}), signal: ac.signal, onHits: (h) => { if (!ac.signal.aborted) setHits([...h].sort((a, b) => a.unit - b.unit)) } })
        .then((d) => { if (!ac.signal.aborted) { setDone(d); settle() } }, (e) => { if (!ac.signal.aborted && !isAbort(e)) { setFailure(searchFailure(e)); settle() } })
    }, SEARCH_DEBOUNCE_MS)
    return () => clearTimeout(t)
  }, [doc, open, asked])
  useEffect(() => {
    if (open && grab.current) inputRef.current?.focus()
    grab.current = false
  }, [open])
  const count = done ? done.total : hits.length
  const current = hits.length ? Math.min(active, hits.length - 1) : 0
  const step = (d: 1 | -1) => {
    if (!hits.length) return
    setActive((current + d + hits.length) % hits.length)
    setNav((n) => n + 1)
  }
  useEffect(() => {
    // next/prev bring the active hit (and so its unit) into view.
    if (!nav) return
    const el = root.current?.querySelector('[data-hit-active]') as HTMLElement | null
    el?.scrollIntoView?.({ block: 'center', inline: 'nearest' })
  }, [nav, root])
  const close = () => {
    setOpen(false); edit('', false)
    root.current?.focus({ preventScroll: true })
  }
  const find: RemoteFind = {
    query: () => latest.current.query,
    queryRev: () => latest.current.rev,
    caseSensitive: () => latest.current.cs,
    setQuery(q, cs) {
      const l = latest.current
      const same = q === l.query && cs === l.cs && !(settled?.doc === doc && settled.rev === l.rev && failure)
      // The same query is no edit; clearing still closes a bar the person opened and left empty.
      if (same && (q !== '' || !open)) return
      // A controller closing the bar keeps focus in the view when it was in the bar.
      const input = inputRef.current
      if (!q && input && input.ownerDocument.activeElement === input) root.current?.focus({ preventScroll: true })
      setOpen(ours()(q !== ''))
      if (!same) edit(q, cs, true)
    },
    searchSettled: () => settled?.doc === doc && settled.rev === latest.current.rev,
    hits: () => hits,
    searchDone: () => done,
    searchError: () => failure?.code,
    activeHit: () => (hits.length ? current : -1),
    setActive: (i) => setActive(ours()(i)),
  }

  // ── selection ──
  const [sel, setSel] = useState<RemoteSearchHit[]>([])
  const [message, setMessage] = useState<string>()
  const range = useRef<RemoteRange | undefined>(undefined)
  /** Bumped by every select sent, a cleared selection and the end of a view
   * lifetime: only the newest select answer draws (a drag keeps live feedback). */
  const selGen = useRef(0)
  /** Bumped by every selection change and the end of a view lifetime: a copy
   * started for an older selection neither writes the clipboard nor sets a message. */
  const selVersion = useRef(0)
  /** The current view lifetime's controller (created in the effect, so a StrictMode
   * replay or a document change starts a fresh one); undefined between lifetimes. */
  const life = useRef<AbortController | undefined>(undefined)
  const selAc = useRef<AbortController | undefined>(undefined)
  /** The select limiter, shared by drags and Ctrl/Cmd+A: one request per SELECT_INTERVAL_MS,
   * the latest range riding as the trailing request. */
  const limiter = useRef<{ last: number; timer?: ReturnType<typeof setTimeout> }>({ last: -Infinity })
  const copying = useRef(false)
  // ── a11y text (Task 8) ──
  const a11yMode: A11yMode = can.textA11y ? doc.manifest.caps.a11y : 'off'
  /** Per unit: its paragraphs ('unit': their text; 'focused': placeholders to read) and
   * the 'focused' texts read so far by `unit:k` (cached for the period). */
  const [a11yState, setA11yState] = useState<A11yState>(() => ({ mode: a11yMode, units: new Map(), texts: new Map() }))
  const a11y = useRef<A11yPeriod | undefined>(undefined)
  /** The units in view now, for the current document. */
  const shown = useRef<{ doc: RemoteOfficeDoc; units: Set<number> }>({ doc, units: new Set() })
  const shownUnits = () => { if (shown.current.doc !== doc) shown.current = { doc, units: new Set() }; return shown.current.units }
  /** The `unit:k` whose <p> takes focus when it mounts (its button had focus when activated). */
  const focusAfter = useRef<string | undefined>(undefined)
  const drag = useRef<{ anchor: { unit: number; x: number; y: number }; unit: number; sx: number; sy: number; moved: boolean; detach(): void } | undefined>(undefined)
  const sendSelect = () => {
    const r = range.current, ac = selAc.current
    if (!r || !ac || ac.signal.aborted) return
    const gen = ++selGen.current
    // A newer select supersedes an older one ('closed'); only the current generation draws.
    doc.select(r, ac.signal).then((s) => { if (gen === selGen.current && !ac.signal.aborted) setSel(s.units) }, () => {})
  }
  const requestSelect = () => {
    const l = limiter.current
    if (l.timer) return // the pending trailing request sends the latest range
    const wait = l.last + SELECT_INTERVAL_MS - Date.now()
    if (wait <= 0) { l.last = Date.now(); sendSelect(); return }
    l.timer = setTimeout(() => { l.timer = undefined; l.last = Date.now(); sendSelect() }, wait)
  }
  const cancelPending = () => { const l = limiter.current; if (l.timer) { clearTimeout(l.timer); l.timer = undefined } }
  /** A selection change: earlier select/copy answers no longer apply. */
  const select = (r: RemoteRange) => { range.current = r; selVersion.current++; setMessage(undefined); requestSelect() }
  const clearSelection = () => {
    range.current = undefined; selGen.current++; selVersion.current++; cancelPending()
    selAc.current?.abort(); selAc.current = life.current && new AbortController()
    setSel([])
  }
  useEffect(() => {
    const ac = new AbortController()
    life.current = ac; selAc.current = new AbortController()
    return () => {
      // End of this lifetime (unmount, StrictMode replay, document change):
      // nothing it started may draw, write the clipboard or set a message.
      ac.abort(); selAc.current?.abort()
      life.current = undefined; selAc.current = undefined
      selGen.current++; selVersion.current++; cancelPending(); copying.current = false
      drag.current?.detach(); drag.current = undefined
      range.current = undefined
      searchAc.current?.abort(); searchAc.current = undefined
      setSel([]); setMessage(undefined); setHits([]); setDone(undefined)
    }
  }, [doc])
  // Copy turned off by a resume: the selection goes and nothing in flight may copy.
  const canCopy = can.copy
  useEffect(() => {
    if (canCopy) return
    drag.current?.detach(); drag.current = undefined
    clearSelection()
  }, [canCopy])
  /** Client px → page px of unit `i` at scale 1 (`x * unit.w / rect.width`), clamped to the unit. */
  const pointIn = (i: number, cx: number, cy: number) => {
    const wrap = root.current?.querySelector(`[data-unit-wrap="${i}"]`)
    const r = wrap?.getBoundingClientRect(), u = units[i]!
    const sx = r && r.width ? u.w / r.width : 1, sy = r && r.height ? u.h / r.height : 1
    const clamp = (v: number, max: number) => Math.min(max, Math.max(0, v))
    return { unit: i, x: clamp((cx - (r?.left ?? 0)) * sx, u.w), y: clamp((cy - (r?.top ?? 0)) * sy, u.h) }
  }
  /** The unit under the pointer, else the last one the drag was over. */
  const unitAt = (cx: number, cy: number, fallback: number) => {
    const hit = typeof document.elementFromPoint === 'function' ? document.elementFromPoint(cx, cy)?.closest('[data-unit-wrap]') : null
    return hit && root.current?.contains(hit) ? Number(hit.getAttribute('data-unit-wrap')) : fallback
  }
  const onPointerDown = can.copy ? (i: number, e: ReactPointerEvent<HTMLElement>) => {
    if (e.button !== 0) return
    // No native text selection or image drag; the view takes focus for Ctrl/Cmd+A/C.
    e.preventDefault()
    root.current?.focus({ preventScroll: true })
    drag.current?.detach()
    const to = (ev: PointerEvent) => {
      const d = drag.current!
      d.unit = unitAt(ev.clientX, ev.clientY, d.unit)
      select({ anchor: d.anchor, focus: pointIn(d.unit, ev.clientX, ev.clientY) })
    }
    const move = (ev: PointerEvent) => {
      const d = drag.current!
      if (!d.moved && Math.hypot(ev.clientX - d.sx, ev.clientY - d.sy) < DRAG_SLOP_PX) return
      d.moved = true
      to(ev)
    }
    const up = (ev: PointerEvent) => {
      const d = drag.current!
      // A click without movement clears the selection; a drag's final position
      // always goes (as the trailing request when the limiter is closed).
      if (!d.moved) clearSelection()
      else if (ev.type === 'pointerup') to(ev)
      d.detach()
      drag.current = undefined
    }
    const detach = () => {
      window.removeEventListener('pointermove', move)
      window.removeEventListener('pointerup', up)
      window.removeEventListener('pointercancel', up)
    }
    drag.current = { anchor: pointIn(i, e.clientX, e.clientY), unit: i, sx: e.clientX, sy: e.clientY, moved: false, detach }
    window.addEventListener('pointermove', move)
    window.addEventListener('pointerup', up)
    window.addEventListener('pointercancel', up)
  } : undefined

  const copy = () => {
    const r = range.current, lifetime = life.current
    // One copy at a time: a Ctrl/Cmd+C while one is in flight sends nothing.
    if (!r || !lifetime || copying.current) return
    copying.current = true
    const version = selVersion.current
    const live = () => !lifetime.signal.aborted && version === selVersion.current
    const settle = () => { if (!lifetime.signal.aborted) copying.current = false }
    doc.copy(r).then(
      async (text) => {
        if (!live()) return
        // The helper re-checks before the native write and before its fallback.
        const out = await copyText(text, { allowed: live, signal: lifetime.signal })
        if (live()) setMessage(out === 'failed' ? 'Copy failed.' : undefined)
      },
      (e) => { if (live()) setMessage(copyFailure(e, doc.manifest.caps.copy)) },
    ).finally(settle)
  }

  const a11yRequest = (p: A11yPeriod, i: number) => {
    if (p.mode === 'off' || p.signal.aborted || p.asked.has(i)) return
    p.asked.add(i)
    Promise.resolve().then(() => doc.a11y(i)).then(
      (ps) => {
        if (p.signal.aborted) return
        setA11yState((s) => (s.mode !== p.mode ? s : { ...s, units: new Map(s.units).set(i, ps.map((x) => (p.mode === 'unit' ? x.text ?? '' : undefined))) }))
        setMessage((m) => (m === A11Y_UNAVAILABLE ? undefined : m))
      },
      (e) => {
        if (p.signal.aborted) return
        // The layer stays empty; the next visibility retries, and a unit that stays in view once more after A11Y_RETRY_MS.
        p.asked.delete(i)
        setMessage(a11yFailure(e))
        if (!shownUnits().has(i) || p.retried.has(i) || p.timers.has(i)) return
        p.retried.add(i)
        p.timers.set(i, setTimeout(() => { p.timers.delete(i); if (shownUnits().has(i)) a11yRequest(p, i) }, A11Y_RETRY_MS))
      },
    )
  }
  useEffect(() => {
    // A new period per document and mode: the previous layer contents and cached texts are dropped,
    // its answers and timers die with it, and the units in view are fetched again in the new mode.
    const ac = new AbortController()
    const p: A11yPeriod = { mode: a11yMode, signal: ac.signal, asked: new Set(), reading: new Set(), timers: new Map(), retried: new Set() }
    a11y.current = p
    focusAfter.current = undefined
    setA11yState({ mode: a11yMode, units: new Map(), texts: new Map() })
    for (const i of shownUnits()) a11yRequest(p, i)
    return () => {
      ac.abort()
      for (const t of p.timers.values()) clearTimeout(t)
      if (a11y.current === p) a11y.current = undefined
    }
  }, [doc, a11yMode])
  const a11yVisible = (i: number, visible: boolean) => {
    const units = shownUnits(), p = a11y.current
    if (!visible) {
      units.delete(i)
      if (p) { const t = p.timers.get(i); if (t) { clearTimeout(t); p.timers.delete(i) } }
      return
    }
    if (units.has(i)) return
    units.add(i)
    if (!p) return
    p.retried.delete(i)
    a11yRequest(p, i)
  }
  const a11yRead = (i: number, k: number, button: HTMLElement) => {
    const p = a11y.current, key = `${i}:${k}`
    // Once per paragraph: an activation while the read is in flight, or after it landed, sends nothing.
    if (!p || p.mode !== 'focused' || p.signal.aborted || p.reading.has(key)) return
    p.reading.add(key)
    const failed = (e: unknown) => { if (p.signal.aborted) return; p.reading.delete(key); setMessage(a11yFailure(e)) }
    Promise.resolve().then(() => doc.a11y(i, k)).then((ps) => {
      if (p.signal.aborted) return
      const text = ps[k]?.text
      if (text === undefined) return failed(undefined)
      if (typeof document !== 'undefined' && document.activeElement === button) focusAfter.current = key
      setA11yState((s) => (s.mode !== p.mode ? s : { ...s, texts: new Map(s.texts).set(key, text) }))
    }, failed)
  }
  const layer = (i: number): ReactElement | null => {
    if (a11yMode === 'off') return null
    // Contents fetched in another mode never render (a resume changed it; the new period refetches).
    const current = a11yState.mode === a11yMode
    const ps = current ? a11yState.units.get(i) ?? [] : []
    return (
      <div data-a11y-layer="" data-ov-remote-chrome="" role="group" aria-label={`Page ${i + 1}`} style={SR_ONLY}>
        {a11yMode === 'unit' ? ps.map((t, k) => <p key={k}>{t}</p>) : ps.map((_, k) => {
          const key = `${i}:${k}`, text = a11yState.texts.get(key)
          return text === undefined
            ? <button key={k} type="button" onClick={(e) => a11yRead(i, k, e.currentTarget)}>{`Paragraph ${k + 1} of ${ps.length}. Press Enter to read.`}</button>
            : <p key={k} tabIndex={0} ref={(el) => { if (el && focusAfter.current === key) { focusAfter.current = undefined; el.focus() } }}>{text}</p>
        })}
      </div>
    )
  }

  const onKeyDown = (e: KeyboardEvent): boolean => {
    if (e.key === 'Escape' && open) { e.preventDefault(); close(); return true }
    if (!(e.metaKey || e.ctrlKey) || e.altKey) return false
    const k = e.key.toLowerCase()
    if (k === 'f' && can.search) {
      e.preventDefault()
      if (open) { inputRef.current?.focus(); inputRef.current?.select() } else { grab.current = true; setOpen(true) }
      return true
    }
    if (!can.copy || inField(e.target)) return false
    if (k === 'a') { e.preventDefault(); select({ all: true }); return true }
    if (k === 'c' && range.current) { e.preventDefault(); copy(); return true }
    return false
  }

  const bar = open ? (
    <SearchBar inputRef={inputRef} query={query} onQuery={(q) => edit(q, false)} count={count} active={current} indexing={false}
      onPrev={() => step(-1)} onNext={() => step(1)}
      {...(done?.truncated ? { countLabel: `${done.total}+` } : {})} {...(failure ? { failure: failure.message } : {})} />
  ) : null

  const byUnit = new Map<number, UnitBoxes>()
  const at = (u: number) => { let b = byUnit.get(u); if (!b) byUnit.set(u, b = { hits: [], active: [], sel: [] }); return b }
  hits.forEach((h, k) => { const b = at(h.unit); for (const r of h.rects) { b.hits.push(r); if (k === current) b.active.push(r) } })
  for (const s of sel) at(s.unit).sel.push(...s.rects)
  return { bar, find, message, onKeyDown, onPointerDown, boxes: (i) => byUnit.get(i) ?? NO_BOXES, a11yVisible, layer }
}

const pct = (v: number, of: number) => `${(v * 100) / of}%`
function Box({ r, w, h, kind, active }: { r: HighlightRect; w: number; h: number; kind: 'hit' | 'sel'; active?: boolean }): ReactElement {
  const style: CSSProperties = {
    position: 'absolute', left: pct(r.x, w), top: pct(r.y, h), width: pct(r.width, w), height: pct(r.height, h), pointerEvents: 'none',
    ...(kind === 'sel' ? { background: 'var(--ov-color-text-selection, rgba(64,128,255,.35))' }
      : { background: 'var(--ov-color-find, rgba(255,214,0,.45))', ...(active ? { outline: '1.5px solid var(--ov-color-find-active, #ca5010)' } : {}) }),
  }
  return kind === 'sel' ? <div data-sel="" aria-hidden="true" style={style} />
    : <div data-hit="" {...(active ? { 'data-hit-active': '' } : {})} aria-hidden="true" style={style} />
}

/**
 * One unit: a positioned wrapper sized exactly like its canvas (`children`),
 * with the empty overlay boxes on top and, beside them, the screen-reader
 * layer (`layer`, absolutely positioned: the wrapper's box stays the canvas's).
 */
export function UnitWrap({ index, w, h, boxes, onPointerDown, layer, children }: { index: number; w: number; h: number; boxes: UnitBoxes; onPointerDown?: (i: number, e: ReactPointerEvent<HTMLElement>) => void; layer?: ReactNode; children: ReactNode }): ReactElement {
  const has = boxes.hits.length + boxes.sel.length > 0
  return (
    <div data-unit-wrap={index} style={{ position: 'relative', width: w, maxWidth: '100%' }}
      {...(onPointerDown ? { onPointerDown: (e: ReactPointerEvent<HTMLElement>) => onPointerDown(index, e) } : {})}>
      {children}
      {has ? (
        <div data-unit-overlay="" data-ov-remote-chrome="" aria-hidden="true" style={{ position: 'absolute', inset: 0, pointerEvents: 'none', overflow: 'hidden' }}>
          {boxes.hits.map((r, k) => <Box key={`h${k}`} r={r} w={w} h={h} kind="hit" active={boxes.active.includes(r)} />)}
          {boxes.sel.map((r, k) => <Box key={`s${k}`} r={r} w={w} h={h} kind="sel" />)}
        </div>
      ) : null}
      {layer}
    </div>
  )
}
