import type { OfficeViewerHandle, ViewerController, ViewerShow } from 'officeview'
import { createDocumentTools } from '../index'
import { movesView } from '../run'
import type { DocumentTools, DocumentToolsLimits, ToolError } from '../types'
import { createWatch } from '../watch'
import { english } from './i18n/english'
import { INITIAL_PENCIL, nextPencil, type PencilEvent, type PencilState } from './pencilState'
import { errorCode, isDeclined, markDeclined } from './steps'
import type { Agent, AssistantMessage, AssistantPart, AssistantStep, SessionMessage, TurnStatus } from './types'

export const FAILED_NOTICE = english['ui.failed']

export const STOPPED: ToolError = {
  error: 'stopped',
  message: 'This turn has ended (it finished or the person pressed Stop), so the call did nothing.',
}

export interface SlideshowPrompt {
  /** 1-based slide the show would open on. */
  readonly slide: number
  /**
   * Opens the show. Call it synchronously inside the click handler, so the browser allows full screen. Resolves true
   * when the show opened for the live prompt. Resolves false when it could not open, when the prompt was no longer
   * live, when the ref now points at another viewer (nothing is called), or when the turn ended before the show opened
   * (the show stays open, but nothing reaches the turn).
   */
  start(): Promise<boolean>
  dismiss(): void
}

/** The viewer's running show, as the in-show assistant sees it. */
export interface InShow {
  /** The show's layer while the callout is summoned; null while it is hidden. */
  readonly layer: HTMLElement | null
  readonly summoned: boolean
}

const HIDDEN: InShow = Object.freeze({ layer: null, summoned: false })

export interface AssistantSession {
  /** The conversation, with the running turn's partial text and steps. The same array until something changes. */
  messages(): readonly SessionMessage[]
  pencil(): PencilState
  running(): boolean
  slideshowPrompt(): SlideshowPrompt | null
  /**
   * The running show of the watched viewer while it offers summoning (it has `layer` and `onSummon`), else null. The
   * same object until the show or its summoned state changes. While a show is offered the session keeps one summon
   * listener on it, which toggles the summoned state.
   */
  show(): InShow | null
  /** Shows or hides the in-show callout. Ignored without an offered show, and when the show gives no layer. */
  setSummoned(summoned: boolean): void
  /** Ignored while a turn runs, when the text is blank, and after dispose. */
  send(text: string): void
  stop(): void
  setTyping(typing: boolean): void
  subscribe(listener: () => void): () => void
  dispose(): void
}

export interface AssistantSessionOptions {
  viewer: { readonly current: OfficeViewerHandle | null }
  agent: Agent
  limits?: Partial<DocumentToolsLimits>
  onError?: (error: unknown) => void
  now?: () => number
  setTimer?: typeof setTimeout
  clearTimer?: typeof clearTimeout
}

type StepEntry = { kind: 'step'; step: AssistantStep; phase: 'running' | 'done' }
type PartEntry = { kind: 'text'; text: string } | StepEntry

interface Turn {
  readonly signal: AbortController
  readonly parts: PartEntry[]
  status: TurnStatus
  iterator?: AsyncIterator<unknown>
}

type Entry =
  | { role: 'user'; text: string; view?: SessionMessage }
  | { role: 'assistant'; turn: Turn; view?: SessionMessage }
  | { role: 'event'; view?: SessionMessage }

interface PromptEntry {
  readonly view: SlideshowPrompt
  /** Ends the prompt for the session (not the person's choice): the hook resolves 'dismissed' unless the show was started. */
  settle(): void
  /** Ends the prompt because a show is running: the hook resolves 'started' unless the person's own start is under way. */
  showStarted(): void
}

/** What a show's `ended` callback calls; `dispose` and a retired offer empty it, so the show's promise holds no session. */
interface EndedHook {
  run: (() => void) | null
}

/** Calls `hook.run` when `show` ends. Module-level, so the callback holds the hook and the show and nothing else. */
function whenEnded(show: ViewerShow, hook: EndedHook): void {
  show.ended.then(
    () => hook.run?.(),
    () => undefined,
  )
}

/** The reply's `[Symbol.asyncIterator]` method, read once (a getter may have side effects), or undefined. */
function iteratorFactory(value: unknown): ((this: unknown) => AsyncIterator<unknown>) | undefined {
  if (typeof value !== 'object' || value === null) return undefined
  const factory = (value as Record<symbol, unknown>)[Symbol.asyncIterator]
  return typeof factory === 'function' ? (factory as (this: unknown) => AsyncIterator<unknown>) : undefined
}

/**
 * Gives a reply that is not an async iterable but has a callable `then` a no-op rejection handler, so a reply the
 * session abandons never reports an unhandled rejection; awaiting it still sees the rejection. A `then` that cannot be
 * read is left alone.
 */
function swallow(value: unknown): void {
  if (typeof value !== 'object' || value === null) return
  try {
    if (typeof (value as { then?: unknown }).then === 'function') Promise.resolve(value).catch(() => undefined)
  } catch {
    return
  }
}

function textOf(turn: Turn): string {
  return turn.parts.map((part) => (part.kind === 'text' ? part.text : '')).join('')
}

function stepsOf(turn: Turn): AssistantStep[] {
  return turn.parts.flatMap((part) => (part.kind === 'step' ? [{ ...part.step }] : []))
}

function viewOf(entry: Entry): SessionMessage {
  if (entry.role === 'user') return { role: 'user', text: entry.text }
  if (entry.role === 'event') return { role: 'event', event: 'document-changed' }
  const { turn } = entry
  const parts: AssistantPart[] = turn.parts.map((part) =>
    part.kind === 'text' ? { type: 'text', text: part.text } : { type: 'step', step: { ...part.step }, phase: part.phase },
  )
  const view: SessionMessage = { role: 'assistant', text: textOf(turn), steps: stepsOf(turn), parts, status: turn.status }
  return turn.status === 'failed' ? { ...view, notice: FAILED_NOTICE } : view
}

function historyOf(entry: Entry): AssistantMessage {
  if (entry.role === 'user') return { role: 'user', text: entry.text }
  if (entry.role === 'event') return { role: 'event', event: 'document-changed' }
  const status = entry.turn.status === 'running' ? 'stopped' : entry.turn.status
  return { role: 'assistant', text: textOf(entry.turn), steps: stepsOf(entry.turn), status }
}

/** How long a turn waits for the viewer's controller before the agent starts anyway (a large file may still be loading). */
export const CONTROLLER_WAIT_MS = 1000

/**
 * Whether a successful call that can move the view did: a search found something, and a slideshow call started or
 * stepped a show (not `already: true`, not an exit).
 */
function showsMove(name: string, result: unknown): boolean {
  const fields = typeof result === 'object' && result !== null ? (result as Record<string, unknown>) : {}
  if (name === 'search') return fields.total !== 0
  if (name === 'slideshow') return fields.presenting === true && fields.already !== true
  return true
}

function quietly(run: () => unknown): void {
  try {
    const result = run()
    if (result instanceof Promise) result.catch(() => undefined)
  } catch {
    return
  }
}

export function createAssistantSession(opts: AssistantSessionOptions): AssistantSession {
  const { viewer, agent, limits, onError } = opts
  const now = opts.now ?? (() => Date.now())
  const setTimer = opts.setTimer ?? ((run: () => void, ms?: number) => setTimeout(run, ms))
  const clearTimer = opts.clearTimer ?? ((handle?: ReturnType<typeof setTimeout>) => clearTimeout(handle))

  const entries: Entry[] = []
  const listeners = new Set<() => void>()
  const watch = createWatch()
  let snapshot: readonly SessionMessage[] | undefined
  let machine = INITIAL_PENCIL
  let timer: ReturnType<typeof setTimeout> | undefined
  let timerUntil: number | undefined
  let current: Turn | null = null
  let tools: DocumentTools | null = null
  let prompt: PromptEntry | null = null
  let disposed = false
  let reacquiring = 0
  /** The controller watched when the pending reacquisition began (or after the hand-off it reported). */
  let reacquiredFrom: ViewerController | undefined
  /**
   * Where each `document` event from the watched controller that arrived while a reacquisition was pending happened:
   * the entry it came after (null when there was none).
   */
  let remembered: (Entry | null)[] = []
  /** Timers that stop a stalled reacquisition from hiding later changes after CONTROLLER_WAIT_MS. */
  const reacquireTimers = new Set<ReturnType<typeof setTimeout>>()
  /** The user entry of the send whose controller acquisition is still pending. */
  let sending: Entry | null = null
  /** The person pressed "Not now" on the prompt of the `slideshow start` call now running. */
  let declined = false
  /** The offered show changed (one was released or installed) and subscribers have not been told yet. */
  let stageDirty = false
  /** Counts `followShow` calls, so a call can tell that a nested one took over while it was in host code. */
  let generation = 0
  /** The offered show: its summon unsubscribe and the view `show()` returns. */
  let stage: { readonly show: ViewerShow; off: () => void; view: InShow; readonly ended: EndedHook } | null = null

  function emit(): void {
    snapshot = undefined
    for (const listener of [...listeners]) listener()
  }

  function touch(entry: Entry): void {
    entry.view = undefined
  }

  function schedule(): void {
    const until = machine.hold?.until
    if (until === timerUntil) return
    if (timer !== undefined) clearTimer(timer)
    timer = undefined
    timerUntil = undefined
    if (until === undefined || disposed) return
    timerUntil = until
    timer = setTimer(() => {
      timer = undefined
      timerUntil = undefined
      const changed = dispatch({ type: 'tick', at: now() })
      schedule()
      if (changed) emit()
    }, Math.max(0, until - now()))
  }

  function dispatch(event: PencilEvent): boolean {
    const before = machine.state
    machine = nextPencil(machine, event)
    schedule()
    return machine.state !== before
  }

  /** The entry a change reported now comes after: the last one, or the one before a pending send; null when none. */
  function changePoint(): Entry | null {
    const at = sending ? entries.indexOf(sending) : entries.length
    return entries[at - 1] ?? null
  }

  /** Adds a marker right after `after`, unless there is none, it is a marker, or a marker already follows it. */
  function addMarkerAfter(after: Entry | null): void {
    if (after === null || after.role === 'event') return
    const at = entries.indexOf(after) + 1
    if (at === 0 || entries[at]?.role === 'event') return
    entries.splice(at, 0, { role: 'event' })
    emit()
  }

  /** Adds the markers of the remembered changes, each where it happened (none right after a marker). */
  function placeRemembered(): void {
    const points = remembered
    remembered = []
    for (const after of points) {
      if (disposed) return
      addMarkerAfter(after)
    }
  }

  /**
   * A `document` event adds one marker (none before the first message, none right after another marker) and acquires
   * the controller again. While that acquisition is pending (at most CONTROLLER_WAIT_MS), the hand-off it reports (the
   * watched controller changed) is the same change and adds nothing. Another `document` event from the same controller
   * is a later change: it is remembered with where it happened, and its marker is added there when the acquisition
   * settles or the wait runs out, or at once when a message is sent, if there have been messages since the last marker.
   */
  function documentChanged(): void {
    if (disposed) return
    if (reacquiring > 0) {
      const watching = watch.watched()
      if (watching !== reacquiredFrom) reacquiredFrom = watching
      else {
        const point = changePoint()
        if (!remembered.includes(point)) remembered.push(point)
      }
      return
    }
    addMarkerAfter(changePoint())
    if (disposed) return
    reacquiring += 1
    reacquiredFrom = watch.watched()
    remembered = []
    let counted = true
    const uncount = () => {
      if (!counted) return
      counted = false
      reacquiring -= 1
      reacquireTimers.delete(cap)
      clearTimer(cap)
      if (reacquiring === 0 && !disposed) placeRemembered()
    }
    const cap = setTimer(uncount, CONTROLLER_WAIT_MS)
    reacquireTimers.add(cap)
    watch
      .acquire(viewer)
      .then(followShow, () => undefined)
      .finally(uncount)
  }

  function releaseShow(): void {
    const was = stage
    if (!was) return
    stage = null
    stageDirty = true
    was.ended.run = null
    quietly(() => was.off())
  }

  /** Tells subscribers about a changed offer, once, whoever changed it and however the call that did it ends. */
  function flushStage(): void {
    if (!stageDirty || disposed) return
    stageDirty = false
    emit()
  }

  function setSummoned(summoned: boolean): void {
    const at = stage
    if (disposed || !at || at.view.summoned === summoned) return
    if (!summoned) {
      at.view = HIDDEN
      emit()
      return
    }
    let layer: HTMLElement | null = null
    try {
      layer = at.show.layer?.() ?? null
    } catch {
      layer = null
    }
    if (disposed || !layer || stage !== at) return
    at.view = { layer, summoned: true }
    emit()
  }

  function runningShow(): ViewerShow | null {
    try {
      return watch.watched()?.slideshow() ?? null
    } catch {
      return null
    }
  }

  /**
   * Follows the watched controller's running show. A show that has both `layer` and `onSummon` is offered: one summon
   * listener is registered on it (toggling the callout) until it ends, another show runs, or the session goes. Checked
   * on `slideshow` and `document` events and after every acquisition, so a show already running, or started from the
   * viewer's own toolbar, is noticed. Any running show also settles a pending start prompt as started at once.
   */
  function followShow(): void {
    if (disposed) return
    generation += 1
    const mine = generation
    try {
      follow(mine)
    } finally {
      flushStage()
    }
  }

  /**
   * The body of `followShow`. After every call into host code it checks `current()` (the session is not disposed and no
   * nested `followShow` took over) before it acts on what the call returned.
   */
  function follow(mine: number): void {
    const current = () => !disposed && generation === mine
    let next = runningShow()
    if (!current()) return
    if (next && prompt) {
      prompt.showStarted()
      if (!current()) return
      const again = runningShow()
      if (!current() || again !== next) return
    }
    const summon = next && typeof next.layer === 'function' && typeof next.onSummon === 'function' ? next.onSummon.bind(next) : null
    if (!summon) next = null
    if (next === (stage?.show ?? null)) return
    releaseShow()
    if (!current()) return
    if (!next || !summon) return
    const made: NonNullable<typeof stage> = { show: next, off: () => undefined, view: HIDDEN, ended: { run: null } }
    stage = made
    stageDirty = true
    let off: (() => void) | undefined
    let refused = false
    try {
      off = summon(() => {
        if (stage === made) setSummoned(!made.view.summoned)
      })
    } catch {
      refused = true
    }
    if (refused) {
      if (stage === made) stage = null
      return
    }
    if (stage !== made) {
      quietly(() => off?.())
      return
    }
    made.off = off as () => void
    made.ended.run = () => {
      if (stage !== made) return
      releaseShow()
      flushStage()
    }
    whenEnded(next, made.ended)
  }

  watch.onChange(documentChanged)
  watch.onEvent((event) => {
    if (event.type === 'slideshow' || event.type === 'document') followShow()
  })
  watch.acquire(viewer).then(followShow, () => undefined)

  function clearPrompt(entry: PromptEntry): void {
    if (prompt !== entry) return
    prompt = null
    dispatch({ type: 'prompt', shown: false })
    emit()
  }

  function requestSlideshow({ from, signal }: { from?: number; signal: AbortSignal }): Promise<'started' | 'dismissed'> {
    return new Promise((resolve, reject) => {
      let settled = false
      let entry: PromptEntry | null = null
      const finish = (outcome: () => void) => {
        if (settled) return
        settled = true
        signal.removeEventListener('abort', onAbort)
        if (entry) clearPrompt(entry)
        outcome()
      }
      const onAbort = () => finish(() => resolve('dismissed'))
      const asking = current
      if (disposed || signal.aborted || !asking) {
        resolve('dismissed')
        return
      }
      signal.addEventListener('abort', onAbort, { once: true })
      const handle = viewer.current
      if (!handle) {
        finish(() => reject({ code: 'not-presentable', message: 'No document viewer is open right now.' }))
        return
      }
      handle.controller().then(
        (controller: ViewerController) => {
          if (settled) return
          if (disposed || !live(asking)) {
            finish(() => resolve('dismissed'))
            return
          }
          const mapped = from === undefined ? undefined : (controller.presentFrom?.(from) ?? from)
          if (typeof mapped === 'object') {
            finish(() => reject({ code: 'invalid-slide', message: mapped.message }))
            return
          }
          let started = false
          /** The handle the prompt was made for: `from` was mapped by its controller. */
          const target = handle
          const view: SlideshowPrompt = {
            slide: from === undefined ? 1 : from + 1,
            start() {
              if (settled || started || prompt !== entry) return Promise.resolve(false)
              if (viewer.current !== target) {
                finish(() => resolve('dismissed'))
                return Promise.resolve(false)
              }
              started = true
              let shown: Promise<unknown>
              try {
                shown = target.present(mapped === undefined ? {} : { from: mapped })
              } catch (failure) {
                finish(() => reject(failure))
                return Promise.resolve(false)
              }
              if (entry) clearPrompt(entry)
              return shown.then(
                () => {
                  const opened = !settled
                  finish(() => resolve('started'))
                  return opened
                },
                (failure: unknown) => {
                  finish(() => reject(failure))
                  return false
                },
              )
            },
            dismiss() {
              if (started || settled) return
              declined = true
              finish(() => resolve('dismissed'))
            },
          }
          const made: PromptEntry = {
            view,
            settle() {
              if (!started) finish(() => resolve('dismissed'))
            },
            showStarted() {
              if (!started) finish(() => resolve('started'))
            },
          }
          entry = made
          const previous = prompt
          prompt = made
          previous?.settle()
          dispatch({ type: 'prompt', shown: true })
          emit()
        },
        (failure: unknown) => finish(() => reject(failure)),
      )
    })
  }

  function toolsNow(): DocumentTools {
    if (!tools) tools = createDocumentTools(viewer, { limits, requestSlideshow })
    return tools
  }

  function live(turn: Turn): boolean {
    return current === turn && turn.status === 'running'
  }

  function entryOf(turn: Turn): Entry | undefined {
    return entries.find((entry) => entry.role === 'assistant' && entry.turn === turn)
  }

  function changed(turn: Turn): void {
    const entry = entryOf(turn)
    if (entry) touch(entry)
  }

  function appendText(turn: Turn, text: string): void {
    const last = turn.parts[turn.parts.length - 1]
    if (last?.kind === 'text') last.text += text
    else turn.parts.push({ kind: 'text', text })
    changed(turn)
    emit()
  }

  function wrap(turn: Turn, owned: DocumentTools): DocumentTools {
    let retired = false
    return {
      definitions: owned.definitions,
      async run(name, input) {
        if (retired || !live(turn)) return STOPPED
        const record = typeof input === 'object' && input !== null ? (input as Record<string, unknown>) : {}
        const asksForShow = name === 'slideshow' && record.action === 'start'
        if (asksForShow) declined = false
        const part: StepEntry = { kind: 'step', step: { tool: name, input, result: undefined }, phase: 'running' }
        turn.parts.push(part)
        changed(turn)
        dispatch({ type: 'step-start' })
        emit()
        const result = await owned.run(name, input)
        if (part.phase === 'running' && live(turn)) {
          part.step = { tool: name, input, result }
          part.phase = 'done'
          if (asksForShow && declined && errorCode(result) === 'needs-user') markDeclined(result)
          if (asksForShow) declined = false
          changed(turn)
          const failed = errorCode(result) !== undefined && !isDeclined(result)
          const moved = errorCode(result) === undefined && movesView(name, record) && showsMove(name, result)
          dispatch({ type: 'step-end', at: now(), moved, failed })
          emit()
        }
        return result
      },
      dispose() {
        retired = true
      },
    }
  }

  function end(turn: Turn, status: Exclude<TurnStatus, 'running'>): void {
    if (turn.status !== 'running') return
    turn.status = status
    if (current === turn) current = null
    let unfinished = false
    for (const part of turn.parts) {
      if (part.kind === 'step' && part.phase === 'running') {
        part.step = { ...part.step, result: STOPPED }
        part.phase = 'done'
        unfinished = true
      }
    }
    changed(turn)
    const retired = status === 'stopped' || unfinished ? tools : null
    if (retired) tools = null
    const shown = prompt
    if (shown) {
      prompt = null
      dispatch({ type: 'prompt', shown: false })
    }
    dispatch({ type: 'turn-end', at: now(), outcome: status })
    snapshot = undefined
    if (status === 'stopped') {
      turn.signal.abort()
      const iterator = turn.iterator
      if (iterator?.return) quietly(() => iterator.return?.())
    }
    retired?.dispose()
    shown?.settle()
    emit()
  }

  /** Settles when `work` does, when the turn's signal aborts, or after CONTROLLER_WAIT_MS, whichever comes first. */
  function ready(work: Promise<void>, signal: AbortSignal, onTimeout: () => void): Promise<void> {
    if (signal.aborted) return Promise.resolve()
    return new Promise((resolve) => {
      let handle: ReturnType<typeof setTimeout> | undefined
      const done = () => {
        signal.removeEventListener('abort', done)
        if (handle !== undefined) clearTimer(handle)
        handle = undefined
        resolve()
      }
      signal.addEventListener('abort', done, { once: true })
      handle = setTimer(() => {
        handle = undefined
        onTimeout()
        done()
      }, CONTROLLER_WAIT_MS)
      work.then(done)
    })
  }

  async function drive(turn: Turn, user: Entry, acquired: Promise<void>, owned: DocumentTools): Promise<void> {
    await ready(acquired, turn.signal.signal, () => {
      if (sending === user) sending = null
    })
    if (!live(turn)) return
    placeRemembered()
    if (disposed || !live(turn)) return
    const message = user.role === 'user' ? user.text : ''
    const history: AssistantMessage[] = entries.slice(0, entries.indexOf(user)).map(historyOf)
    try {
      const reply = agent({ message, history, tools: wrap(turn, owned), signal: turn.signal.signal })
      let factory: ReturnType<typeof iteratorFactory>
      try {
        factory = iteratorFactory(reply)
      } finally {
        if (!factory) swallow(reply)
      }
      if (!live(turn)) return
      if (factory) {
        const iterator = factory.call(reply)
        turn.iterator = iterator
        if (!live(turn)) {
          quietly(() => iterator.return?.())
          return
        }
        for (;;) {
          if (!live(turn)) return
          const next = await iterator.next()
          if (!live(turn)) return
          if (next.done) break
          if (typeof next.value === 'string' && next.value.length > 0) appendText(turn, next.value)
        }
      } else {
        const text: unknown = await reply
        if (!live(turn)) return
        if (typeof text === 'string' && text.length > 0) appendText(turn, text)
      }
      end(turn, 'done')
    } catch (failure) {
      if (!live(turn)) return
      end(turn, 'failed')
      if (onError) quietly(() => onError(failure))
    }
  }

  return {
    messages() {
      if (!snapshot) {
        snapshot = entries.map((entry) => {
          if (!entry.view) entry.view = viewOf(entry)
          return entry.view
        })
      }
      return snapshot
    },
    pencil: () => machine.state,
    running: () => current !== null,
    slideshowPrompt: () => prompt?.view ?? null,
    show: () => (stage ? stage.view : null),
    setSummoned,
    send(text) {
      if (disposed || current || typeof text !== 'string' || text.trim().length === 0) return
      const turn: Turn = { signal: new AbortController(), parts: [], status: 'running' }
      const user: Entry = { role: 'user', text }
      placeRemembered()
      if (disposed || current) return
      current = turn
      entries.push(user, { role: 'assistant', turn })
      sending = user
      const acquired = watch
        .acquire(viewer)
        .then(followShow, () => undefined)
        .finally(() => {
          if (sending === user) sending = null
        })
      const owned = toolsNow()
      dispatch({ type: 'turn-start' })
      emit()
      void drive(turn, user, acquired, owned)
    },
    stop() {
      if (current) end(current, 'stopped')
    },
    setTyping(typing) {
      if (disposed) return
      if (dispatch({ type: 'typing', typing })) emit()
    },
    subscribe(listener) {
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
    dispose() {
      if (disposed) return
      disposed = true
      if (current) end(current, 'stopped')
      tools?.dispose()
      tools = null
      const offered = stage !== null
      releaseShow()
      watch.dispose()
      for (const cap of reacquireTimers) clearTimer(cap)
      reacquireTimers.clear()
      if (timer !== undefined) clearTimer(timer)
      timer = undefined
      timerUntil = undefined
      if (offered) emit()
    },
  }
}
