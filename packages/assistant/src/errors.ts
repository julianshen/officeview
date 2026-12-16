import type { ViewerController } from 'officeview'
import type { ToolContext } from './run'
import type { ToolError, ViewerRef } from './types'
import { createWatch, NO_HANDLE, type DocumentWatch } from './watch'

const RETRYABLE = new Set(['not-ready', 'rate-limited'])
const NOT_READY_PREFIX = /^not-ready:\s*/

const UNDESCRIBED = 'The viewer failed in a way that cannot be described.'
const SEARCH_CHANGED = 'The person changed the search while this call ran; their search is kept. Search again if you still need yours.'

export const NO_VIEWER: ToolError = { error: 'no-viewer', message: 'No document viewer is open right now. Ask the person to open a document.' }
export const DOCUMENT_CHANGED: ToolError = {
  error: 'document-changed',
  message: 'Another document was opened (or this one closed) after this call was made, so the call did nothing more. Call get_outline to see what is open now.',
}
const MAX_MESSAGE = 400

export function readMember(source: object, key: string): unknown {
  try {
    return (source as Record<string, unknown>)[key]
  } catch {
    return undefined
  }
}

export function clip(text: string): string {
  if (text.length <= MAX_MESSAGE) return text
  const end = text.charCodeAt(MAX_MESSAGE - 2) >= 0xd800 && text.charCodeAt(MAX_MESSAGE - 2) <= 0xdbff ? MAX_MESSAGE - 2 : MAX_MESSAGE - 1
  return `${text.slice(0, end)}…`
}

export function describeFailure(failure: unknown): string {
  try {
    let text: unknown = UNDESCRIBED
    if (typeof failure === 'object' && failure !== null) text = readMember(failure, 'message')
    else if (typeof failure !== 'function') text = String(failure)
    return typeof text === 'string' && text.length > 0 ? clip(text) : UNDESCRIBED
  } catch {
    return UNDESCRIBED
  }
}

function shapeOf(value: unknown): ToolError | undefined {
  if (typeof value !== 'object' || value === null) return undefined
  const code = readMember(value, 'error')
  if (typeof code !== 'string') return undefined
  const said = readMember(value, 'message')
  const message = code === 'search-changed' ? SEARCH_CHANGED : typeof said === 'string' && said.length > 0 ? clip(said) : `The viewer answered ${code}.`
  return RETRYABLE.has(code) ? { error: code, message, retry: true } : { error: code, message }
}

export function toToolError(failure: unknown): ToolError {
  const shape = shapeOf(failure)
  if (shape) return shape
  const message = describeFailure(failure)
  if (typeof failure === 'object' && failure !== null && NOT_READY_PREFIX.test(message)) {
    return { error: 'not-ready', message: message.replace(NOT_READY_PREFIX, '') || message, retry: true }
  }
  return { error: 'viewer-error', message }
}

/**
 * A tool call's hold on the document open when `run` was called: the watch's generation then (or, for the first call
 * of a tools object, when its controller was acquired). `ready` is the controller this call uses, or why there is none;
 * `stale()` says whether the generation has moved since.
 */
export interface Binding {
  readonly ready: Promise<ViewerController | ToolError>
  stale(): boolean
  /** `changed` resolves when the document changes after the call was made; `cancel` stops waiting for it. */
  waitForChange(): { changed: Promise<void>; cancel(): void }
}

export const DISPOSED: ToolError = {
  error: 'disposed',
  message: 'These document tools were disposed by the page; it has to create new ones before any tool can run.',
}

/** `closed` resolves with DISPOSED when the signal aborts (never without one); `cancel` removes its listener. */
export function untilClosed(signal: AbortSignal | undefined): { closed: Promise<ToolError>; cancel(): void } {
  let cancel: () => void = () => undefined
  const closed = new Promise<ToolError>((resolve) => {
    if (!signal) return
    if (signal.aborted) {
      resolve(DISPOSED)
      return
    }
    const onAbort = () => resolve(DISPOSED)
    signal.addEventListener('abort', onAbort, { once: true })
    cancel = () => signal.removeEventListener('abort', onAbort)
  })
  return { closed, cancel }
}

/**
 * Reads the generation now, synchronously, and starts acquiring the controller. The acquisition answers DISPOSED as
 * soon as `closed` aborts, even if `controller()` never settles. A call whose own acquisition moved the watch to
 * another controller is bound to the generation after that move.
 */
export function bind(watch: DocumentWatch, viewerRef: ViewerRef, closed?: AbortSignal): Binding {
  let generation = watch.generation()
  const acquired: Promise<ViewerController | ToolError> = watch.acquire(viewerRef).then(
    ({ controller, moved }) => {
      if (moved || generation === undefined) generation = watch.generation()
      return controller
    },
    (failure: unknown) => (failure === NO_HANDLE ? NO_VIEWER : toToolError(failure)),
  )
  const stop = untilClosed(closed)
  const ready = Promise.race([acquired, stop.closed]).finally(stop.cancel)
  const stale = () => generation !== undefined && watch.generation() !== generation
  return {
    ready,
    stale,
    waitForChange() {
      let cancel: () => void = () => undefined
      const changed = new Promise<void>((resolve) => {
        if (stale()) {
          resolve()
          return
        }
        const off = watch.onChange(() => {
          if (!stale()) return
          off()
          resolve()
        })
        cancel = off
      })
      return { changed, cancel }
    },
  }
}

function isController(value: ViewerController | ToolError): value is ViewerController {
  return !('error' in value)
}

/** True when the call's document has changed since `run` was called; every handler checks it after each await. */
export function stale(ctx: ToolContext): boolean {
  return ctx.binding?.stale() ?? false
}

/** DISPOSED once the tools object was disposed, DOCUMENT_CHANGED once the call's document changed, else undefined. */
export function halted(ctx: ToolContext): ToolError | undefined {
  if (ctx.closed?.aborted) return DISPOSED
  return stale(ctx) ? DOCUMENT_CHANGED : undefined
}

/**
 * Runs `use` with the call's bound controller. A `document` event before or during `use` answers document-changed,
 * whatever `use` found. Without a binding (a handler called directly), the controller is acquired here.
 */
export async function withController<R>(ctx: ToolContext, use: (controller: ViewerController) => Promise<R>): Promise<R | ToolError> {
  const binding = ctx.binding ?? bind(createWatch(), ctx.viewerRef)
  try {
    const controller = await binding.ready
    if (!isController(controller)) return controller
    const stop = halted({ ...ctx, binding })
    if (stop) return stop
    const result = await use(controller)
    if (binding.stale()) return DOCUMENT_CHANGED
    return shapeOf(result) ?? result
  } catch (failure) {
    return binding.stale() ? DOCUMENT_CHANGED : toToolError(failure)
  }
}
