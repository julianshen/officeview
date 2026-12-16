import type { ViewerController } from 'officeview'
import type { ToolContext } from './run'
import type { ToolError, ViewerRef } from './types'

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
 * A tool call's hold on the document open when `run` was called. `ready` is the controller acquired then (or why
 * there is none); `stale()` says whether that controller has since said its viewer opened another document or went
 * away.
 */
export interface Binding {
  readonly ready: Promise<ViewerController | ToolError>
  stale(): boolean
  /** Resolves when the `document` event arrives; never, if it does not. */
  readonly whenChanged: Promise<void>
  release(): void
}

/** Starts acquiring the controller now, synchronously, and subscribes to its `document` event once it is acquired. */
export function bind(viewerRef: ViewerRef): Binding {
  let changed = false
  let released = false
  let off: () => void = () => undefined
  let fire: () => void = () => undefined
  const whenChanged = new Promise<void>((resolve) => {
    fire = resolve
  })
  const handle = viewerRef.current
  const ready: Promise<ViewerController | ToolError> = !handle
    ? Promise.resolve(NO_VIEWER)
    : new Promise<ViewerController>((resolve) => resolve(handle.controller()))
        .then((controller) => {
          const unsubscribe = controller.on((event) => {
            if (event.type !== 'document' || changed) return
            changed = true
            fire()
          })
          if (released) unsubscribe()
          else off = unsubscribe
          return controller
        })
        .catch(toToolError)
  return {
    ready,
    stale: () => changed,
    whenChanged,
    release: () => {
      released = true
      Promise.resolve().then(off).catch(() => undefined)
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

/**
 * Runs `use` with the call's bound controller. A `document` event before or during `use` answers document-changed,
 * whatever `use` found. Without a binding (a handler called directly), the controller is acquired here.
 */
export async function withController<R>(ctx: ToolContext, use: (controller: ViewerController) => Promise<R>): Promise<R | ToolError> {
  const binding = ctx.binding ?? bind(ctx.viewerRef)
  try {
    const controller = await binding.ready
    if (!isController(controller)) return controller
    if (binding.stale()) return DOCUMENT_CHANGED
    const result = await use(controller)
    if (binding.stale()) return DOCUMENT_CHANGED
    return shapeOf(result) ?? result
  } catch (failure) {
    return binding.stale() ? DOCUMENT_CHANGED : toToolError(failure)
  } finally {
    if (!ctx.binding) binding.release()
  }
}
