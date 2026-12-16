import type { ViewerController } from 'officeview'
import type { ToolContext } from './run'
import type { ToolError } from './types'

const RETRYABLE = new Set(['not-ready', 'rate-limited'])
const NOT_READY_PREFIX = /^not-ready:\s*/

const UNDESCRIBED = 'The viewer failed in a way that cannot be described.'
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
  const message = typeof said === 'string' && said.length > 0 ? clip(said) : `The viewer answered ${code}.`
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

export async function withController<R>(ctx: ToolContext, use: (controller: ViewerController) => Promise<R>): Promise<R | ToolError> {
  try {
    const handle = ctx.viewerRef.current
    if (!handle) {
      return { error: 'no-viewer', message: 'No document viewer is open right now. Ask the person to open a document.' }
    }
    const controller = await handle.controller()
    const result = await use(controller)
    return shapeOf(result) ?? result
  } catch (failure) {
    return toToolError(failure)
  }
}
