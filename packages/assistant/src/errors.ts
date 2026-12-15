import type { ViewerController } from 'officeview'
import type { ToolContext } from './run'
import type { ToolError } from './types'

const RETRYABLE = new Set(['not-ready', 'rate-limited'])
const NOT_READY_PREFIX = /^not-ready:\s*/

const UNDESCRIBED = 'The viewer failed in a way that cannot be described.'

export function readMember(source: object, key: string): unknown {
  try {
    return (source as Record<string, unknown>)[key]
  } catch {
    return undefined
  }
}

function isErrorShape(value: unknown): value is { error: string; message?: unknown } {
  return typeof value === 'object' && value !== null && typeof readMember(value, 'error') === 'string'
}

export function describeFailure(failure: unknown): string {
  try {
    if (typeof failure === 'object' && failure !== null) {
      const message = readMember(failure, 'message')
      return typeof message === 'string' ? message : UNDESCRIBED
    }
    return String(failure)
  } catch {
    return UNDESCRIBED
  }
}

function fromShape(shape: { error: string; message?: unknown }): ToolError {
  const message = typeof shape.message === 'string' ? shape.message : `The viewer answered ${shape.error}.`
  return RETRYABLE.has(shape.error) ? { error: shape.error, message, retry: true } : { error: shape.error, message }
}

export function toToolError(failure: unknown): ToolError {
  if (isErrorShape(failure)) return fromShape({ error: readMember(failure, 'error') as string, message: readMember(failure, 'message') })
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
    return isErrorShape(result) ? toToolError(result) : result
  } catch (failure) {
    return toToolError(failure)
  }
}
