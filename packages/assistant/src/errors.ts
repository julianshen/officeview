import type { ViewerController } from 'officeview'
import type { ToolContext } from './run'
import type { ToolError } from './types'

const RETRYABLE = new Set(['not-ready', 'rate-limited'])
const NOT_READY_PREFIX = /^not-ready:\s*/

function isErrorShape(value: unknown): value is { error: string; message: string } {
  if (typeof value !== 'object' || value === null) return false
  const candidate = value as { error?: unknown; message?: unknown }
  return typeof candidate.error === 'string' && typeof candidate.message === 'string'
}

function describeFailure(failure: unknown): string {
  if (failure instanceof Error) return failure.message
  if (typeof failure === 'object' && failure !== null && typeof (failure as { message?: unknown }).message === 'string') {
    return (failure as { message: string }).message
  }
  return String(failure)
}

export function toToolError(failure: unknown): ToolError {
  if (isErrorShape(failure)) {
    return RETRYABLE.has(failure.error) ? { error: failure.error, message: failure.message, retry: true } : { error: failure.error, message: failure.message }
  }
  const message = describeFailure(failure)
  if (failure instanceof Error && NOT_READY_PREFIX.test(message)) {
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
