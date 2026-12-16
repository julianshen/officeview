import type { ToolError } from './types'

export const MAX_WAITING = 8

/** A place in the queue: `start` resolves when it is this call's turn; `done` hands the turn on, once. */
export interface QueueSlot {
  readonly start: Promise<void>
  done(): void
}

export interface ViewQueue {
  /** Takes a place synchronously, in call order, or answers busy when MAX_WAITING calls already wait. */
  reserve(): QueueSlot | ToolError
  enqueue<T>(task: () => Promise<T>): Promise<T | ToolError>
}

export function isSlot(value: QueueSlot | ToolError): value is QueueSlot {
  return 'start' in value
}

export function createQueue(maxWaiting: number = MAX_WAITING): ViewQueue {
  let running = false
  const waiting: Array<() => void> = []

  function slot(start: Promise<void>): QueueSlot {
    let handed = false
    return {
      start,
      done() {
        if (handed) return
        handed = true
        const next = waiting.shift()
        if (next) next()
        else running = false
      },
    }
  }

  function reserve(): QueueSlot | ToolError {
    if (!running) {
      running = true
      return slot(Promise.resolve())
    }
    if (waiting.length >= maxWaiting) {
      return {
        error: 'busy',
        message: `${maxWaiting} calls that move the person's view are already waiting. Wait for earlier calls to finish, then try again.`,
      }
    }
    return slot(new Promise<void>((resolve) => waiting.push(resolve)))
  }

  async function enqueue<T>(task: () => Promise<T>): Promise<T | ToolError> {
    const place = reserve()
    if (!isSlot(place)) return place
    await place.start
    try {
      return await task()
    } finally {
      place.done()
    }
  }

  return { reserve, enqueue }
}
