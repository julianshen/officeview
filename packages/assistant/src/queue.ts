import type { ToolError } from './types'

export const MAX_WAITING = 8

/**
 * A place in the queue: `start` resolves when it is this call's turn. `done` is called once when the call leaves:
 * it hands the turn on if the call had it, and otherwise just gives up the place.
 */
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

  function handOn(): void {
    const next = waiting.shift()
    if (next) next()
    else running = false
  }

  function reserve(): QueueSlot | ToolError {
    if (!running) {
      running = true
      let left = false
      return {
        start: Promise.resolve(),
        done() {
          if (left) return
          left = true
          handOn()
        },
      }
    }
    if (waiting.length >= maxWaiting) {
      return {
        error: 'busy',
        message: `${maxWaiting} calls that move the person's view are already waiting. Wait for earlier calls to finish, then try again.`,
      }
    }
    let turn = false
    let left = false
    let entry: () => void = () => undefined
    const start = new Promise<void>((resolve) => {
      entry = () => {
        turn = true
        resolve()
      }
      waiting.push(entry)
    })
    return {
      start,
      done() {
        if (left) return
        left = true
        if (turn) handOn()
        else waiting.splice(waiting.indexOf(entry), 1)
      },
    }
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
