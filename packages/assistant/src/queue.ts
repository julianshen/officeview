import type { ToolError } from './types'

export const MAX_WAITING = 8

export interface ViewQueue {
  enqueue<T>(task: () => Promise<T>): Promise<T | ToolError>
}

export function createQueue(maxWaiting: number = MAX_WAITING): ViewQueue {
  let running = false
  const waiting: Array<() => void> = []

  async function enqueue<T>(task: () => Promise<T>): Promise<T | ToolError> {
    if (running) {
      if (waiting.length >= maxWaiting) {
        return {
          error: 'busy',
          message: `${maxWaiting} calls that move the person's view are already waiting. Wait for earlier calls to finish, then try again.`,
        }
      }
      await new Promise<void>((resolve) => waiting.push(resolve))
    } else {
      running = true
    }
    try {
      return await task()
    } finally {
      const next = waiting.shift()
      if (next) next()
      else running = false
    }
  }

  return { enqueue }
}
