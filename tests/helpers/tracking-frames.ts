import { act, type RenderResult } from '@testing-library/react'
import { vi } from 'vitest'
import { FIRST_PAINT_WAIT } from './viewer-timing'

export async function withTrackingFrames(ui: RenderResult, check: () => Promise<void>) {
  // The chrome installs tracking in an effect. Drain its initial frame, then
  // drive the tracking frames inside act, before goTo's settle deadline.
  await ui.findByRole('searchbox', {}, FIRST_PAINT_WAIT)
  await act(() => new Promise<void>(resolve => requestAnimationFrame(() => resolve())))
  vi.useFakeTimers({ toFake: ['requestAnimationFrame', 'cancelAnimationFrame', 'Date', 'setTimeout', 'clearTimeout'] })
  try {
    await check()
  } finally {
    vi.useRealTimers()
  }
}

/** Start the move before advancing time so the controller can schedule tracking. */
export async function afterTrackingFrame<T>(move: Promise<T>): Promise<T> {
  // A pending move cannot time out on a stopped clock. Fail here so the
  // caller's finally restores real timers even if tracking regresses.
  let reply: { value: T } | { error: unknown } | undefined
  void move.then(value => { reply = { value } }, error => { reply = { error } })
  await act(async () => { await vi.advanceTimersByTimeAsync(16) })
  if (!reply) throw new Error('Navigation did not settle after the tracking frame')
  if ('error' in reply) throw reply.error
  return reply.value
}
