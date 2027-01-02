import { afterEach, describe, expect, it, vi } from 'vitest'
import { reopenOnRestart } from '../../src/stream/remote/reopen'
import { StreamSessionError } from '../../src/stream/remote/errors'
import type { RemoteOfficeDoc } from '../../src/stream/remote/remote-doc'

afterEach(() => { vi.useRealTimers() })

const fake = () => {
  let end!: (e: StreamSessionError) => void
  const ended = new Promise<StreamSessionError>((r) => { end = r })
  const doc = { kind: 'remote', ended, close: vi.fn() } as unknown as RemoteOfficeDoc
  return { doc, restart: () => end(new StreamSessionError('connect-failed', 'the server is restarting', { reopen: true })) }
}

describe('reopenOnRestart', () => {
  it('counts the quiet time from when the new session opened, however long the open took', async () => {
    vi.useFakeTimers()
    const a = fake(), b = fake(), c = fake()
    let shown: RemoteOfficeDoc = a.doc
    const slow = (d: RemoteOfficeDoc) => new Promise<RemoteOfficeDoc>((r) => setTimeout(() => r(d), 90_000))
    const open = vi.fn().mockImplementationOnce(() => slow(b.doc)).mockImplementationOnce(() => slow(c.doc))
    reopenOnRestart(a.doc, open, () => shown, (next) => { shown = next })

    a.restart()
    await vi.advanceTimersByTimeAsync(91_000)
    expect(shown).toBe(b.doc)
    expect(a.doc.close).toHaveBeenCalled()

    // The open took 90 seconds, longer than the quiet time. The new session ends at once: it is left ended.
    b.restart()
    await vi.advanceTimersByTimeAsync(200_000)
    expect(open).toHaveBeenCalledTimes(1)
    expect(shown).toBe(b.doc)
  })

  it('tries three times while the server cannot be reached, then leaves the document ended', async () => {
    vi.useFakeTimers()
    const a = fake()
    const swap = vi.fn()
    const open = vi.fn().mockRejectedValue(new StreamSessionError('connect-failed'))
    reopenOnRestart(a.doc, open, () => a.doc, swap)
    a.restart()
    await vi.advanceTimersByTimeAsync(499)
    expect(open).toHaveBeenCalledTimes(0)
    await vi.advanceTimersByTimeAsync(1)
    expect(open).toHaveBeenCalledTimes(1)
    await vi.advanceTimersByTimeAsync(2_000)
    expect(open).toHaveBeenCalledTimes(2)
    await vi.advanceTimersByTimeAsync(5_000)
    expect(open).toHaveBeenCalledTimes(3)
    await vi.advanceTimersByTimeAsync(600_000)
    expect(open).toHaveBeenCalledTimes(3)
    expect(swap).not.toHaveBeenCalled()
    expect(a.doc.close).not.toHaveBeenCalled()
  })

  it('a host that went away while an open was in flight gets no further try, and a late session is closed', async () => {
    vi.useFakeTimers()
    const a = fake(), b = fake()
    let shown: RemoteOfficeDoc | undefined = a.doc
    let fail!: (e: unknown) => void
    const open = vi.fn().mockImplementationOnce(() => new Promise((_, rej) => { fail = rej }))
    reopenOnRestart(a.doc, open, () => shown, vi.fn())
    a.restart()
    await vi.advanceTimersByTimeAsync(500)
    shown = undefined
    fail(new StreamSessionError('connect-failed'))
    await vi.advanceTimersByTimeAsync(0)
    expect(vi.getTimerCount()).toBe(0)
    expect(open).toHaveBeenCalledTimes(1)

    const c = fake(), swap = vi.fn()
    let shown2: RemoteOfficeDoc | undefined = c.doc
    let done!: (d: RemoteOfficeDoc) => void
    reopenOnRestart(c.doc, () => new Promise((r) => { done = r }), () => shown2, swap)
    c.restart()
    await vi.advanceTimersByTimeAsync(500)
    shown2 = undefined
    done(b.doc)
    await vi.advanceTimersByTimeAsync(0)
    expect(b.doc.close).toHaveBeenCalled()
    expect(swap).not.toHaveBeenCalled()
  })

  it('a host callback that throws on the swap still leaves the new session watched', async () => {
    vi.useFakeTimers()
    const a = fake(), b = fake(), c = fake()
    let shown: RemoteOfficeDoc = a.doc
    const open = vi.fn().mockResolvedValueOnce(b.doc).mockResolvedValueOnce(c.doc)
    const onError = vi.fn()
    process.once('unhandledRejection', onError)
    reopenOnRestart(a.doc, open, () => shown, (next) => { shown = next; if (next === b.doc) throw new Error('host') })
    a.restart()
    await vi.advanceTimersByTimeAsync(61_000)
    b.restart()
    await vi.advanceTimersByTimeAsync(1_000)
    expect(shown).toBe(c.doc)
    process.off('unhandledRejection', onError)
  })

  it('reopens again once a reopened session has lasted the quiet time', async () => {
    vi.useFakeTimers()
    const a = fake(), b = fake(), c = fake()
    let shown: RemoteOfficeDoc = a.doc
    const open = vi.fn().mockResolvedValueOnce(b.doc).mockResolvedValueOnce(c.doc)
    reopenOnRestart(a.doc, open, () => shown, (next) => { shown = next })
    a.restart()
    await vi.advanceTimersByTimeAsync(1_000)
    expect(shown).toBe(b.doc)
    await vi.advanceTimersByTimeAsync(61_000)
    b.restart()
    await vi.advanceTimersByTimeAsync(1_000)
    expect(shown).toBe(c.doc)
  })
})
