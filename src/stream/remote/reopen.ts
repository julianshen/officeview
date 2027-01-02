/** Opening a stream session again after the server let go of it. Loaded lazily by `useOfficeFile`, once a stream document is showing. */
import type { RemoteOfficeDoc } from './remote-doc'

/** Waits before each try to open a stream session again: the new server may still be starting. */
const REOPEN_DELAYS_MS = [500, 2000, 5000]
/** A reopened session that ends the same way sooner than this is not reopened. */
const REOPEN_QUIET_MS = 60_000

/**
 * A stream session the server no longer holds (`StreamSessionError.reopen`: the server restarted, or refused the
 * resume after a drop) is opened again from the same source, so a deployment's rolling restart is a short pause for
 * the reader, not an error to reload from. Once per session that had opened: a new session that ends the same way
 * within `REOPEN_QUIET_MS` is left ended, so a server that keeps dropping sessions is not met with a loop. While the
 * new server comes up a failed connection is tried again, `REOPEN_DELAYS_MS.length` times in all. A source whose
 * token cannot be used twice ends as it would have: the ended view stays, with its message.
 */
/**
 * `open` opens the same source again; `shown` is the document the host shows now (undefined once it is unmounted);
 * `swap` shows `next` in place of the ended document, which is closed here first.
 */
export function reopenOnRestart(first: RemoteOfficeDoc, open: () => Promise<RemoteOfficeDoc>, shown: () => unknown, swap: (next: RemoteOfficeDoc) => void): void {
  let lastReopen = -Infinity
  const watch = (doc: RemoteOfficeDoc) => {
    void doc.ended.then(async (e) => {
      if (!e?.reopen || shown() !== doc) return
      if (performance.now() - lastReopen < REOPEN_QUIET_MS) return
      for (const delay of REOPEN_DELAYS_MS) {
        await new Promise<void>((r) => setTimeout(r, delay))
        if (shown() !== doc) return
        let next: RemoteOfficeDoc
        try { next = await open() } catch (err) {
          // Only "could not connect" is worth another try; a refusal is the server's answer.
          if (shown() === doc && (err as { code?: unknown } | undefined)?.code === 'connect-failed') continue
          return
        }
        if (shown() !== doc) { next.close(); return }
        doc.close()
        // The quiet time runs from here, not from the restart: an open that itself took a minute must not leave the
        // new session free to be reopened at once.
        lastReopen = performance.now()
        // Watched before it is shown: a host callback that throws in `swap` must not leave it unwatched.
        watch(next)
        swap(next)
        return
      }
    })
  }
  watch(first)
}
