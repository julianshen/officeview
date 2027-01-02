/** 1d Task 4: a StreamSource routes to the lazy remote viewer (§6.3, §8.2). */
import { afterEach, describe, expect, it, vi, type Mock } from 'vitest'
import { cleanup, render, waitFor } from '@testing-library/react'
import { createRef } from 'react'
import { OfficeDoc } from '../src/components/OfficeDoc'
import { OfficeFile, useOfficeFile, type OfficeFileState } from '../src/components/OfficeFile'
import type { OfficeViewerHandle } from '../src/components/present'
import { StreamSessionError } from '../src/stream/remote/errors'
import type { RemoteOfficeDoc } from '../src/stream/remote/remote-doc'

const h = vi.hoisted(() => ({ open: vi.fn() }))
vi.mock('../src/stream/remote/open', () => ({ openRemoteDocument: (...a: unknown[]) => h.open(...a) }))

afterEach(() => { cleanup(); vi.restoreAllMocks() })

function fakeDoc(name = 'deck.pptx'): RemoteOfficeDoc & { close: Mock; paint: Mock } {
  const manifest = {
    name, kind: 'pptx', units: { count: 2, list: [{ w: 100, h: 50 }, { w: 100, h: 50 }] },
    can: { search: true, copy: false, print: true, textA11y: false, present: false, notes: false, links: false },
    caps: { copy: null, a11y: 'off', print: { maxPages: null, maxSessionPages: null } },
    recorder: { scalesBuckets: [1, 2] }, notices: [],
  }
  return {
    kind: 'remote', manifest: manifest as never,
    units: async () => manifest.units.list.map((u) => ({ widthPx: u.w, heightPx: u.h })),
    paint: vi.fn(async () => {}),
    search: () => Promise.reject(new StreamSessionError('policy-refused')),
    copy: () => Promise.reject(new StreamSessionError('policy-refused')),
    close: vi.fn(),
    ended: new Promise(() => {}),
  } as unknown as RemoteOfficeDoc & { close: Mock; paint: Mock }
}
const stream = (url = 'wss://x/stream') => ({ kind: 'stream' as const, url })
const deferred = <T,>() => { let ok!: (v: T) => void; const p = new Promise<T>((r) => { ok = r }); return { p, ok } }

describe('<OfficeFile data={StreamSource}>', () => {
  it('opens a remote document once, never fetches, and renders the remote viewer', async () => {
    const doc = fakeDoc(), fetchSpy = vi.spyOn(globalThis, 'fetch')
    const src = stream()
    // Set before the first import; the mock factory assigns h.open on import.
    h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
    const view = render(<OfficeFile data={src} watermark={{ text: 'HOSTMARK' }} />)
    await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
    expect(h.open).toHaveBeenCalledTimes(1)
    expect(h.open.mock.calls[0]![0]).toBe(src)
    expect(fetchSpy).not.toHaveBeenCalled()
    expect(view.getByRole('document')).toBeTruthy()
    // Copy and text a11y are both off in this session: the notice shows once.
    const notice = view.container.querySelectorAll('[data-officeview-notice]')
    expect([...notice].filter((n) => n.textContent?.includes("Text selection and search aren't available in this view.")).length).toBe(1)
    expect(view.container.querySelector('input')).toBeNull()
    expect(view.container.textContent).not.toContain('HOSTMARK')
    await waitFor(() => expect(doc.paint).toHaveBeenCalled())
  })
  it('Stage 3a: the text-unavailable notice is absent when copy is on', async () => {
    const doc = fakeDoc()
    ;(doc.manifest.can as { copy: boolean }).copy = true
    h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
    const view = render(<OfficeFile data={stream()} />)
    await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
    expect(view.container.textContent).not.toContain("Text selection and search aren't available in this view.")
    expect(view.container.querySelectorAll('[role="status"][data-officeview-notice]').length).toBe(1)
  })
  it('Python: a document with fresh results is shown in place of the one the host holds, which still owns both', async () => {
    const saved = fakeDoc('saved'), fresh = fakeDoc('fresh')
    let tell!: (d: RemoteOfficeDoc) => void
    const stopped = vi.fn()
    ;(saved as { onFresh?: RemoteOfficeDoc['onFresh'] }).onFresh = (listener) => { tell = listener; return stopped }
    h.open.mockReset(); h.open.mockResolvedValueOnce(saved)
    const states: OfficeFileState[] = []
    function Probe() { const s = useOfficeFile(src); states.push(s); return s.status === 'ready' ? <OfficeDoc document={s.document} /> : null }
    const src = stream()
    const view = render(<Probe />)
    await waitFor(() => expect(view.getByRole('document').getAttribute('aria-label')).toBe('saved'))
    tell(fresh)
    await waitFor(() => expect(view.getByRole('document').getAttribute('aria-label')).toBe('fresh'))
    // Nothing was opened by the view, and the host's document is the one it was given.
    expect(h.open).toHaveBeenCalledTimes(1)
    expect(states.at(-1)).toMatchObject({ status: 'ready', document: saved })
    expect(saved.close).not.toHaveBeenCalled()
    view.unmount()
    expect(stopped).toHaveBeenCalledTimes(1)
    expect(saved.close).toHaveBeenCalledTimes(1)
  })
  it('replacing the source mid-open closes the first document exactly once; unmount closes the second', async () => {
    const first = fakeDoc('a'), second = fakeDoc('b'), d1 = deferred<RemoteOfficeDoc>()
    h.open.mockReset()
    h.open.mockReturnValueOnce(d1.p).mockResolvedValueOnce(second)
    const view = render(<OfficeFile data={stream('wss://a')} />)
    await waitFor(() => expect(h.open).toHaveBeenCalledTimes(1))
    view.rerender(<OfficeFile data={stream('wss://b')} />)
    await waitFor(() => expect(h.open).toHaveBeenCalledTimes(2))
    d1.ok(first)
    await waitFor(() => expect(first.close).toHaveBeenCalledTimes(1))
    await waitFor(() => expect(view.getByRole('document').getAttribute('aria-label')).toBe('b'))
    view.unmount()
    expect(second.close).toHaveBeenCalledTimes(1)
    expect(first.close).toHaveBeenCalledTimes(1)
  })
  it('a session the server no longer holds is opened again from the same source, once; any other end is left ended', async () => {
    const ending = (name: string) => { const d = deferred<StreamSessionError | undefined>(); return Object.assign(fakeDoc(name), { ended: d.p, end: d.ok }) }
    const restart = () => new StreamSessionError('connect-failed', 'the server is restarting', { reopen: true })
    const first = ending('first'), second = ending('second'), third = ending('third')
    const src = { kind: 'stream' as const, url: 'wss://x/stream', token: 't' }, notices: string[] = []
    h.open.mockReset()
    // The new server is not up at the first try.
    h.open.mockResolvedValueOnce(first).mockRejectedValueOnce(new StreamSessionError('connect-failed')).mockResolvedValueOnce(second).mockResolvedValueOnce(third)
    const view = render(<OfficeFile data={src} onStreamNotice={(n) => notices.push(n.code)} />)
    await waitFor(() => expect(view.getByRole('document').getAttribute('aria-label')).toBe('first'))
    first.end(restart())
    await waitFor(() => expect(view.getByRole('document').getAttribute('aria-label')).toBe('second'), { timeout: 6000 })
    expect(h.open).toHaveBeenCalledTimes(3)
    for (const call of h.open.mock.calls) expect(call[0]).toBe(src)
    expect(first.close).toHaveBeenCalledTimes(1)
    expect(notices).toEqual(['reopened'])
    expect(view.container.querySelector('[data-stream-error]')).toBeNull()
    // The new session goes the same way at once: it is not reopened again, and the ended message shows.
    second.end(restart())
    await waitFor(() => expect(view.container.querySelector('[data-stream-error="connect-failed"]')).not.toBeNull())
    await new Promise((r) => setTimeout(r, 800))
    expect(h.open).toHaveBeenCalledTimes(3)
    view.unmount()

    // An end that says nothing of a restart (the host revoked the viewer) opens nothing.
    const revoked = ending('revoked')
    h.open.mockReset(); h.open.mockResolvedValueOnce(revoked)
    const other = render(<OfficeFile data={stream()} />)
    await waitFor(() => expect(other.getByRole('document').getAttribute('aria-label')).toBe('revoked'))
    revoked.end(new StreamSessionError('revoked'))
    await waitFor(() => expect(other.container.querySelector('[data-stream-error="revoked"]')).not.toBeNull())
    await new Promise((r) => setTimeout(r, 800))
    expect(h.open).toHaveBeenCalledTimes(1)
  }, 15_000)
  it('a reopen that the server refuses leaves the ended view, and an unmount during the wait opens nothing', async () => {
    const ending = (name: string) => { const d = deferred<StreamSessionError | undefined>(); return Object.assign(fakeDoc(name), { ended: d.p, end: d.ok }) }
    const restart = () => new StreamSessionError('auth-failed', 'auth-failed', { reopen: true })
    const first = ending('first')
    h.open.mockReset()
    h.open.mockResolvedValueOnce(first).mockRejectedValueOnce(new StreamSessionError('auth-failed'))
    const view = render(<OfficeFile data={stream()} />)
    await waitFor(() => expect(view.getByRole('document').getAttribute('aria-label')).toBe('first'))
    first.end(restart())
    await waitFor(() => expect(h.open).toHaveBeenCalledTimes(2), { timeout: 3000 })
    await new Promise((r) => setTimeout(r, 2500))
    expect(h.open).toHaveBeenCalledTimes(2)
    expect(view.container.querySelector('[data-stream-error="auth-failed"]')).not.toBeNull()
    view.unmount()

    const gone = ending('gone')
    h.open.mockReset(); h.open.mockResolvedValueOnce(gone)
    const brief = render(<OfficeFile data={stream()} />)
    await waitFor(() => expect(brief.getByRole('document').getAttribute('aria-label')).toBe('gone'))
    gone.end(restart())
    brief.unmount()
    await new Promise((r) => setTimeout(r, 800))
    expect(h.open).toHaveBeenCalledTimes(1)
  }, 15_000)
  it('present() on a remote document rejects not-presentable', async () => {
    h.open.mockReset(); h.open.mockResolvedValueOnce(fakeDoc())
    const ref = createRef<OfficeViewerHandle>()
    const view = render(<OfficeFile ref={ref} data={stream()} />)
    await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
    await expect(ref.current!.present()).rejects.toMatchObject({ code: 'not-presentable' })
  })
  it('controller() over a stream resolves to a working units controller', async () => {
    const doc = fakeDoc()
    ;(doc.manifest.can as { copy: boolean }).copy = true
    ;(doc as { copy: unknown }).copy = vi.fn(async () => 'page one')
    h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
    const ref = createRef<OfficeViewerHandle>()
    const view = render(<OfficeFile ref={ref} data={stream()} />)
    await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
    const c = await ref.current!.controller()
    expect(await c.outline()).toEqual({ kind: 'slides', count: 2, copyAllowed: true, hidden: [] })
    expect(await c.text({ slide: 1 })).toEqual({ text: 'page one' })
    expect(doc.copy).toHaveBeenCalledWith({ anchor: { unit: 1, x: 0, y: 0 }, focus: { unit: 1, x: 100, y: 50 } })
    expect(c.where()).toMatchObject({ kind: 'slides', count: 2, presenting: false })
  })
  it('a typed session error becomes an error state carrying its code', async () => {
    h.open.mockReset(); h.open.mockRejectedValueOnce(new StreamSessionError('auth-failed'))
    let last: OfficeFileState | undefined
    const src = stream()
    const Probe = () => { last = useOfficeFile(src); return null }
    render(<Probe />)
    await waitFor(() => expect(last?.status).toBe('error'))
    expect(last).toMatchObject({ status: 'error', code: 'auth-failed' })
  })
  it('a session that ends after the view is shown surfaces its typed code once', async () => {
    const doc = fakeDoc()
    let end!: (e: StreamSessionError) => void
    ;(doc as { ended: Promise<StreamSessionError> }).ended = new Promise((r) => { end = r })
    h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
    const view = render(<OfficeFile data={stream()} />)
    await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
    end(new StreamSessionError('revoked'))
    await waitFor(() => expect(view.container.querySelector('[data-stream-error="revoked"]')).toBeTruthy())
    expect(view.getAllByRole('alert').length).toBe(1)
  })
  it('review 6: denied print marks the themed instance root the print guard matches', async () => {
    const doc = fakeDoc()
    ;(doc.manifest.can as { print: boolean }).print = false
    h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
    const view = render(<OfficeFile data={stream()} />)
    await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
    expect(view.container.querySelector('[data-ov-theme-root][data-ov-instance][data-ov-print="false"]')).toBeTruthy()
  })
  it('Stage 3b: the screen never prints — the root stays guarded, beforeprint paints nothing', async () => {
    // An IntersectionObserver that never fires: no unit nears the viewport.
    vi.stubGlobal('IntersectionObserver', class { observe() {} disconnect() {} })
    try {
      const doc = fakeDoc()
      h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
      const view = render(<OfficeFile data={stream()} />)
      await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
      const root = () => view.container.querySelector('[data-ov-theme-root][data-ov-instance]')!
      expect(root().getAttribute('data-ov-print')).toBe('false')
      window.dispatchEvent(new Event('beforeprint'))
      await new Promise((r) => setTimeout(r, 20))
      expect(doc.paint).not.toHaveBeenCalled()
      expect(root().getAttribute('data-ov-print')).toBe('false')
    } finally { vi.unstubAllGlobals() }
  })
  it('Stage 3b: Ctrl/Cmd+P never prints the screen canvases', async () => {
    vi.stubGlobal('IntersectionObserver', class { observe() {} disconnect() {} })
    const print = vi.spyOn(window, 'print').mockImplementation(() => {})
    try {
      const doc = fakeDoc()
      h.open.mockReset(); h.open.mockResolvedValueOnce(doc)
      const view = render(<OfficeFile data={stream()} />)
      await waitFor(() => expect(view.container.querySelectorAll('canvas').length).toBe(2))
      const root = view.container.querySelector('[data-ov-theme-root][data-ov-instance]')!
      const ev = new KeyboardEvent('keydown', { key: 'p', ctrlKey: true, bubbles: true, cancelable: true })
      root.dispatchEvent(ev)
      expect(ev.defaultPrevented).toBe(true)
      await new Promise((r) => setTimeout(r, 20))
      expect(print).not.toHaveBeenCalled()
      expect(doc.paint).not.toHaveBeenCalled()
      expect(root.getAttribute('data-ov-print')).toBe('false')
    } finally { vi.unstubAllGlobals() }
  })
})
