/**
 * <OfficeFile> — convenience wrapper: loads an office file from bytes,
 * detects the format from [Content_Types].xml, parses it, and hands the
 * document model to <OfficeDoc>. Accepts a promise for async usage.
 */
import { forwardRef, useEffect, useImperativeHandle, useRef, useState, type CSSProperties, type ReactElement, type Ref } from 'react'
import { OfficeDoc, type OfficeDocProps } from './OfficeDoc'
import { SlideShowError, type OfficeViewerHandle } from './present'
import type { ByteSource, HttpSource, Progress, ProtectionListener, ProtectionPolicy, WatermarkListener } from '../core/stream'
import { mergeWatermark, type WatermarkOptions } from '../core/watermark'
import type { PackageErrorCode } from '../core/package-error'
import { documentNotices, loadOfficeSource, type AnyDoc } from './loadOfficeSource'
import { requestText } from '../i18n/react'
import type { Loaded } from '../i18n/load'
import type { ViewerMessages } from '../i18n/types'
import type { MacroInfo } from '../core/macros'
import { ImportRefusal, type RefusalReason } from '../xlsx/storage/importSession'
import { pagedWorkbookOf } from './pagedDocument'
import { isStreamSource, type StreamSource } from '../stream/source'
import type { RemoteOfficeDoc } from '../stream/remote/remote-doc'
import type { StreamErrorCode } from '../stream/remote/errors'
import type { StreamClientFactory, StreamNotice } from '../stream/remote/session'

export type { AnyDoc } from './loadOfficeSource'

export interface LoadProgress extends Progress {
  status: 'loading' | 'done' | 'error'
  message?: string
}

export type OfficeFileState =
  | { status: 'loading' }
  /** `code`/`reason` are set when a spreadsheet was refused by admission
   * (`reason: 'limit'` names the applied limit; `'paged-not-yet'` is no longer produced).
   * `lang`: the language of `message`, when a `locale` was set and its text was ready. */
  | { status: 'error'; message: string; code?: PackageErrorCode | StreamErrorCode; reason?: RefusalReason; lang?: string }
  /** `notices`: user-visible load notices (e.g. saved values shown, data not shown), in `lang` as above. With a
   * `locale` they follow the document in a second state. */
  | { status: 'ready'; document: AnyDoc | RemoteOfficeDoc; notices?: readonly string[]; lang?: string }

/** A byte source, a stream source (§6.1), or a promise of either. */
export type OfficeSource = ByteSource | StreamSource | Promise<ByteSource | StreamSource>
/** Stream-session options (§8.2); ignored for byte sources. */
export interface StreamOptions {
  /** WebSocket factory (default `new WebSocket(url)`). */
  streamClient?: StreamClientFactory
  /** Where the host serves the pinned font pack (`pack.json` + TTFs). */
  streamFonts?: { baseUrl: string }
  /** Load notices and unit diagnostics of a stream session. */
  onStreamNotice?: (notice: StreamNotice) => void
  /**
   * How an XLSX stream session asks for its sheets (S4 §6.10; Stage 4b plan P1). Unset (the default) sends
   * `sheet-view@1`: server-painted tiles with selection, find, copy, resize and a11y text on a 4b server, and Stage 3's
   * units on a 4a server. `'tiles'` is 4a's opt-in (`sheet-tiles@1` only: tiles, no 4b text ops). `'units'` sends no
   * feature, as Stage 3 did.
   */
  streamSheets?: 'tiles' | 'units'
}

/**
 * Load an office file from any byte source — bytes in memory, a Blob, a
 * fetch() Response, a ReadableStream, a protected URL ({ url, headers }), a
 * Request, or a promise of any of these (e.g. fetch() itself). `onProgress`
 * reports incremental byte counts while the source is still arriving.
 */
export async function loadOfficeFile(
  source: ByteSource,
  options: {
    onProgress?: (p: Progress) => void
    onProtection?: ProtectionListener
    onWatermark?: WatermarkListener
  } = {},
): Promise<AnyDoc> {
  // Spreadsheets go through admission (object / paged / refuse); every
  // other format takes today's path unchanged. A spreadsheet that cannot load
  // as an object document rejects with a typed ImportRefusal naming the limit.
  return loadOfficeSource(source, options)
}

/** A dedicated worker (or MessagePort) running officeview's dist/worker.js. */
export interface ViewerWorkerPort {
  postMessage(message: unknown, transfer: Transferable[]): void
  addEventListener(type: 'message', listener: (event: MessageEvent) => void): void
  removeEventListener(type: 'message', listener: (event: MessageEvent) => void): void
  terminate?(): void
}

export function useOfficeFile(
  source: OfficeSource | null | undefined,
  options: StreamOptions & {
    onProgress?: (p: Progress) => void
    onProtection?: ProtectionListener
    onWatermark?: WatermarkListener
    /** Response headers of the download (dropped once the load is replaced). */
    onHeaders?: (headers: Headers, url: string) => void
    /** With `viewerWorker`, a large (paged) spreadsheet opens in that worker for the interactive viewer. */
    interactiveSheets?: boolean
    viewerWorker?: () => ViewerWorkerPort
    /** Experimental. The language of error messages and notices, as `<OfficeDoc locale>`. Read when the file settles; a change does not open it again. */
    locale?: string
    /** Experimental. The host's own text for some messages, as `<OfficeDoc messages>`. */
    messages?: Partial<ViewerMessages>
  } = {},
): OfficeFileState {
  const [state, setState] = useState<OfficeFileState>({ status: 'loading' })
  const progressRef = useRef(options.onProgress)
  progressRef.current = options.onProgress
  const protectionRef = useRef(options.onProtection)
  protectionRef.current = options.onProtection
  const watermarkRef = useRef(options.onWatermark)
  watermarkRef.current = options.onWatermark
  const headersRef = useRef(options.onHeaders)
  headersRef.current = options.onHeaders
  const workerRef = useRef(options.viewerWorker)
  workerRef.current = options.viewerWorker
  // Paged admissions route to the worker only with the flag AND a worker;
  // otherwise the load is exactly today's (compatibility mode for large files).
  const pagedRoute = Boolean(options.interactiveSheets && options.viewerWorker)
  const routeRef = useRef(pagedRoute)
  routeRef.current = pagedRoute
  // A one-shot source (Response, stream, Request, promise) is consumed by its
  // first load, so a later mode change keeps the loaded document (a worker-backed
  // one stays in the interactive viewer) instead of re-reading a drained body;
  // re-readable sources (bytes, Blob, URL) re-open under the new route.
  const streamRef = useRef(options)
  streamRef.current = options
  const routeKey = source && oneShot(source) ? null : pagedRoute
  useEffect(() => {
    let cancelled = false
    // No source: the previous cleanup released its document, so stop rendering it.
    if (!source) { setState({ status: 'loading' }); return }
    let loaded: AnyDoc | RemoteOfficeDoc | undefined
    // One controller per source: cleanup aborts the download, the spool,
    // the verification pass and the parse, and the loader releases the spool.
    const controller = new AbortController()
    setState({ status: 'loading' })
    // §6.3: the mode is the branch. A stream source (or a promise of one) opens
    // a session through the lazy remote chunk and never reaches a byte reader.
    const openRemote = (src: StreamSource) => import('../stream/remote/open').then((m) => m.openRemoteDocument(src, {
      signal: controller.signal, client: streamRef.current.streamClient, fonts: streamRef.current.streamFonts, streamSheets: streamRef.current.streamSheets,
      onNotice: (n) => { if (!cancelled) streamRef.current.onStreamNotice?.(n) },
    }))
    // Shows a message at once, or, when the host set a language or its own text, once that text is ready.
    const worded = (show: (text?: Loaded) => void) => {
      const { locale, messages } = streamRef.current
      if (locale || messages) requestText(locale, (x) => { if (!cancelled) show(x) })
      else show()
    }
    const load = (src: ByteSource | StreamSource): Promise<AnyDoc | RemoteOfficeDoc> => isStreamSource(src) ? openRemote(src) : loadLocal(src)
    // onProtection: protection events from a cancelled load are dropped: the ref
    // below always points at the latest render's callback, which would otherwise
    // tag the old policy with the current data (see the source-tagged state
    // in <OfficeFile>) and let a stale download overwrite the live policy.
    const loadLocal = (src: ByteSource) => loadOfficeSource(src, {
      signal: controller.signal,
      onProgress: (p) => progressRef.current?.(p),
      onProtection: (p) => { if (!cancelled) protectionRef.current?.(p) },
      onWatermark: (m) => { if (!cancelled) watermarkRef.current?.(m) },
      onHeaders: (h, url) => { if (!cancelled) headersRef.current?.(h, url) },
      ...(routeRef.current ? {
        paged: async (blob, ctx, release) => {
          const factory = workerRef.current
          if (!factory) return undefined
          // A factory that cannot construct a worker (no Worker global, CSP)
          // is the same outcome as a dead worker: keep compatibility mode.
          let port: ViewerWorkerPort
          try { port = factory() } catch { return undefined }
          const { openPagedWorkbook } = await import('./xlsx/pagedWorkbook')
          return openPagedWorkbook(blob, { port, profile: ctx.profile, signal: ctx.signal, ...(release ? { release } : {}) })
        },
      } : {}),
    })
    const pending = isStreamSource(source) ? openRemote(source)
      : isThenable(source) ? source.then(load)
        : loadLocal(source)
    pending
      .then((document) => {
        // A worker-backed (or remote) document belongs to this load: released with it.
        if (cancelled) { release(document); return }
        loaded = document
        setState({ status: 'ready', document })
        if (isRemote(document)) return
        const notices = documentNotices(document)
        if (notices.length) worded((x) => setState({ status: 'ready', document, notices: x?.notices(document, streamRef.current.messages) ?? notices, lang: x?.tag }))
      })
      .catch((e: unknown) => {
        if (cancelled) return
        const message = e instanceof Error ? e.message : String(e)
        const code = (e as { name?: string; code?: StreamErrorCode }).name === 'StreamSessionError' ? (e as { code: StreamErrorCode }).code : undefined
        const kind = e instanceof ImportRefusal ? { code: e.code, reason: e.reason } : code && { code }
        worded((x) => setState({ status: 'error', message: x?.error(e, streamRef.current.messages) ?? message, lang: x?.tag, ...kind }))
      })
    return () => {
      cancelled = true
      controller.abort()
      release(loaded)
    }
  }, [source, routeKey])
  return state
}

const isThenable = <T,>(s: unknown): s is Promise<T> => typeof (s as { then?: unknown } | null)?.then === 'function'
const isRemote = (d: unknown): d is RemoteOfficeDoc => (d as { kind?: unknown } | undefined)?.kind === 'remote'
const release = (d: AnyDoc | RemoteOfficeDoc | undefined) => { if (isRemote(d)) d.close(); else void pagedWorkbookOf(d)?.release() }

const oneShot = (s: OfficeSource): boolean =>
  typeof (s as { then?: unknown }).then === 'function'
  || (typeof Request !== 'undefined' && s instanceof Request)
  || (typeof Response !== 'undefined' && s instanceof Response)
  || (typeof ReadableStream !== 'undefined' && s instanceof ReadableStream)

export interface OfficeFileProps extends Omit<OfficeDocProps, 'document'>, StreamOptions {
  /** The office file: bytes, a Blob, a fetch() Response, a ReadableStream, a URL ({ url, headers }), a Request, or a promise of any of these — or a `{ kind: 'stream', url }` source that opens a server stream session (§6.1). */
  data: OfficeSource | null | undefined
  /**
   * Rendered while loading. A function form receives live progress so the
   * host can show a real bar: loading={({ loaded, total }) => <Bar pct={...} />}.
   */
  loading?: ReactElement | ((progress: Progress) => ReactElement) | null
  /** Rendered on parse error. */
  error?: (message: string) => ReactElement
  style?: CSSProperties
  className?: string
  /**
   * Resident viewer worker for large spreadsheets with `interactiveSheets`
   * (experimental), e.g. `() => new Worker(new URL('officeview/dist/worker.js',
   * import.meta.url), { type: 'module' })`. A file admitted as large then
   * opens in that worker: pages stay there and the interactive viewer reads
   * bounded windows. Without it, large files keep compatibility mode. Each
   * large document gets its own worker, terminated when the document closes.
   */
  viewerWorker?: () => ViewerWorkerPort
  /** Called once a file that carries macros is ready, with what it carries (`document.macros`). Not called for a file without macros. */
  onMacros?: (macros: readonly MacroInfo[]) => void
}

export const OfficeFile = forwardRef(function OfficeFile({
  data,
  loading,
  error,
  allowCopy = true,
  allowPrint = true,
  watermark,
  viewerWorker,
  streamClient,
  streamFonts,
  onStreamNotice,
  streamSheets,
  macroNotice = true,
  onMacros,
  ...rest
}: OfficeFileProps, ref: Ref<OfficeViewerHandle>): ReactElement {
  const [progress, setProgress] = useState<Progress | undefined>(undefined)
  // Server policy, sealed at download time. Stale loads are dropped at the
  // source (useOfficeFile ignores protection events after cleanup); the tag
  // below is a second line of defence so a policy can only ever apply to the
  // source it arrived with. Policy lives in state — not props — so there is
  // no boolean for devtools to flip. The merge below is deliberately
  // most-restrictive-wins: a server denial cannot be re-enabled from props.
  const [headerPolicy, setHeaderPolicy] = useState<{ source: OfficeSource | null | undefined; policy: ProtectionPolicy }>()
  // Same sealing rule for the watermark: it belongs to the source it arrived
  // with, so a stale download can never stamp the next document.
  const [headerMark, setHeaderMark] = useState<{
    source: OfficeSource | null | undefined
    mark: WatermarkOptions | undefined
  }>()
  // File name (spec §6.5), sealed to its source like the policy above: the
  // response's Content-Disposition or URL, or the File a promised source
  // resolves to (which reports no headers). Headers win whichever lands
  // first. The parser is lazy (out of the eager entry); a name that resolves
  // after its source was replaced is dropped so it never overwrites the live one.
  const [named, setNamed] = useState<{ source: OfficeSource | null | undefined; name: string | undefined }>()
  const current = useRef(data)
  current.current = data
  const name = (from: unknown, disposition?: string | null, keep?: boolean) => {
    const source = data
    void import('./fileName').then(({ fileNameFrom }) => current.current === source && setNamed((n) => keep && n?.source === source ? n : { source, name: fileNameFrom(from, disposition) }), () => {})
  }
  const state = useOfficeFile(data, {
    onProgress: (p) => setProgress(p),
    onProtection: (policy) => setHeaderPolicy({ source: data, policy }),
    onWatermark: (mark) => setHeaderMark({ source: data, mark }),
    onHeaders: (h, url) => name({ url }, h.get('content-disposition')),
    interactiveSheets: rest.interactiveSheets,
    viewerWorker,
    locale: rest.locale,
    messages: rest.messages,
    ...(streamClient ? { streamClient } : {}),
    ...(streamFonts ? { streamFonts } : {}),
    ...(onStreamNotice ? { onStreamNotice } : {}),
    ...(streamSheets ? { streamSheets } : {}),
  })
  // The macro report belongs to the document it was read from: one call per ready document that carries macros.
  const macrosCallback = useRef(onMacros)
  macrosCallback.current = onMacros
  const readyDocument = state.status === 'ready' ? state.document : undefined
  useEffect(() => {
    const macros = readyDocument && 'macros' in readyDocument ? readyDocument.macros : undefined
    if (macros?.length) macrosCallback.current?.(macros)
  }, [readyDocument])
  useEffect(() => { Promise.resolve(data).then((s) => { if (!isStreamSource(s)) name(s, null, true) }, () => {}) }, [data])
  const serverPolicy = headerPolicy && headerPolicy.source === data ? headerPolicy.policy : undefined
  const effectiveAllowCopy = allowCopy && (serverPolicy?.allowCopy ?? true)
  const effectiveAllowPrint = allowPrint && (serverPolicy?.allowPrint ?? true)
  // A watermark sent by the server wins over the prop: the server is the
  // authority on what a document is stamped with.
  const serverMark = headerMark && headerMark.source === data ? headerMark.mark : undefined
  const effectiveWatermark = mergeWatermark(watermark, serverMark)
  const title = rest.title ?? (named?.source === data ? named?.name : undefined)
  // The host's handle, the same object from the first render: it delegates to the viewer once the document
  // is shown (present() synchronously, inside the gesture), and a controller() asked for earlier waits for it.
  const inner = useRef<OfficeViewerHandle>(null)
  // Calls waiting for the viewer; `why` is set once none can come (load failed, unmounted). `data` is the
  // source the current state was set for: the first commit after a swap still shows the old document.
  const wait = useRef<{ why?: string; fns: Set<(why?: string) => void>; state: OfficeFileState; data: OfficeSource | null | undefined }>({ fns: new Set(), state, data })
  if (wait.current.state !== state) Object.assign(wait.current, { state, data })
  const view = () => (wait.current.data === current.current ? inner.current : null)
  const [handle] = useState<OfficeViewerHandle>(() => ({
    present: (o) => view()?.present(o) ?? Promise.reject(new SlideShowError('not-presentable')),
    controller: () => view()?.controller() ?? new Promise((resolve, reject) => {
      const go = (why?: string) => why ? reject(new Error(`not-ready: ${why}`)) : resolve(view()!.controller())
      if (wait.current.why) go(wait.current.why)
      else wait.current.fns.add(go)
    }),
  }))
  useImperativeHandle(ref, () => handle, [handle])
  const settle = (why?: string) => {
    const w = wait.current
    w.why = why
    if (!why && !view()) return
    w.fns.forEach((go) => go(why))
    w.fns.clear()
  }
  useEffect(() => settle(state.status === 'error' && wait.current.data === data ? 'load failed' : undefined))
  useEffect(() => () => settle('unmounted'), [])
  if (state.status === 'loading') {
    if (typeof loading === 'function') return loading(progress ?? { loaded: 0 })
    return <>{loading}</>
  }
  if (state.status === 'error') return error ? error(state.message) : <div role="alert" lang={state.lang}>{state.message}</div>
  const { notices } = state
  // One tree with fixed places: a notice that arrives after the document never mounts the viewer again.
  return <>
    {/* The interactive sheet view lists the notices itself. */}
    {!!notices?.length && !((rest.interactiveSheets || pagedWorkbookOf(state.document)) && 'sheets' in state.document) && <div role="status" data-officeview-notice="" lang={state.lang}>{notices.join(' · ')}</div>}
    <OfficeDoc
      ref={inner}
      document={state.document}
      __presentSource={data && !oneShot(data) && !(data as HttpSource).headers ? (data as HttpSource).url ?? data as Blob : undefined}
      allowCopy={effectiveAllowCopy}
      allowPrint={effectiveAllowPrint}
      {...(effectiveWatermark ? { watermark: effectiveWatermark } : {})}
      {...rest}
      allowMacroExecution={rest.allowMacroExecution === true && wait.current.data === data}
      macroNotice={macroNotice}
      {...(title ? { title } : {})}
    />
  </>
})

export default OfficeFile
