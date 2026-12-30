/**
 * The eager slideshow start (slideshow spec 4.1, 4.2, 8): the host handle
 * types, the per-document show coordinator and the synchronous start
 * sequence. Everything after the chunk import lives in src/slideshow (lazy).
 *
 * Bytes here are measured against the eager budget: keep it lean, and keep
 * comments off class members, object-literal properties and JSX props
 * (the library build keeps those verbatim; slideshow plan S1-1).
 */
import type { DocxDocument } from '../docx/types'
import type { XlsxDocument } from '../xlsx/types'
import type { PptxDocument, PptxPackageHandle } from '../pptx/types'
import type { SlideShowDiagnostic } from '../slideshow/types'
import type { WatermarkOptions } from '../core/watermark'
import type { RemoteOfficeDoc } from '../stream/remote/remote-doc'
import type { ViewerController } from './controller/types'
import { pptxPackageHandle } from '../pptx/parse'
import type { TextSource } from '../i18n/types'

export type { SlideShowDiagnostic }

export type SlideShowErrorCode = 'gesture-required' | 'not-presentable' | 'already-presenting' | 'load-failed' | 'cancelled' | 'invalid-slide'

export class SlideShowError extends Error {
  constructor(readonly code: SlideShowErrorCode, message: string = code) {
    super(message)
  }
}

export interface PresentOptions {
  /** A number is a slide index; on a streamed deck it counts the shown slides only (hidden left out). */
  from?: 'beginning' | 'current' | number
  /** 'auto' (default): Presenter View when a second screen can be used, else audience only. */
  presenterView?: boolean | 'auto'
}

export interface SlideShowSession {
  /** 0-based. Local deck: deck order (hidden slides keep their index). Streamed deck: over the shown slides only (hidden not counted). */
  readonly slideIndex: number
  /** Click checkpoint within the slide. */
  readonly buildIndex: number
  readonly surface: 'fullscreen' | 'in-window'
  readonly presenter: 'window' | 'swap' | 'none'
  next(): void
  previous(): void
  goTo(slideIndex: number): void
  /** Idempotent. */
  exit(): void
  /** Resolves exactly once when the show exits for any reason; never rejects. */
  readonly ended: Promise<void>
}

/** The `ref` handle of `OfficeDoc` and `OfficeFile`. */
export interface OfficeViewerHandle {
  /** Call synchronously inside a user-gesture handler (spec 4.2). */
  present(opts?: PresentOptions): Promise<SlideShowSession>
  controller(): Promise<ViewerController>
}

/** Window Management (spec 5.1), not yet in the TypeScript DOM lib. */
export interface ScreenLike { availLeft?: number; availTop?: number; availWidth: number; availHeight: number; left?: number; top?: number; width?: number; height?: number; isPrimary?: boolean; isInternal?: boolean; label?: string }
export interface ScreenDetails { readonly screens: readonly ScreenLike[]; readonly currentScreen?: ScreenLike }
export type PresentFullscreenOptions = FullscreenOptions & { screen?: ScreenLike }
/** What the preload hint prepared for the synchronous start: popup placement features and the audience screen. */
export interface PreparedPlacement { popupFeatures: string; audienceScreen?: ScreenLike; presenterScreen?: ScreenLike }

export interface PresentPlatform {
  hasActivation(win: Window): boolean | undefined
  requestFullscreen(el: Element, options?: PresentFullscreenOptions): Promise<void>
  exitFullscreen(doc: Document): Promise<void>
  fullscreenElement(doc: Document): Element | null
  open(win: Window, url: string, features: string): Window | null
}

// async: a missing or throwing requestFullscreen becomes a rejection (in-window).
// Screen details for placement are read lazily from the document's own window
// (src/slideshow/presenter/screens.ts grantedScreenDetails), not here.
export const defaultPlatform: PresentPlatform = {
  hasActivation: (w) => (w.navigator as { userActivation?: { isActive: boolean } }).userActivation?.isActive,
  requestFullscreen: async (el, o) => el.requestFullscreen(o),
  exitFullscreen: (d) => d.exitFullscreen(),
  fullscreenElement: (d) => d.fullscreenElement,
  open: (w, u, f) => w.open(u, '_blank', f),
}

/**
 * Per document: the placement the preload hint prepared (spec 5.1; S2-3
 * fills it), so the synchronous start can open the popup on the presenter's
 * screen and request full screen on the audience screen without awaiting.
 */
export const preparedPlacement = new WeakMap<Document, PreparedPlacement>()

export interface ShowToken {
  release(): void
  readonly released: boolean
  /** True for the token's host element or a descendant. */
  owns(el: Element | null): boolean
}

const tokens = new WeakMap<Document, ShowToken>()

/** One show per document: undefined while another start or show holds the token. */
export function acquireShowToken(host: HTMLElement): ShowToken | undefined {
  const d = host.ownerDocument
  if (tokens.has(d)) return
  const t = {
    released: false,
    release() {
      tokens.get(d) == t && tokens.delete(d)
      t.released = true
    },
    owns: (el: Element | null) => !!el && host.contains(el),
  }
  tokens.set(d, t)
  return t
}

/** Bytes, a Blob or a URL the viewer can read again; undefined for one-shot sources. */
export type ReexportableSource = Blob | ArrayBuffer | Uint8Array | string

export type RunningShow = SlideShowSession & { readonly state: { readonly order: readonly number[] } }

export interface SlideShowCallbacks {
  onStart?(session: RunningShow): void
  onEnd?(): void
  onSlideChange?(slideIndex: number, buildIndex: number): void
  onDiagnostic?(d: SlideShowDiagnostic): void
  currentSlide(): number
  restoreFocus(): void
  scrollToSlide(i: number): void
}

export type SlideShowMotion = 'auto' | 'full' | 'reduced'

/** What the eager start hands the lazy chunk (`runShow`, src/slideshow). */
export interface ShowStart {
  doc: PptxDocument
  handle?: PptxPackageHandle
  source?: ReexportableSource
  host: HTMLElement
  token: ShowToken
  platform: PresentPlatform
  /** The synchronous request's outcome, so a late refusal reaches the session. */
  fullscreen: Promise<'entered' | 'refused'>
  /** Only from a new user gesture ("Click for full screen"); defaults to the prepared audience screen. */
  retryFullscreen(options?: PresentFullscreenOptions): Promise<'entered' | 'refused'>
  /** The provisional presenter window opened in the gesture: undefined when not wanted, null (or closed) when blocked. */
  popup?: Window | null
  from: 'beginning' | 'current' | number
  presenterView?: boolean | 'auto'
  motion: SlideShowMotion
  watermark?: WatermarkOptions
  /** The viewer's copy policy (PR #18 review 8): false keeps slide text out of the selectable offscreen list. */
  allowCopy?: boolean
  /** The interface text at the start, which the show keeps to its end. */
  text?: TextSource
  /** Draw equations as math (OfficeDoc's `officeMath`); otherwise each keeps the picture Office saved. */
  officeMath?: boolean
  /** @internal Where the math font's bytes come from (tests); default the bundled font. */
  mathFont?: () => Promise<ArrayBuffer | Uint8Array>
  callbacks: SlideShowCallbacks
  /** Aborted when the show must end: Esc, browser full-screen exit, unmount, document change, allowPresent=false. */
  signal: AbortSignal
  generation: number
  isCurrent(): boolean
  /** Exit cleanup, exactly once: (popup,) full screen if owned, hide the host, release the token. */
  cleanup(): void
}

export interface PresentRequest {
  /** OfficeDoc's `OfficeDocSource`, named from its parts: the remote path (show.ts) must not reach OfficeDoc.tsx. */
  doc: DocxDocument | XlsxDocument | PptxDocument | RemoteOfficeDoc
  host: HTMLElement
  opts?: PresentOptions
  platform: PresentPlatform
  generation: number
  source?: ReexportableSource
  /** The viewer's events; the lazy chunk supplies any viewer navigation left out (slide in view, scroll, focus restore). */
  callbacks: Partial<SlideShowCallbacks>
  allow: boolean
  motion: SlideShowMotion
  watermark?: WatermarkOptions
  allowCopy?: boolean
  /** The interface text at the start of the show. */
  text?: TextSource
  /** Draw equations as math (OfficeDoc's `officeMath`). */
  officeMath?: boolean
  /** The viewer's document epoch: aborting it cancels the start or ends the show. */
  signal?: AbortSignal
  launch?: ShowLaunch
}

/** @internal Tests defer or fail the chunk through this. */
export const showLoader = { load: () => import('../slideshow') }

/** The start handed to a launch once its chunk has loaded. */
export type ShowHandoff = Omit<ShowStart, 'doc' | 'handle' | 'source' | 'isCurrent' | 'callbacks'> & { callbacks: Partial<SlideShowCallbacks> }

/**
 * A caller-prepared start (a streamed deck, stream/remote/present-start.ts):
 * the caller has already made its own document checks; this loads its lazy
 * runner. The shared prologue (allow, activation, token, popup per
 * `opts.presenterView`, full screen, host, cleanup) stays here; the eager
 * start knows nothing else about the document.
 */
export type ShowLaunch = () => Promise<(s: ShowHandoff) => Promise<SlideShowSession>>

/**
 * The start sequence. Everything up to the import runs synchronously inside
 * the caller's gesture: checks, token, show the host, requestFullscreen.
 */
export function startPresent(req: PresentRequest): Promise<SlideShowSession> {
  const { doc, host, opts = {}, platform: P } = req
  const from = opts.from ?? 'beginning'
  const d = host.ownerDocument, w = d.defaultView!
  const L = req.launch
  const code: SlideShowErrorCode | 0 = !req.allow || !(L || 'slides' in doc) ? 'not-presentable'
    : typeof from == 'number' && !(L || (doc as PptxDocument).slides[from]) ? 'invalid-slide'
    : P.hasActivation(w) === false ? 'gesture-required' : 0
  const token = code ? 0 : acquireShowToken(host)
  if (!token) return Promise.reject(new SlideShowError(code || 'already-presenting'))
  // Spec 4.1: the presenter popup first, then full screen, in the same gesture.
  // 'auto' wants it only with a prepared audience screen (window-management already
  // granted), so a plain start never spends its activation on a popup (controller ruling).
  const pv = opts.presenterView ?? 'auto', placed = preparedPlacement.get(d), screen = placed?.audienceScreen
  // A throwing open is a blocked popup, so the token is never held by a dead start.
  let popup: Window | null | undefined = null
  try {
    popup = pv === true || pv == 'auto' && screen ? P.open(w, 'about:blank', placed?.popupFeatures ?? 'popup') : undefined
  } catch {}
  let done: unknown, handed: unknown, entered: unknown
  const ac = new AbortController(), signal = ac.signal
  const end = () => ac.abort()
  const exit = () => {
    token.owns(P.fullscreenElement(d)) && P.exitFullscreen(d).catch(end)
  }
  // A start can fail before the browser has entered full screen: a request
  // still in flight exits when it settles (`retryFullscreen`).
  const cleanup = () => {
    if (done) return
    done = 1
    end()
    popup?.close()
    exit()
    host.style.visibility = 'hidden'
    token.release()
  }
  req.signal?.addEventListener('abort', end, { signal })
  // The opener unloading (even during load) takes the provisional popup with it.
  popup && w?.addEventListener('pagehide', () => popup!.close(), { signal })
  d.addEventListener('fullscreenchange', () => {
    const el = P.fullscreenElement(d)
    el ? token.owns(el) && (entered = 1) : entered && end()
  }, { signal })
  host.onkeydown = (e) => {
    e.stopPropagation()
    e.key == 'Escape' && end()
  }
  host.style.visibility = 'visible'
  const back = d.activeElement
  // A request (the first or a retry) that succeeds after the show ended leaves full screen at once.
  // The prepared audience screen only with Presenter View's window: audience-only stays on this screen.
  const retryFullscreen = (o = popup ? { screen } : void 0) => P.requestFullscreen(host, o).then(() => (done && exit(), 'entered' as const), () => 'refused' as const)
  const fullscreen = retryFullscreen()
  host.focus()
  return Promise.race([
    new Promise<never>((_, no) => signal.addEventListener('abort', () => handed || no(new SlideShowError('cancelled')))),
    (L ? L() : showLoader.load().then((m) => (s: ShowHandoff) => m.runShow({ ...s, doc: doc as PptxDocument, handle: pptxPackageHandle(doc as PptxDocument), callbacks: { ...m.viewerCallbacks(host, back), ...s.callbacks } }))).then((run) => {
      if (signal.aborted) return
      handed = 1
      return run({ ...req, ...opts, token, fullscreen, retryFullscreen, from, signal, cleanup, popup })
    }),
  ]).catch((e) => {
    cleanup()
    throw e instanceof SlideShowError ? e : new SlideShowError('load-failed', 'Slideshow could not load. Reload to retry.')
  }) as Promise<SlideShowSession>
}
