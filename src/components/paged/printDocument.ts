import type { PageSpec, Paintable } from '../../render/paint'
import { PdfWriter, PX_TO_PT, rgbOf, zlibDeflate } from '../../print/pdf'

// Same raster scale and axis ceiling as InteractiveSheetDoc.tsx's print path
// (its PRINT_SCALE and PRINT_MAX_AXIS).
export const PRINT_SCALE = 2
export const PRINT_MAX_AXIS = 16384
export const PRINT_MAX_BYTES = 64 * 1024 * 1024
export const PRINT_JOB_MAX_DECODED = 1024 * 1024 * 1024
export const PRINT_JOB_MAX_BLOB_BYTES = 192 * 1024 * 1024
export type PrintPlan = { kind: 'ok'; scale: 1 | 2 } | { kind: 'refused'; reason: 'too-large' }
/** `decoded` bounds what a browser decodes at once when the pages print as images. A PDF holds its pages compressed
 * and is read a page at a time, so there (`pdf`) the sum only picks the scale: past it the job prints at scale 1. */
export function planPrintJob(specs: readonly PageSpec[], budgets = {
  decoded: PRINT_JOB_MAX_DECODED, workspace: PRINT_MAX_BYTES, maxAxis: PRINT_MAX_AXIS,
}, pdf = false): PrintPlan {
  for (const scale of [PRINT_SCALE, 1] as const) {
    let total = 0
    if (specs.every(({ widthPx, heightPx }) => {
      const w = Math.ceil(widthPx * scale), h = Math.ceil(heightPx * scale)
      const bytes = w * h * 4
      total += bytes
      return w > 0 && h > 0 && w <= budgets.maxAxis && h <= budgets.maxAxis &&
        bytes <= budgets.workspace && (total <= budgets.decoded || (pdf && scale === 1))
    })) return { kind: 'ok', scale }
  }
  return { kind: 'refused', reason: 'too-large' }
}
function sizes(specs: readonly PageSpec[]): PageSpec[] {
  return [...new Map(specs.map(s => [`${s.widthPx},${s.heightPx}`, s])).values()]
}
/** Older engines without named pages use one enclosing page size, with each
 * smaller page centred inside it rather than stretched or cropped. */
export function pageRules(specs: readonly PageSpec[], namedPages: boolean): string {
  const distinct = sizes(specs)
  if (namedPages) return distinct.map((s, n) => `@page p${n} { size: ${s.widthPx}px ${s.heightPx}px; margin: 0 }
img[data-page="p${n}"] { page: p${n}; display: block; width: ${s.widthPx}px; height: ${s.heightPx}px; break-after: page }`).join('\n')
  const w = distinct.reduce((max, s) => Math.max(max, s.widthPx), 0)
  const h = distinct.reduce((max, s) => Math.max(max, s.heightPx), 0)
  return `@page { size: ${w}px ${h}px; margin: 0 }
img { display: block; width: ${w}px; height: ${h}px; object-fit: contain; break-after: page }`
}
export interface PrintJob { frame: HTMLIFrameElement; dispose(): void }
/** Why nothing was printed. The caller words it. */
export type PrintProblem = 'too-large' | 'failed'
/** The shared hidden-iframe print surface. Pages arrive one at a time through
 * `produce` so a caller can rasterize lazily (one canvas) while a caller that
 * already holds blobs just hands them over; abort and the blob ceiling are
 * checked here after every page either way. */
async function printSurface(specs: readonly PageSpec[], themeRoot: HTMLElement, opts: {
  signal: AbortSignal; title?: string; printLabel?: string; onNotice(problem: PrintProblem): void
}, produce: (index: number) => Promise<Blob | null>, release?: () => void): Promise<PrintJob | null> {
  const doc = themeRoot.ownerDocument, host = doc.defaultView!
  const frame = doc.createElement('iframe')
  frame.setAttribute('aria-hidden', 'true'); frame.tabIndex = -1
  frame.setAttribute('data-officeview-print-frame', '')
  frame.style.cssText = 'position:fixed;width:1px;height:1px;opacity:0;pointer-events:none;border:0'
  const urls: string[] = []
  let disposed = false, stopWaiting: (() => void) | undefined, unask = () => {}
  const dispose = () => {
    if (disposed) return
    disposed = true
    stopWaiting?.()
    unask()
    opts.signal.removeEventListener('abort', dispose)
    host.removeEventListener('afterprint', dispose)
    frame.contentWindow?.removeEventListener('afterprint', dispose)
    frame.remove()
    for (const url of urls) URL.revokeObjectURL(url)
    urls.length = 0
    release?.()
  }
  opts.signal.addEventListener('abort', dispose, {once: true})
  const job = {frame, dispose}
  try {
    themeRoot.appendChild(frame)
    const inner = frame.contentDocument!, win = frame.contentWindow!
    host.addEventListener('afterprint', dispose)
    win.addEventListener('afterprint', dispose)
    inner.title = opts.title ?? ''
    const style = inner.createElement('style')
    style.textContent = 'html,body { margin:0; padding:0; background:white }\n' +
      pageRules(specs, !!host.CSS?.supports('page', 'p0')) + '\nimg:last-child { break-after:auto }'
    inner.head.append(style)
    const pageNames = new Map(sizes(specs).map((s, n) => [`${s.widthPx},${s.heightPx}`, `p${n}`]))
    let blobBytes = 0
    for (const [index, spec] of specs.entries()) {
      if (disposed || opts.signal.aborted) { dispose(); return null }
      const blob = await produce(index)
      if (disposed || opts.signal.aborted) { dispose(); return null }
      if (!blob) throw new Error('Page rasterization failed')
      blobBytes += blob.size
      if (blobBytes > PRINT_JOB_MAX_BLOB_BYTES) { dispose(); opts.onNotice('too-large'); return null }
      const url = URL.createObjectURL(blob)
      urls.push(url)
      const img = inner.createElement('img')
      img.dataset.page = pageNames.get(`${spec.widthPx},${spec.heightPx}`)!
      await new Promise<void>((resolve, reject) => {
        const done = (error?: Error) => {
          img.removeEventListener('load', loaded); img.removeEventListener('error', failed)
          stopWaiting = undefined
          error ? reject(error) : resolve()
        }
        const loaded = () => done(), failed = () => done(new Error('Page image failed to load'))
        stopWaiting = () => done()
        img.addEventListener('load', loaded, {once: true}); img.addEventListener('error', failed, {once: true})
        img.src = url
        inner.body.append(img)
      })
      if (disposed || opts.signal.aborted) { dispose(); return null }
    }
    unask = printInTap(win, doc, opts.signal, opts.printLabel)
    return job
  } catch {
    const cancelled = disposed || opts.signal.aborted
    dispose()
    if (!cancelled) opts.onNotice('failed')
    return null
  }
}

/** Whether this browser can print a PDF shown in a frame. Phones and tablets say yes and then print the frame as a
 * picture of its first page, or nothing, so a touch-first device keeps the image pages. */
export function canPrintPdf(host: Window): boolean {
  const nav = host.navigator as Navigator & { pdfViewerEnabled?: boolean; userAgentData?: { mobile?: boolean } }
  if (nav.pdfViewerEnabled !== true) return false
  if (nav.userAgentData?.mobile) return false
  return !(/Android|iPhone|iPad|iPod/.test(nav.userAgent) || (nav.maxTouchPoints > 1 && /Macintosh/.test(nav.userAgent)))
}

/** A phone or a tablet (iPadOS reports a desktop Mac with touch). */
function handheld(nav: Navigator & { userAgentData?: { mobile?: boolean } }): boolean {
  return nav.userAgentData?.mobile === true || /Mobi|Android|iPhone|iPad|iPod/i.test(nav.userAgent ?? '') || (/Macintosh/.test(nav.userAgent ?? '') && (nav.maxTouchPoints ?? 0) > 1)
}

/**
 * Prints `target` now, or after one tap. A phone's browser prints from a script only inside a tap: by the time the
 * pages are ready that tap is spent, and Safari then asks about "printing automatically" or does nothing at all. So
 * where the tap is spent on a phone, a Print button over the page takes a fresh one and prints inside it. The button
 * goes with the job: `signal` and the returned function both remove it.
 */
function printInTap(target: Window, host: Document, signal: AbortSignal, label = 'Print'): () => void {
  const view = host.defaultView
  const tap = (view?.navigator as (Navigator & { userActivation?: { isActive: boolean } }) | undefined)?.userActivation
  if (!view || !tap || tap.isActive || !handheld(view.navigator)) { target.print(); return () => {} }
  const button = host.createElement('button')
  button.type = 'button'
  button.textContent = label
  button.setAttribute('data-officeview-print-confirm', '')
  button.style.cssText = 'position:fixed;left:50%;bottom:max(24px,env(safe-area-inset-bottom));transform:translateX(-50%);z-index:2147483647;'
    + 'min-width:160px;min-height:48px;padding:0 28px;border:0;border-radius:24px;background:#1a1a1a;color:#fff;'
    + 'font:600 17px system-ui,sans-serif;box-shadow:0 4px 16px rgba(0,0,0,.35)'
  const remove = () => { signal.removeEventListener('abort', remove); button.remove() }
  button.addEventListener('click', () => { remove(); try { target.print() } catch { /* the frame went away with its job */ } }, { once: true })
  signal.addEventListener('abort', remove, { once: true })
  host.body.append(button)
  button.focus({ preventScroll: true })
  return remove
}

/**
 * Whether a print here goes out from the viewer's own frame: the PDF where the browser prints PDFs, and on a phone or
 * a tablet the page images (their browsers print a frame of images, and nothing else of theirs prints a viewer alone).
 */
export function printsFromFrame(host: Window): boolean {
  return canPrintPdf(host) || handheld(host.navigator)
}

/** The pages a job prints: a unit that knows its paper pages (an Excel sheet) gives those, any other unit is one page. */
export function printPagesOf(units: readonly Paintable[]): Paintable[] {
  return units.flatMap(unit => {
    if (unit.refusal?.length || !unit.printPages) return [unit]
    const pages = unit.printPages()
    return pages.length ? pages : [unit]
  })
}

interface PixelPage extends PageSpec { /** Raster size and its opaque pixels, RGBA. */ width: number; height: number; rgba: Uint8ClampedArray | Uint8Array }
type SurfaceOptions = { signal: AbortSignal; title?: string; /** The word for Print, on the button a phone shows when its browser wants a tap to print. */ printLabel?: string; onNotice(problem: PrintProblem): void }
const live = new WeakMap<Document, PrintJob>()
/** How long the PDF frame may take to load before the job prints as image pages instead. */
export const PDF_FRAME_LOAD_MS = 10_000

/**
 * The PDF print surface: the pages are written into one PDF, each at its own
 * size, and that PDF prints from a hidden frame. The browser's print dialog
 * then deals with real pages, so no image can spill onto a second sheet or
 * leave a blank one behind, whatever the paper and the host page's CSS.
 * Resolves `'unprintable'` when the frame cannot be printed here (the caller
 * falls back to image pages); the frame lives until the next job, an abort or
 * `dispose`, because a PDF frame reports no dependable `afterprint`.
 */
async function pdfSurface(count: number, themeRoot: HTMLElement, opts: SurfaceOptions, produce: (index: number) => Promise<PixelPage | null | 'unprintable'>, release?: () => void): Promise<PrintJob | null | 'unprintable'> {
  const doc = themeRoot.ownerDocument
  let url: string | undefined, frame: HTMLIFrameElement | undefined, disposed = false, stopWaiting: (() => void) | undefined
  const dispose = () => {
    if (disposed) return
    disposed = true
    stopWaiting?.()
    opts.signal.removeEventListener('abort', dispose)
    frame?.remove()
    if (url) URL.revokeObjectURL(url)
    if (frame && live.get(doc)?.frame === frame) live.delete(doc)
    release?.()
  }
  opts.signal.addEventListener('abort', dispose, {once: true})
  const gone = () => disposed || opts.signal.aborted
  try {
    const writer = new PdfWriter(opts.title)
    for (let index = 0; index < count; index++) {
      if (gone()) { dispose(); return null }
      const page = await produce(index)
      if (gone()) { dispose(); return null }
      if (page === 'unprintable') { dispose(); return 'unprintable' }
      if (!page) throw new Error('Page rasterization failed')
      const flate = await zlibDeflate(rgbOf(page.rgba))
      if (gone()) { dispose(); return null }
      writer.addPage({ widthPt: page.widthPx * PX_TO_PT, heightPt: page.heightPx * PX_TO_PT, width: page.width, height: page.height, flate })
      if (writer.bytes > PRINT_JOB_MAX_BLOB_BYTES) { dispose(); opts.onNotice('too-large'); return null }
    }
    release?.()
    url = URL.createObjectURL(writer.finish())
    // One PDF frame per document: an earlier job's frame is never told that its print ended.
    live.get(doc)?.dispose()
    frame = doc.createElement('iframe')
    frame.setAttribute('aria-hidden', 'true'); frame.tabIndex = -1
    frame.setAttribute('data-officeview-print-frame', 'pdf')
    // Kept rendered (not display:none): a browser lays out and prints only a frame it draws.
    frame.style.cssText = 'position:fixed;right:0;bottom:0;width:1px;height:1px;opacity:0;pointer-events:none;border:0'
    const loading = frame
    // A page policy (CSP `frame-src`, `child-src` or `object-src`) can refuse the frame or the PDF inside it and the
    // frame still reports `load`; a browser set to download PDFs may never report it. Either way the image pages print.
    let refused = false
    const violated = (event: SecurityPolicyViolationEvent) => {
      if (event.blockedURI === url || /^(frame|child|object)-src$/.test(event.effectiveDirective)) { refused = true; stopWaiting?.() }
    }
    doc.addEventListener('securitypolicyviolation', violated)
    let timer: ReturnType<typeof setTimeout> | undefined
    try {
      await new Promise<void>((resolve, reject) => {
        const done = (error?: Error) => {
          loading.removeEventListener('load', loaded); loading.removeEventListener('error', failed)
          stopWaiting = undefined
          error ? reject(error) : resolve()
        }
        const loaded = () => done(), failed = () => { refused = true; done() }
        stopWaiting = () => done()
        loading.addEventListener('load', loaded, {once: true}); loading.addEventListener('error', failed, {once: true})
        timer = setTimeout(() => { refused = true; done() }, PDF_FRAME_LOAD_MS)
        loading.src = url!
        themeRoot.appendChild(loading)
      })
      // A refusal is reported as the frame loads, or just after: one turn of the event loop lets it arrive.
      if (!refused && !gone()) await new Promise<void>(resolve => { stopWaiting = resolve; setTimeout(resolve, 0) })
      stopWaiting = undefined
    } finally { clearTimeout(timer); doc.removeEventListener('securitypolicyviolation', violated) }
    if (gone()) { dispose(); return null }
    if (refused) { dispose(); return 'unprintable' }
    const job = {frame, dispose}
    try { frame.contentWindow!.print() } catch {
      // The viewer's frame cannot be reached or printed here: the image pages can.
      dispose()
      return 'unprintable'
    }
    // Two jobs can overlap up to here: whichever registered meanwhile is released, never orphaned.
    live.get(doc)?.dispose()
    live.set(doc, job)
    return job
  } catch {
    const cancelled = gone()
    dispose()
    if (!cancelled) opts.onNotice('failed')
    return null
  }
}

/** A PNG's pixels, through the browser's own decoder. */
async function decodePng(png: Blob, canvas: HTMLCanvasElement, width: number, height: number): Promise<Uint8ClampedArray | null> {
  const bitmap = await createImageBitmap(png)
  try {
    canvas.width = width; canvas.height = height
    const ctx = canvas.getContext('2d', { willReadFrequently: true })
    if (!ctx) return null
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, width, height)
    ctx.drawImage(bitmap, 0, 0, width, height)
    return ctx.getImageData(0, 0, width, height).data
  } finally { bitmap.close() }
}

/** Prints already-rasterized pages (for example server-drawn PNGs): as one PDF
 * where the browser prints PDFs, else through the hidden image frame, with the
 * same ceilings and cleanup as `printDocument`. */
export async function printRasters(
  pages: readonly { widthPx: number; heightPx: number; png: Blob }[],
  themeRoot: HTMLElement,
  opts: SurfaceOptions,
): Promise<PrintJob | null> {
  if (opts.signal.aborted || !pages.length) return null
  // These pages were never planned here: a size that is not a finite, positive
  // length within the axis ceiling fails the job before any frame exists.
  const axisOk = (v: number) => Number.isFinite(v) && v > 0 && v <= PRINT_MAX_AXIS
  if (!pages.every(p => axisOk(p.widthPx) && axisOk(p.heightPx))) {
    opts.onNotice('failed')
    return null
  }
  const host = themeRoot.ownerDocument.defaultView!
  if (canPrintPdf(host) && typeof host.createImageBitmap === 'function') {
    const canvas = themeRoot.ownerDocument.createElement('canvas')
    const clear = () => { canvas.width = canvas.height = 0 }
    const job = await pdfSurface(pages.length, themeRoot, opts, async index => {
      const page = pages[index]!
      // The raster's own size when the PNG says it (IHDR), else the page at scale 1.
      const head = new DataView(await page.png.slice(0, 24).arrayBuffer())
      const sized = head.byteLength === 24 && head.getUint32(12) === 0x49484452
      const width = sized ? head.getUint32(16) : Math.ceil(page.widthPx), height = sized ? head.getUint32(20) : Math.ceil(page.heightPx)
      // A raster this workspace cannot hold decoded still prints as an image page, as it always did.
      if (!(width > 0 && height > 0 && width <= PRINT_MAX_AXIS && height <= PRINT_MAX_AXIS && width * height * 4 <= PRINT_MAX_BYTES)) return 'unprintable'
      const rgba = await decodePng(page.png, canvas, width, height)
      clear()
      return rgba && { widthPx: page.widthPx, heightPx: page.heightPx, width, height, rgba }
    }, clear)
    if (job !== 'unprintable') return job
    if (opts.signal.aborted) return null
  }
  return printSurface(pages, themeRoot, opts, async index => pages[index]!.png)
}

export async function printDocument(units: readonly Paintable[], themeRoot: HTMLElement, opts: SurfaceOptions & {
  rasterize?: (page: Paintable, scale: 1 | 2, canvas: HTMLCanvasElement) => Promise<Blob | null>
}): Promise<PrintJob | null> {
  if (opts.signal.aborted || !units.length) return null
  const pages = printPagesOf(units)
  const specs = pages.map(p => p.spec)
  const canvas = themeRoot.ownerDocument.createElement('canvas')
  // A detached canvas otherwise loses the viewer's inherited font language.
  canvas.lang = themeRoot.closest('[lang]')?.getAttribute('lang') ?? ''
  const clear = () => { canvas.width = canvas.height = 0 }
  const paint = (page: Paintable, scale: number, readback: boolean): CanvasRenderingContext2D => {
    canvas.width = Math.ceil(page.spec.widthPx * scale)
    canvas.height = Math.ceil(page.spec.heightPx * scale)
    const ctx = canvas.getContext('2d', readback ? { willReadFrequently: true } : undefined)!
    // The whole backing store, before the scale: a page of a fractional size has a last row and column the page
    // itself does not reach, and those must be paper white, not transparent (black once alpha is dropped).
    ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height)
    ctx.scale(scale, scale)
    page.paint(ctx)
    return ctx
  }
  try {
    // A caller's own rasterizer makes PNGs: those print as image pages.
    if (!opts.rasterize && canPrintPdf(themeRoot.ownerDocument.defaultView!)) {
      const plan = planPrintJob(specs, undefined, true)
      if (plan.kind === 'refused') { opts.onNotice('too-large'); return null }
      const job = await pdfSurface(pages.length, themeRoot, opts, async index => {
        const page = pages[index]!
        const ctx = paint(page, plan.scale, true)
        const { width, height } = canvas
        const rgba = ctx.getImageData(0, 0, width, height).data
        clear()
        return { ...page.spec, width, height, rgba }
      }, clear)
      if (job !== 'unprintable') return job
      if (opts.signal.aborted) return null
    }
    const plan = planPrintJob(specs)
    if (plan.kind === 'refused') { opts.onNotice('too-large'); return null }
    const rasterize = async (index: number): Promise<Blob | null> => {
      const page = pages[index]!
      let blob: Blob | null
      if (opts.rasterize) {
        canvas.width = Math.ceil(page.spec.widthPx * plan.scale)
        canvas.height = Math.ceil(page.spec.heightPx * plan.scale)
        blob = await opts.rasterize(page, plan.scale, canvas)
      } else {
        paint(page, plan.scale, false)
        blob = await new Promise<Blob | null>(resolve => canvas.toBlob(resolve, 'image/png'))
      }
      // Reset state and pixels even if a signal-ignoring rasterizer refilled it.
      clear()
      return blob
    }
    return await printSurface(specs, themeRoot, opts, rasterize, clear)
  } finally {
    clear()
  }
}
