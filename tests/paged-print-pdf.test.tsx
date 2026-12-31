import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { canPrintPdf, printsFromFrame, PDF_FRAME_LOAD_MS, planPrintJob, printDocument, printPagesOf, printRasters } from '../src/components/paged/printDocument'
import type { Paintable } from '../src/render/paint'

const letter = { widthPx: 816, heightPx: 1056 }
let root: HTMLDivElement, abort: AbortController, notice: ReturnType<typeof vi.fn<(why: string) => void>>
let framePrint: ReturnType<typeof vi.fn<() => void>>, blobs: Blob[], revoke: ReturnType<typeof vi.fn>
let autoLoad = true

/** Lets jsdom stand in for a desktop browser that prints PDFs from a frame. */
function pdfBrowser(enabled = true, extra: Record<string, unknown> = {}) {
  vi.stubGlobal('navigator', { pdfViewerEnabled: enabled, maxTouchPoints: 0, userAgent: 'Mozilla/5.0 (X11; Linux x86_64) Chrome/140', ...extra })
}
beforeEach(() => {
  root = document.createElement('div'); document.body.append(root)
  abort = new AbortController(); notice = vi.fn(); framePrint = vi.fn(); blobs = []; revoke = vi.fn(); autoLoad = true
  vi.stubGlobal('URL', Object.assign(class extends URL {}, { createObjectURL: (blob: Blob) => { blobs.push(blob); return `blob:test-${blobs.length}` }, revokeObjectURL: revoke }))
  vi.spyOn(window, 'print').mockImplementation(() => {})
  const append = Node.prototype.appendChild
  vi.spyOn(Node.prototype, 'appendChild').mockImplementation(function<T extends Node>(this: Node, node: T): T {
    const result = append.call(this, node) as T
    if (node instanceof HTMLIFrameElement) {
      node.contentWindow!.print = framePrint
      if (autoLoad && node.getAttribute('data-officeview-print-frame') === 'pdf') queueMicrotask(() => node.dispatchEvent(new Event('load')))
    }
    return result
  })
  // jsdom has no canvas of its own here: a 2D context that hands back opaque pixels of the canvas size.
  vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function (this: HTMLCanvasElement) {
    const canvas = this
    return { scale() {}, fillRect() {}, drawImage() {}, set fillStyle(_v: string) {}, getImageData: (_x: number, _y: number, w: number, h: number) => ({ data: new Uint8ClampedArray(w * h * 4).fill(255) }), canvas } as unknown as CanvasRenderingContext2D
  } as never)
})
afterEach(() => { abort.abort(); root.remove(); vi.restoreAllMocks(); vi.unstubAllGlobals() })

const page = (spec = letter, more: Partial<Paintable> = {}): Paintable => ({ spec, paint: vi.fn(), ...more })
const opts = () => ({ signal: abort.signal, onNotice: notice, title: 'Report' })
const pdfText = async () => Buffer.from(await blobs.at(-1)!.arrayBuffer()).toString('latin1')
const boxes = (text: string) => [...text.matchAll(/\/MediaBox \[0 0 ([\d.]+) ([\d.]+)\]/g)].map(m => [Number(m[1]), Number(m[2])])

describe('which browsers print the PDF', () => {
  it('a desktop browser with a PDF viewer does; one without, or a phone or tablet, does not', () => {
    pdfBrowser(); expect(canPrintPdf(window)).toBe(true)
    pdfBrowser(false); expect(canPrintPdf(window)).toBe(false)
    pdfBrowser(true, { userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_0 like Mac OS X)' }); expect(canPrintPdf(window)).toBe(false)
    pdfBrowser(true, { userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)', maxTouchPoints: 5 }); expect(canPrintPdf(window)).toBe(false)
    pdfBrowser(true, { userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7)' }); expect(canPrintPdf(window)).toBe(true)
    pdfBrowser(true, { userAgentData: { mobile: true } }); expect(canPrintPdf(window)).toBe(false)
  })
})

describe('print through a PDF', () => {
  beforeEach(() => pdfBrowser())
  it('prints one PDF from a hidden frame, a page per unit at the unit size, and nothing of the host', async () => {
    root.append(document.createTextNode('HOST-SECRET'))
    const units = [page(), page({ widthPx: 1280, heightPx: 720 }), page()]
    const job = await printDocument(units, root, opts())
    expect(job).not.toBeNull()
    expect(job!.frame.getAttribute('data-officeview-print-frame')).toBe('pdf')
    expect(job!.frame.getAttribute('src')).toBe('blob:test-1')
    expect(job!.frame.getAttribute('aria-hidden')).toBe('true')
    expect(framePrint).toHaveBeenCalledTimes(1); expect(window.print).not.toHaveBeenCalled()
    expect(blobs).toHaveLength(1); expect(blobs[0]!.type).toBe('application/pdf')
    const text = await pdfText()
    expect(boxes(text)).toEqual([[612, 792], [960, 540], [612, 792]])
    expect(text).not.toContain('HOST-SECRET')
    // Scale 2: twice the pixels of the page.
    expect(text).toContain('/Width 1632 /Height 2112')
    for (const unit of units) expect(unit.paint).toHaveBeenCalledTimes(1)
    expect(notice).not.toHaveBeenCalled()
    job!.dispose(); job!.dispose()
    expect(root.querySelector('iframe')).toBeNull(); expect(revoke).toHaveBeenCalledTimes(1)
  })
  it('prints a sheet unit as its paper pages, not as one sheet-sized page', async () => {
    const paper = [page(), page(), page()]
    const sheet = page({ widthPx: 900, heightPx: 50_000 }, { printPages: () => paper })
    expect(printPagesOf([page(), sheet])).toHaveLength(4)
    await printDocument([sheet], root, opts())
    expect(boxes(await pdfText())).toEqual(Array(3).fill([612, 792]))
    expect(sheet.paint).not.toHaveBeenCalled()
    for (const p of paper) expect(p.paint).toHaveBeenCalledTimes(1)
  })
  it('keeps a unit that is a refusal notice, or that has no paper pages, as one page', () => {
    const refused = page(letter, { refusal: [{ code: 'large-export-limit', resource: 'rows', requested: 2, limit: 1, message: '' }], printPages: () => [page(), page()] })
    const none = page(letter, { printPages: () => [] })
    expect(printPagesOf([refused, none])).toEqual([refused, none])
  })
  it('a long job prints at scale 1 instead of being refused', async () => {
    expect(planPrintJob(Array(400).fill(letter))).toEqual({ kind: 'refused', reason: 'too-large' })
    expect(planPrintJob(Array(400).fill(letter), undefined, true)).toEqual({ kind: 'ok', scale: 1 })
    expect(planPrintJob(Array(20).fill(letter), undefined, true)).toEqual({ kind: 'ok', scale: 2 })
    // One page no canvas can hold is still refused.
    expect(planPrintJob([{ widthPx: 20_000, heightPx: 10 }], undefined, true)).toEqual({ kind: 'refused', reason: 'too-large' })
  })
  it('the next job replaces the frame of the one before', async () => {
    const first = await printDocument([page()], root, opts())
    const second = await printDocument([page()], root, { ...opts(), signal: new AbortController().signal })
    expect(root.querySelectorAll('iframe')).toHaveLength(1)
    expect(root.querySelector('iframe')).toBe(second!.frame)
    expect(first!.frame.isConnected).toBe(false)
    second!.dispose()
  })
  it('an abort while the pages are drawn publishes nothing', async () => {
    const slow = page(letter, { paint: vi.fn(() => abort.abort()) })
    expect(await printDocument([slow, page()], root, opts())).toBeNull()
    expect(blobs).toHaveLength(0); expect(root.querySelector('iframe')).toBeNull()
    expect(framePrint).not.toHaveBeenCalled(); expect(notice).not.toHaveBeenCalled()
  })
  it('an abort while the PDF loads removes the frame and settles', async () => {
    autoLoad = false
    const pending = printDocument([page()], root, opts())
    await vi.waitFor(() => expect(root.querySelector('iframe')).not.toBeNull())
    abort.abort()
    expect(await pending).toBeNull()
    expect(root.querySelector('iframe')).toBeNull(); expect(revoke).toHaveBeenCalledTimes(1)
    expect(framePrint).not.toHaveBeenCalled(); expect(notice).not.toHaveBeenCalled()
  })
  it('falls back to image pages when the PDF frame cannot be printed', async () => {
    framePrint.mockImplementationOnce(() => { throw new DOMException('blocked', 'SecurityError') })
    vi.spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation(function (done: BlobCallback) { done(new Blob(['png'], { type: 'image/png' })) })
    const pending = printDocument([page(), page()], root, opts())
    // The image frame's pages load as they are added.
    const feed = setInterval(() => root.querySelectorAll('iframe').forEach(f => f.contentDocument?.querySelectorAll('img').forEach(i => i.dispatchEvent(new Event('load')))), 1)
    const job = await pending
    clearInterval(feed)
    expect(job).not.toBeNull()
    expect(job!.frame.getAttribute('data-officeview-print-frame')).toBe('')
    expect(job!.frame.contentDocument!.querySelectorAll('img')).toHaveLength(2)
    expect(root.querySelectorAll('iframe')).toHaveLength(1)
    expect(notice).not.toHaveBeenCalled()
    job!.dispose()
  })
  it('a phone or a tablet prints from the frame as images; a desktop without a PDF viewer does not', () => {
    const win = (nav: object) => ({ navigator: nav }) as unknown as Window
    const iphone = { pdfViewerEnabled: true, maxTouchPoints: 5, userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_7 like Mac OS X) AppleWebKit/605.1.15 (KHTML, like Gecko) Version/26.1 Mobile/15E148 Safari/604.1' }
    expect(canPrintPdf(win(iphone))).toBe(false); expect(printsFromFrame(win(iphone))).toBe(true)
    expect(printsFromFrame(win({ pdfViewerEnabled: false, maxTouchPoints: 5, userAgent: 'Mozilla/5.0 (Linux; Android 15; Pixel 9) AppleWebKit/537.36 Chrome/140.0 Mobile Safari/537.36', userAgentData: { mobile: true } }))).toBe(true)
    expect(printsFromFrame(win({ pdfViewerEnabled: true, maxTouchPoints: 5, userAgent: 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/605.1.15 Version/26.1 Safari/605.1.15' }))).toBe(true)
    expect(printsFromFrame(win({ pdfViewerEnabled: false, maxTouchPoints: 0, userAgent: 'Mozilla/5.0 (X11; Linux x86_64) HeadlessChrome/140.0' }))).toBe(false)
    expect(printsFromFrame(win({ pdfViewerEnabled: true, maxTouchPoints: 0, userAgent: 'Mozilla/5.0 (X11; Linux x86_64) Chrome/140.0' }))).toBe(true)
  })
  const imagesLoad = () => setInterval(() => root.querySelectorAll('iframe').forEach(f => f.contentDocument?.querySelectorAll('img').forEach(i => i.dispatchEvent(new Event('load')))), 1)
  it('on a phone whose tap is spent, a Print button takes a fresh tap and prints inside it; with the tap alive it prints at once', async () => {
    vi.spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation(function (done: BlobCallback) { done(new Blob(['png'], { type: 'image/png' })) })
    const tap = { isActive: false }
    vi.stubGlobal('navigator', { pdfViewerEnabled: true, maxTouchPoints: 5, userActivation: tap, userAgent: 'Mozilla/5.0 (iPhone; CPU iPhone OS 18_7 like Mac OS X) AppleWebKit/605.1.15 Version/26.1 Mobile/15E148 Safari/604.1' })
    const ac = new AbortController()
    let feed = imagesLoad()
    let job = await printDocument([page()], root, { ...opts(), signal: ac.signal, printLabel: 'Drucken' })
    clearInterval(feed)
    const button = document.querySelector<HTMLButtonElement>('[data-officeview-print-confirm]')!
    expect(button.textContent).toBe('Drucken'); expect(framePrint).not.toHaveBeenCalled()
    button.click()
    expect(framePrint).toHaveBeenCalledTimes(1); expect(document.querySelector('[data-officeview-print-confirm]')).toBeNull()
    // A job that ends takes its button with it.
    feed = imagesLoad()
    job = await printDocument([page()], root, { ...opts(), signal: ac.signal })
    clearInterval(feed)
    expect(document.querySelector('[data-officeview-print-confirm]')).not.toBeNull()
    job!.dispose()
    expect(document.querySelector('[data-officeview-print-confirm]')).toBeNull()
    tap.isActive = true
    feed = imagesLoad()
    job = await printDocument([page()], root, { ...opts(), signal: ac.signal })
    clearInterval(feed)
    expect(framePrint).toHaveBeenCalledTimes(2); expect(document.querySelector('[data-officeview-print-confirm]')).toBeNull()
    job!.dispose()
  })
  it('falls back to image pages when the page policy refuses the PDF frame, although the frame reports load', async () => {
    vi.spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation(function (done: BlobCallback) { done(new Blob(['png'], { type: 'image/png' })) })
    autoLoad = false
    const pending = printDocument([page()], root, opts())
    await vi.waitFor(() => expect(root.querySelector('iframe[data-officeview-print-frame="pdf"]')).not.toBeNull())
    const frame = root.querySelector('iframe')!
    frame.dispatchEvent(new Event('load'))
    document.dispatchEvent(Object.assign(new Event('securitypolicyviolation'), { effectiveDirective: 'object-src', blockedURI: '' }))
    const feed = imagesLoad()
    const job = await pending
    clearInterval(feed)
    expect(job!.frame.getAttribute('data-officeview-print-frame')).toBe('')
    expect(frame.isConnected).toBe(false)
    expect(framePrint).toHaveBeenCalledTimes(1); expect(notice).not.toHaveBeenCalled()
    job!.dispose()
  })
  it('falls back to image pages when the PDF frame never loads', async () => {
    vi.spyOn(HTMLCanvasElement.prototype, 'toBlob').mockImplementation(function (done: BlobCallback) { done(new Blob(['png'], { type: 'image/png' })) })
    autoLoad = false
    vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] })
    try {
      const pending = printDocument([page()], root, opts())
      await vi.waitFor(() => expect(root.querySelector('iframe[data-officeview-print-frame="pdf"]')).not.toBeNull())
      await vi.advanceTimersByTimeAsync(PDF_FRAME_LOAD_MS + 1)
      vi.useRealTimers()
      const feed = imagesLoad()
      const job = await pending
      clearInterval(feed)
      expect(job!.frame.getAttribute('data-officeview-print-frame')).toBe('')
      expect(root.querySelectorAll('iframe')).toHaveLength(1); expect(notice).not.toHaveBeenCalled()
      job!.dispose()
    } finally { vi.useRealTimers() }
  })
  it('two overlapping jobs leave one frame, never an orphan', async () => {
    const other = new AbortController()
    const [a, b] = await Promise.all([printDocument([page()], root, opts()), printDocument([page()], root, { ...opts(), signal: other.signal })])
    expect(root.querySelectorAll('iframe')).toHaveLength(1)
    expect([a!.frame.isConnected, b!.frame.isConnected].filter(Boolean)).toHaveLength(1)
    other.abort()
  })
  it('fills the whole canvas white before it scales, so a fractional page has no transparent edge', async () => {
    const calls: string[] = []
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockImplementation(function (this: HTMLCanvasElement) {
      const canvas = this
      return { scale: () => calls.push('scale'), fillRect: (_x: number, _y: number, w: number, h: number) => calls.push(`fill ${w}x${h}`), set fillStyle(_v: string) {}, getImageData: (_x: number, _y: number, w: number, h: number) => ({ data: new Uint8ClampedArray(w * h * 4).fill(255) }), canvas } as unknown as CanvasRenderingContext2D
    } as never)
    const job = await printDocument([page({ widthPx: 793.7, heightPx: 1122.5 })], root, opts())
    expect(calls.slice(0, 2)).toEqual(['fill 1588x2245', 'scale'])
    job!.dispose()
  })
  it('a server raster too large to decode here prints as an image page instead of failing', async () => {
    vi.stubGlobal('createImageBitmap', vi.fn())
    const bytes = new Uint8Array(33); bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52])
    new DataView(bytes.buffer).setUint32(16, 5000); new DataView(bytes.buffer).setUint32(20, 4000)
    const pending = printRasters([{ widthPx: 2500, heightPx: 2000, png: new Blob([bytes], { type: 'image/png' }) }], root, opts())
    const feed = imagesLoad()
    const job = await pending
    clearInterval(feed)
    expect(job!.frame.getAttribute('data-officeview-print-frame')).toBe('')
    expect(createImageBitmap).not.toHaveBeenCalled(); expect(notice).not.toHaveBeenCalled()
    job!.dispose()
  })
  it('a page that cannot be drawn fails the job with a notice and leaves nothing behind', async () => {
    const bad = page(letter, { paint: vi.fn(() => { throw new Error('boom') }) })
    expect(await printDocument([page(), bad], root, opts())).toBeNull()
    expect(notice).toHaveBeenCalledWith('failed')
    expect(root.querySelector('iframe')).toBeNull(); expect(blobs).toHaveLength(0)
  })
  it('server-drawn rasters go into the same PDF, at the raster size the PNG states', async () => {
    const close = vi.fn()
    vi.stubGlobal('createImageBitmap', vi.fn(async () => ({ close })))
    const png = (w: number, h: number) => {
      const bytes = new Uint8Array(33); bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52])
      new DataView(bytes.buffer).setUint32(16, w); new DataView(bytes.buffer).setUint32(20, h)
      return new Blob([bytes], { type: 'image/png' })
    }
    const job = await printRasters([{ widthPx: 960, heightPx: 540, png: png(1920, 1080) }, { widthPx: 300, heightPx: 400, png: png(300, 400) }], root, opts())
    expect(job!.frame.getAttribute('data-officeview-print-frame')).toBe('pdf')
    const text = await pdfText()
    expect(boxes(text)).toEqual([[720, 405], [225, 300]])
    expect(text).toContain('/Width 1920 /Height 1080'); expect(text).toContain('/Width 300 /Height 400')
    expect(close).toHaveBeenCalledTimes(2)
    job!.dispose()
  })
})
