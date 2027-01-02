/** The lazy entry `useOfficeFile` imports for a `StreamSource` (§6.3). */
import { canvasBackend, type CanvasBackend } from '../../core/canvas-backend'
import type { Manifest } from '../manifest'
import type { StreamSource } from '../source'
import { RASTER_WEBP_FEATURE } from '../raster'
import { SHEET_TILES_FEATURE, SHEET_VIEW_FEATURE } from '../sheet-wire'
import { resolveFaces } from './faces'
import { createRemoteDoc, type RemoteOfficeDoc } from './remote-doc'
import { StreamSession, type StreamClientFactory, type StreamNotice } from './session'

export interface OpenRemoteOptions {
  client?: StreamClientFactory | undefined
  /** Where the host serves the font pack (`pack.json` + TTFs). */
  fonts?: { baseUrl: string } | undefined
  signal?: AbortSignal
  onNotice?: (n: StreamNotice) => void
  /** Tests: the paint backend and a face resolver override. */
  backend?: CanvasBackend
  faces?: (m: Manifest) => Promise<string[]>
  /**
   * The HELLO `features` for an XLSX document (S4 §6.10; Stage 4b plan P1, F1). Unset (the default) sends
   * `['sheet-view@1']`: tiles with the 4b ops on a 4b server, units on a 4a server (which ignores it). `'tiles'` sends
   * exactly `['sheet-tiles@1']` (4a's opt-in and behaviour). `'units'` sends no sheet feature (Stage 3's HELLO, when
   * `streamImages` is `'png'` too).
   */
  streamSheets?: 'tiles' | 'units' | undefined
  /**
   * The format of page images and sheet tiles. Unset (the default) adds `raster-webp@1` to the HELLO `features`: a
   * server that knows it sends lossless WebP (the same pixels in fewer bytes), and an older one ignores it and sends
   * PNG. `'png'` leaves the feature out, and so does a backend that cannot decode lossless WebP (probed once).
   */
  streamImages?: 'png' | undefined
}

/** A 1×1 white lossless WebP (38 bytes): what `decodesLosslessWebp` asks the backend to decode. */
const WEBP_PROBE = [82, 73, 70, 70, 30, 0, 0, 0, 87, 69, 66, 80, 86, 80, 56, 76, 17, 0, 0, 0, 47, 0, 0, 0, 0, 7, 208, 255, 254, 247, 191, 255, 129, 136, 232, 127, 0, 0]
const webpProbes = new WeakMap<CanvasBackend, Promise<boolean>>()
/** Whether `backend` decodes lossless WebP, asked once per backend: a viewer that cannot must not ask the server for
 * it, since every page would then fail where PNG worked. */
export function decodesLosslessWebp(backend: CanvasBackend): Promise<boolean> {
  let p = webpProbes.get(backend)
  if (!p) {
    p = (async () => { try { await backend.decodeImage(new Uint8Array(WEBP_PROBE), 'image/webp'); return true } catch { return false } })()
    webpProbes.set(backend, p)
  }
  return p
}

export async function openRemoteDocument(source: StreamSource, o: OpenRemoteOptions = {}): Promise<RemoteOfficeDoc> {
  const webp = o.streamImages !== 'png' && await decodesLosslessWebp(o.backend ?? canvasBackend())
  const features = [...(o.streamSheets === 'units' ? [] : [o.streamSheets === 'tiles' ? SHEET_TILES_FEATURE : SHEET_VIEW_FEATURE]), ...(webp ? [RASTER_WEBP_FEATURE] : [])]
  const session = await StreamSession.open(source, {
    ...(o.client ? { client: o.client } : {}),
    ...(o.signal ? { signal: o.signal } : {}),
    ...(o.onNotice ? { onNotice: o.onNotice } : {}),
    ...(features.length ? { features } : {}),
    faces: o.faces ?? ((m) => resolveFaces(m.recorder.requiredFaces, o.fonts?.baseUrl)),
  })
  return createRemoteDoc(session, { ...(o.backend ? { backend: o.backend } : {}), ...(o.onNotice ? { onNotice: o.onNotice } : {}) })
}

export type { RemoteOfficeDoc } from './remote-doc'
export { StreamSessionError } from './errors'
