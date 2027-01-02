/**
 * The wire format between the stream server and a Python sandbox (sandbox
 * design, "Run protocol"). Nothing here starts or talks to a sandbox: this is
 * the message shapes, the framing, and the decoder for what comes back.
 *
 * Everything a sandbox sends is hostile input. It ran the workbook author's
 * code, so a frame may be oversized, malformed, out of order or never end.
 * The decoder accepts exactly the shapes below and nothing else, copies what
 * it accepts into fresh objects, and fails closed with a `ProtocolError`: a
 * run that breaks the protocol is over.
 *
 * A frame is a 4-byte big-endian length followed by that many bytes of UTF-8
 * JSON. The server sends one step and waits for one answer; after its `hello`
 * the sandbox never speaks first.
 */

export const PROTOCOL_VERSION = 1

/** No frame may be longer than this, whatever it holds: the length is refused before a byte of the body is kept. */
export const FRAME_MAX_BYTES = 8 * 1024 * 1024
/** A result that is not a picture, and the `hello`. */
export const RESULT_MAX_BYTES = 1024 * 1024
/** A picture's bytes, once decoded. */
export const IMAGE_MAX_BYTES = 4 * 1024 * 1024
/** Any one text: a string value, an object's text, an error message. Counted in UTF-16 units. */
export const TEXT_MAX_CHARS = 64 * 1024
/** Cells in one grid, rows times columns. */
export const GRID_MAX_CELLS = 1_000_000
const GRID_MAX_ROWS = 1_048_576, GRID_MAX_COLS = 16_384
const NAME_MAX_CHARS = 256
const LIBRARIES_MAX = 256

/** The Excel error values a cell can hold, which a result may carry as `{ error }`. */
export const CELL_ERRORS = ['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#PYTHON!', '#TIMEOUT!', '#BUSY!', '#CONNECT!', '#BLOCKED!', '#UNKNOWN!'] as const
export type CellError = typeof CELL_ERRORS[number]
/** The errors a failed step may report for its own cell. */
export const STEP_ERRORS = ['#PYTHON!', '#CALC!', '#SPILL!', '#TIMEOUT!', '#BLOCKED!', '#UNKNOWN!'] as const
export type StepError = typeof STEP_ERRORS[number]

/** One cell's value, in either direction. Dates travel as Excel serial numbers. */
export type Scalar = number | string | boolean | null | { error: CellError }
export interface Grid { rows: number; cols: number; values: Scalar[][] }

/** What a step's `%Px%` stands for: the cells' values, or the reason the script may not have them. */
export type StepArg = Grid | { unavailable: 'missing-sheet' | 'external' | 'unsupported' | 'unresolved-name' | 'too-large' }

export interface InitStep { step: 'init'; protocol: typeof PROTOCOL_VERSION; code: string; date1904: boolean }
export interface CellStep { step: 'cell'; id: number; returns: 'value' | 'object'; code: string; /** Keyed by the number in `%Px%`, from 2. */ args: Record<string, StepArg> }
export interface EndStep { step: 'end' }
export type ServerStep = InitStep | CellStep | EndStep

export interface Hello { step: 'hello'; protocol: number; python: string; libraries: Record<string, string> }

export type ResultBody =
  | { type: 'scalar'; value: Scalar }
  | ({ type: 'grid' } & Grid)
  /** A picture as the cell's value. */
  | { type: 'image'; png: Uint8Array }
  /** A Python object, shown as a card. */
  | { type: 'object'; typeName: string; text: string; preview?: Grid; png?: Uint8Array }
  | { type: 'error'; error: StepError; message: string }
export type StepResult = { step: 'result'; id: number; ms: number } & ResultBody

export type ProtocolErrorCode =
  | 'frame-too-large' | 'frame-empty' | 'not-json' | 'not-an-object' | 'unknown-key' | 'missing-key' | 'wrong-type'
  | 'wrong-step' | 'wrong-id' | 'wrong-protocol' | 'too-large' | 'bad-grid' | 'bad-image' | 'bad-error'

export class ProtocolError extends Error {
  constructor(readonly code: ProtocolErrorCode, detail = '') {
    super(detail ? `python protocol: ${code} (${detail})` : `python protocol: ${code}`)
    this.name = 'ProtocolError'
  }
}

const encoder = new TextEncoder()

/** One frame for a step the server sends. */
export function encodeFrame(message: ServerStep): Uint8Array {
  const body = encoder.encode(JSON.stringify(message))
  if (body.length > FRAME_MAX_BYTES) throw new ProtocolError('frame-too-large', `${body.length} bytes to send`)
  const frame = new Uint8Array(4 + body.length)
  new DataView(frame.buffer).setUint32(0, body.length)
  frame.set(body, 4)
  return frame
}

/**
 * Cuts the sandbox's byte stream into frame bodies. `push` takes the bytes as
 * they arrive and returns the bodies they complete. A declared length over the
 * limit throws at once, so a sandbox cannot make the reader hold more than
 * one frame's worth; after a throw the reader is dead and the run is over.
 */
export class FrameReader {
  private chunks: Uint8Array[] = []
  private held = 0
  private dead = false
  constructor(private readonly maxBytes = FRAME_MAX_BYTES) {}

  push(chunk: Uint8Array): Uint8Array[] {
    if (this.dead) throw new ProtocolError('frame-too-large', 'reader closed')
    if (chunk.length) { this.chunks.push(chunk); this.held += chunk.length }
    const out: Uint8Array[] = []
    for (;;) {
      if (this.held < 4) return out
      const head = this.peek(4)
      const length = new DataView(head.buffer, head.byteOffset, 4).getUint32(0)
      if (length === 0) { this.dead = true; throw new ProtocolError('frame-empty') }
      if (length > this.maxBytes) { this.dead = true; this.chunks = []; this.held = 0; throw new ProtocolError('frame-too-large', `${length} bytes declared`) }
      if (this.held < 4 + length) return out
      this.take(4)
      out.push(this.take(length))
    }
  }

  /** True when bytes of an unfinished frame are held: a stream that ends so was cut short. */
  get pending(): boolean { return this.held > 0 }

  private peek(n: number): Uint8Array {
    if (this.chunks[0].length >= n) return this.chunks[0].subarray(0, n)
    const out = new Uint8Array(n)
    let at = 0
    for (const chunk of this.chunks) { const part = chunk.subarray(0, n - at); out.set(part, at); at += part.length; if (at === n) break }
    return out
  }

  private take(n: number): Uint8Array {
    const out = new Uint8Array(n)
    let at = 0
    while (at < n) {
      const chunk = this.chunks[0], part = chunk.subarray(0, n - at)
      out.set(part, at); at += part.length
      if (part.length === chunk.length) this.chunks.shift(); else this.chunks[0] = chunk.subarray(part.length)
    }
    this.held -= n
    return out
  }
}

const decoder = new TextDecoder('utf-8', { fatal: true })
const own = (o: object, key: string) => Object.prototype.hasOwnProperty.call(o, key)

/** The body as a plain JSON object with exactly the allowed keys, the required ones present. */
function record(body: Uint8Array, maxBytes: number, required: readonly string[], optional: readonly string[] = []): Record<string, unknown> {
  if (body.length > maxBytes) throw new ProtocolError('too-large', `${body.length} bytes`)
  let parsed: unknown
  try { parsed = JSON.parse(decoder.decode(body)) } catch { throw new ProtocolError('not-json') }
  return shape(parsed, required, optional)
}

function shape(value: unknown, required: readonly string[], optional: readonly string[] = []): Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) throw new ProtocolError('not-an-object')
  const o = value as Record<string, unknown>
  for (const key of Object.keys(o)) if (!required.includes(key) && !optional.includes(key)) throw new ProtocolError('unknown-key', key.slice(0, 40))
  for (const key of required) if (!own(o, key)) throw new ProtocolError('missing-key', key)
  return o
}

function text(value: unknown, what: string, max = TEXT_MAX_CHARS): string {
  if (typeof value !== 'string') throw new ProtocolError('wrong-type', what)
  if (value.length > max) throw new ProtocolError('too-large', what)
  return value
}

function count(value: unknown, what: string, max: number): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value > max) throw new ProtocolError('wrong-type', what)
  return value
}

function scalar(value: unknown): Scalar {
  if (value === null || typeof value === 'boolean') return value
  if (typeof value === 'number') { if (!Number.isFinite(value)) throw new ProtocolError('wrong-type', 'number'); return value }
  if (typeof value === 'string') return text(value, 'string value')
  const o = shape(value, ['error'])
  if (typeof o.error !== 'string' || !(CELL_ERRORS as readonly string[]).includes(o.error)) throw new ProtocolError('bad-error')
  return { error: o.error as CellError }
}

function grid(o: Record<string, unknown>): Grid {
  const rows = count(o.rows, 'rows', GRID_MAX_ROWS), cols = count(o.cols, 'cols', GRID_MAX_COLS)
  if (rows === 0 || cols === 0 || rows * cols > GRID_MAX_CELLS) throw new ProtocolError('bad-grid', `${rows}x${cols}`)
  if (!Array.isArray(o.values) || o.values.length !== rows) throw new ProtocolError('bad-grid', 'rows')
  const values = o.values.map((row: unknown) => {
    if (!Array.isArray(row) || row.length !== cols) throw new ProtocolError('bad-grid', 'row length')
    return row.map(scalar)
  })
  return { rows, cols, values }
}

const PNG_SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]

/** A picture sent as standard base64. Only a PNG signature is accepted here; the server's picture reader checks the rest before painting. */
function png(value: unknown): Uint8Array {
  if (typeof value !== 'string') throw new ProtocolError('wrong-type', 'png')
  if (value.length > Math.ceil(IMAGE_MAX_BYTES / 3) * 4) throw new ProtocolError('too-large', 'png')
  if (value.length % 4 !== 0 || !/^[A-Za-z0-9+/]*={0,2}$/.test(value)) throw new ProtocolError('bad-image', 'base64')
  const bytes = Uint8Array.from(atob(value), ch => ch.charCodeAt(0))
  if (bytes.length > IMAGE_MAX_BYTES) throw new ProtocolError('too-large', 'png')
  if (bytes.length < 16 || PNG_SIGNATURE.some((b, i) => bytes[i] !== b)) throw new ProtocolError('bad-image', 'not a PNG')
  return bytes
}

/** Reads the sandbox's greeting. A protocol version the server does not speak ends the run. */
export function decodeHello(body: Uint8Array): Hello {
  const o = record(body, RESULT_MAX_BYTES, ['step', 'protocol', 'python', 'libraries'])
  if (o.step !== 'hello') throw new ProtocolError('wrong-step')
  if (o.protocol !== PROTOCOL_VERSION) throw new ProtocolError('wrong-protocol')
  const given = shape(o.libraries, [], Object.keys(o.libraries as object ?? {}))
  const names = Object.keys(given)
  if (names.length > LIBRARIES_MAX) throw new ProtocolError('too-large', 'libraries')
  const libraries: Record<string, string> = Object.create(null)
  for (const name of names) { if (name.length > NAME_MAX_CHARS) throw new ProtocolError('too-large', 'library name'); libraries[name] = text(given[name], 'library version', NAME_MAX_CHARS) }
  return { step: 'hello', protocol: PROTOCOL_VERSION, python: text(o.python, 'python', NAME_MAX_CHARS), libraries }
}

const BODY_KEYS: Record<string, { required: string[]; optional?: string[] }> = {
  scalar: { required: ['value'] },
  grid: { required: ['rows', 'cols', 'values'] },
  image: { required: ['png'] },
  object: { required: ['typeName', 'text'], optional: ['preview', 'png'] },
  error: { required: ['error', 'message'] },
}

/** Reads the answer to the `cell` step with id `expect`. Any other id, step or shape ends the run. */
export function decodeResult(body: Uint8Array, expect: number): StepResult {
  // Only a frame that can hold a picture may pass the smaller limit, and it is judged before it is parsed.
  let parsed: unknown
  if (body.length > FRAME_MAX_BYTES) throw new ProtocolError('too-large', `${body.length} bytes`)
  try { parsed = JSON.parse(decoder.decode(body)) } catch { throw new ProtocolError('not-json') }
  if (typeof parsed !== 'object' || parsed === null || Array.isArray(parsed)) throw new ProtocolError('not-an-object')
  const type = (parsed as Record<string, unknown>).type
  const keys = typeof type === 'string' && own(BODY_KEYS, type) ? BODY_KEYS[type] : undefined
  if (!keys) throw new ProtocolError('wrong-type', 'type')
  const pictured = type === 'image' || (type === 'object' && own(parsed, 'png'))
  if (!pictured && body.length > RESULT_MAX_BYTES) throw new ProtocolError('too-large', `${body.length} bytes`)
  const o = shape(parsed, ['step', 'id', 'ms', 'type', ...keys.required], keys.optional)
  if (o.step !== 'result') throw new ProtocolError('wrong-step')
  if (o.id !== expect) throw new ProtocolError('wrong-id')
  const head = { step: 'result' as const, id: expect, ms: count(o.ms, 'ms', 24 * 60 * 60 * 1000) }
  switch (type) {
    case 'scalar': return { ...head, type, value: scalar(o.value) }
    case 'grid': return { ...head, type, ...grid(o) }
    case 'image': return { ...head, type, png: png(o.png) }
    case 'object': return {
      ...head, type, typeName: text(o.typeName, 'typeName', NAME_MAX_CHARS), text: text(o.text, 'text'),
      ...(own(o, 'preview') ? { preview: grid(shape(o.preview, ['rows', 'cols', 'values'])) } : {}),
      ...(own(o, 'png') ? { png: png(o.png) } : {}),
    }
    default: {
      if (typeof o.error !== 'string' || !(STEP_ERRORS as readonly string[]).includes(o.error)) throw new ProtocolError('bad-error')
      return { ...head, type: 'error', error: o.error as StepError, message: text(o.message, 'message') }
    }
  }
}
