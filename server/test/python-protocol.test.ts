import { describe, expect, test } from 'bun:test'
import { CELL_ERRORS, decodeHello, decodeResult, encodeFrame, FRAME_MAX_BYTES, FrameReader, GRID_MAX_CELLS, IMAGE_MAX_BYTES, PROTOCOL_VERSION, ProtocolError, RESULT_MAX_BYTES, TEXT_MAX_CHARS } from '../src/python/protocol'

const bytes = (v: unknown) => new TextEncoder().encode(typeof v === 'string' ? v : JSON.stringify(v))
const frame = (body: Uint8Array) => { const f = new Uint8Array(4 + body.length); new DataView(f.buffer).setUint32(0, body.length); f.set(body, 4); return f }
const code = (run: () => unknown) => { try { run() } catch (e) { if (e instanceof ProtocolError) return e.code; throw e } return 'accepted' }
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 1])
const b64 = (b: Uint8Array) => Buffer.from(b).toString('base64')
const result = (body: Record<string, unknown>, id = 3) => decodeResult(bytes({ step: 'result', id, ms: 4, ...body }), 3)

describe('frames', () => {
  test('a step is sent as a length and its JSON', () => {
    const sent = encodeFrame({ step: 'cell', id: 3, returns: 'value', code: 'xl(%P2%)', args: { 2: { rows: 1, cols: 1, values: [[1]] } } })
    expect(new DataView(sent.buffer).getUint32(0)).toBe(sent.length - 4)
    expect(JSON.parse(new TextDecoder().decode(sent.subarray(4)))).toEqual({ step: 'cell', id: 3, returns: 'value', code: 'xl(%P2%)', args: { 2: { rows: 1, cols: 1, values: [[1]] } } })
  })

  test('the reader joins frames split anywhere, and splits frames that arrive together', () => {
    const a = frame(bytes('{"a":1}')), b = frame(bytes('{"b":"two"}'))
    const stream = new Uint8Array([...a, ...b])
    for (let cut = 0; cut <= stream.length; cut++) {
      const reader = new FrameReader()
      const got = [...reader.push(stream.subarray(0, cut)), ...reader.push(stream.subarray(cut))].map(f => new TextDecoder().decode(f))
      expect(got).toEqual(['{"a":1}', '{"b":"two"}'])
      expect(reader.pending).toBe(false)
    }
    const byByte = new FrameReader(), got: Uint8Array[] = []
    for (const byte of stream) got.push(...byByte.push(new Uint8Array([byte])))
    expect(got.length).toBe(2)
  })

  test('a declared length over the limit is refused before any of the body arrives', () => {
    const head = new Uint8Array(4); new DataView(head.buffer).setUint32(0, FRAME_MAX_BYTES + 1)
    const reader = new FrameReader()
    expect(code(() => reader.push(head))).toBe('frame-too-large')
    // The reader stays closed: a sandbox cannot carry on after breaking the framing.
    expect(code(() => reader.push(frame(bytes('{}'))))).toBe('frame-too-large')
    expect(code(() => new FrameReader().push(new Uint8Array([0xff, 0xff, 0xff, 0xff])))).toBe('frame-too-large')
    expect(code(() => new FrameReader().push(new Uint8Array(4)))).toBe('frame-empty')
  })

  test('an endless frame is held only up to its declared length, and a cut stream shows as pending', () => {
    const reader = new FrameReader(64)
    const head = new Uint8Array(4); new DataView(head.buffer).setUint32(0, 64)
    expect(reader.push(head)).toEqual([])
    expect(reader.push(new Uint8Array(63))).toEqual([])
    expect(reader.pending).toBe(true)
    expect(reader.push(new Uint8Array(1)).length).toBe(1)
    expect(reader.pending).toBe(false)
  })
})

describe('hello', () => {
  const hello = { step: 'hello', protocol: PROTOCOL_VERSION, python: '3.12.7', libraries: { pandas: '2.2.3' } }
  test('is read into a fresh object', () => {
    expect(decodeHello(bytes(hello))).toEqual({ ...hello, libraries: { pandas: '2.2.3' } } as never)
    const odd = decodeHello(bytes(`{"step":"hello","protocol":1,"python":"3","libraries":{"__proto__":"x","constructor":"y"}}`))
    expect(Object.getPrototypeOf(odd.libraries)).toBeNull()
    expect(({} as Record<string, unknown>).x).toBeUndefined()
  })
  test('another version, step or shape ends the run', () => {
    expect(code(() => decodeHello(bytes({ ...hello, protocol: 2 })))).toBe('wrong-protocol')
    expect(code(() => decodeHello(bytes({ ...hello, step: 'result' })))).toBe('wrong-step')
    expect(code(() => decodeHello(bytes({ ...hello, extra: 1 })))).toBe('unknown-key')
    expect(code(() => decodeHello(bytes({ ...hello, libraries: 'pandas' })))).toBe('not-an-object')
    expect(code(() => decodeHello(bytes({ ...hello, libraries: { pandas: 2 } })))).toBe('wrong-type')
    expect(code(() => decodeHello(bytes({ ...hello, python: 'x'.repeat(257) })))).toBe('too-large')
  })
})

describe('results', () => {
  test('each kind is read', () => {
    expect(result({ type: 'scalar', value: 60 })).toEqual({ step: 'result', id: 3, ms: 4, type: 'scalar', value: 60 })
    for (const value of [null, true, 'text', -1.5, { error: '#DIV/0!' }]) expect(result({ type: 'scalar', value })).toMatchObject({ value })
    expect(result({ type: 'grid', rows: 2, cols: 2, values: [['x', 'y'], [1, null]] })).toMatchObject({ type: 'grid', rows: 2, cols: 2, values: [['x', 'y'], [1, null]] })
    expect(result({ type: 'image', png: b64(PNG) })).toMatchObject({ type: 'image', png: PNG })
    expect(result({ type: 'object', typeName: 'DataFrame', text: '   x\n0  1', preview: { rows: 1, cols: 1, values: [[1]] }, png: b64(PNG) })).toMatchObject({ type: 'object', typeName: 'DataFrame', preview: { rows: 1, cols: 1 }, png: PNG })
    expect(result({ type: 'error', error: '#PYTHON!', message: 'NameError: df' })).toMatchObject({ type: 'error', error: '#PYTHON!', message: 'NameError: df' })
    for (const error of CELL_ERRORS) expect(result({ type: 'scalar', value: { error } })).toMatchObject({ value: { error } })
  })

  test('the answer must be the result of the step that was asked', () => {
    expect(code(() => result({ type: 'scalar', value: 1 }, 2))).toBe('wrong-id')
    expect(code(() => decodeResult(bytes({ step: 'hello', id: 3, ms: 1, type: 'scalar', value: 1 }), 3))).toBe('wrong-step')
    expect(code(() => decodeResult(bytes({ step: 'result', id: '3', ms: 1, type: 'scalar', value: 1 }), 3))).toBe('wrong-id')
  })

  test('anything that is not exactly a result is refused', () => {
    expect(code(() => decodeResult(bytes('not json'), 3))).toBe('not-json')
    expect(code(() => decodeResult(new Uint8Array([0x7b, 0xff, 0x7d]), 3))).toBe('not-json')
    expect(code(() => decodeResult(bytes('[1]'), 3))).toBe('not-an-object')
    expect(code(() => decodeResult(bytes('null'), 3))).toBe('not-an-object')
    expect(code(() => decodeResult(bytes('['.repeat(200_000)), 3))).toBe('not-json')
    expect(code(() => result({ type: 'formula', value: '=1+1' }))).toBe('wrong-type')
    expect(code(() => result({ type: '__proto__', value: 1 }))).toBe('wrong-type')
    expect(code(() => result({ type: 'toString' }))).toBe('wrong-type')
    expect(code(() => result({ value: 1 }))).toBe('wrong-type')
    expect(code(() => result({ type: 'scalar' }))).toBe('missing-key')
    expect(code(() => result({ type: 'scalar', value: 1, formula: '=A1' }))).toBe('unknown-key')
    expect(code(() => decodeResult(bytes('{"step":"result","id":3,"ms":1,"type":"scalar","value":1,"__proto__":{"polluted":true}}'), 3))).toBe('unknown-key')
    expect(({} as Record<string, unknown>).polluted).toBeUndefined()
    expect(code(() => result({ type: 'scalar', value: [1] }))).toBe('not-an-object')
    expect(code(() => result({ type: 'scalar', value: { error: '#HACK!' } }))).toBe('bad-error')
    expect(code(() => result({ type: 'scalar', value: { error: '#N/A', more: 1 } }))).toBe('unknown-key')
    expect(code(() => decodeResult(bytes('{"step":"result","id":3,"ms":1,"type":"scalar","value":1e999}'), 3))).toBe('wrong-type')
    expect(code(() => result({ type: 'error', error: '#N/A', message: '' }))).toBe('bad-error')
    expect(code(() => decodeResult(bytes({ step: 'result', id: 3, ms: -1, type: 'scalar', value: 1 }), 3))).toBe('wrong-type')
    expect(code(() => decodeResult(bytes({ step: 'result', id: 3, ms: 1.5, type: 'scalar', value: 1 }), 3))).toBe('wrong-type')
  })

  test('sizes are bounded', () => {
    expect(code(() => result({ type: 'scalar', value: 'x'.repeat(TEXT_MAX_CHARS + 1) }))).toBe('too-large')
    expect(code(() => result({ type: 'error', error: '#PYTHON!', message: 'x'.repeat(TEXT_MAX_CHARS + 1) }))).toBe('too-large')
    expect(code(() => result({ type: 'object', typeName: 'x'.repeat(257), text: '' }))).toBe('too-large')
    // A result with no picture may not use the room kept for pictures.
    const wide = Array.from({ length: 40 }, () => 'y'.repeat(TEXT_MAX_CHARS))
    expect(code(() => result({ type: 'grid', rows: 1, cols: 40, values: [wide] }))).toBe('too-large')
    expect(JSON.stringify({ values: [wide] }).length).toBeGreaterThan(RESULT_MAX_BYTES)
    expect(code(() => result({ type: 'image', png: b64(new Uint8Array(IMAGE_MAX_BYTES + 3)) }))).toBe('too-large')
  })

  test('a grid must be the rectangle it says it is', () => {
    expect(code(() => result({ type: 'grid', rows: 2, cols: 1, values: [[1]] }))).toBe('bad-grid')
    expect(code(() => result({ type: 'grid', rows: 1, cols: 2, values: [[1]] }))).toBe('bad-grid')
    expect(code(() => result({ type: 'grid', rows: 1, cols: 1, values: [1] }))).toBe('bad-grid')
    expect(code(() => result({ type: 'grid', rows: 0, cols: 0, values: [] }))).toBe('bad-grid')
    expect(code(() => result({ type: 'grid', rows: GRID_MAX_CELLS, cols: 2, values: [] }))).toBe('bad-grid')
    expect(code(() => result({ type: 'grid', rows: 1e9, cols: 1, values: [] }))).toBe('wrong-type')
    expect(code(() => result({ type: 'grid', rows: 1, cols: 1, values: [[{ formula: '=1' }]] }))).toBe('unknown-key')
    expect(code(() => result({ type: 'object', typeName: 'x', text: '', preview: [[1]] }))).toBe('not-an-object')
  })

  test('a picture must be base64 of a PNG', () => {
    expect(code(() => result({ type: 'image', png: 'not base64!' }))).toBe('bad-image')
    expect(code(() => result({ type: 'image', png: b64(new Uint8Array(32)) }))).toBe('bad-image')
    expect(code(() => result({ type: 'image', png: btoa('<svg xmlns="http://www.w3.org/2000/svg"/>    ') }))).toBe('bad-image')
    expect(code(() => result({ type: 'image', png: 5 }))).toBe('wrong-type')
    expect(code(() => result({ type: 'image', png: b64(PNG).slice(0, -1) }))).toBe('bad-image')
  })
})
