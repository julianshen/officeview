import { describe, expect, test } from 'vitest'
import { streamSourceFromSearch } from '../src/demo/streamSource'

describe('streamSourceFromSearch', () => {
  test('a ws or wss url becomes a stream source, alongside ?controller', () => {
    expect(streamSourceFromSearch('?controller&stream=ws%3A%2F%2Flocalhost%3A8787%2Fstream%3Fdoc%3Da.docx%26copy%3D1'))
      .toEqual({ kind: 'stream', url: 'ws://localhost:8787/stream?doc=a.docx&copy=1' })
    expect(streamSourceFromSearch('?stream=wss://h/stream?doc=a.pptx')).toEqual({ kind: 'stream', url: 'wss://h/stream?doc=a.pptx' })
  })
  test('absent, empty, malformed or non-ws values are ignored', () => {
    for (const q of ['', '?controller', '?stream=', '?stream=nope', '?stream=http://h/x', '?stream=javascript:alert(1)']) expect(streamSourceFromSearch(q)).toBeNull()
  })
})
