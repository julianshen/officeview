import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { capture, generate, PAGES, trails } from '../scripts/generate-mac-codepages'
import { VbaError } from '../src/core/vba/compound'
import { macDecoder } from '../src/core/vba/macCodePages'
import { readProject } from '../src/core/vba/source'
import { fixture, metadata } from './helpers/vba-fixture'

function decoded(cp: number, bytes: number[]) {
  try { return macDecoder(cp)!.decode(Uint8Array.from(bytes)) } catch (e) {
    if (e instanceof VbaError && e.code === 'invalid') return undefined
    throw e
  }
}
const hex = (bytes: number[]) => bytes.map(b => b.toString(16)).join(' ')

it('keeps the generated tables in step with the captures', () => {
  expect(generate()).toBe(readFileSync('src/core/vba/macCodePages.data.ts', 'utf8'))
})

// Each capture is what macOS 27.2.1 itself decodes for every single byte and every
// pair of a lead byte 81 to FF with a trail byte 30 to FF. The reader departs from
// it in the ways scripts/generate-mac-codepages.ts states, and nowhere else.
describe.each([[10001, 9636], [10002, 13461], [10003, 9552], [10008, 7480]])('code page %i', (cp, count) => {
  const page = PAGES[cp]
  const { single, rows } = capture(page)

  it('decodes every byte sequence as the Mac does', () => {
    let characters = 0
    for (let b = 0; b < 256; b++) if (decoded(cp, [b]) !== single[b]) throw Error(`${hex([b])}: want ${single[b]}, got ${decoded(cp, [b])}`)
    expect(rows.size).toBe(127)
    for (const [lead, cells] of rows) {
      const valid = new Set(trails(page, lead))
      for (let trail = 0x30; trail <= 0xff; trail++) {
        // A lead that is a character by itself leaves the second byte to be read alone.
        const want = single[lead] === undefined ? (valid.has(trail) ? cells[trail - 0x30] : undefined) : single[trail] === undefined ? undefined : single[lead] + single[trail]
        if (want !== undefined && single[lead] === undefined) characters++
        const got = decoded(cp, [lead, trail])
        if (got !== want) throw Error(`${hex([lead, trail])}: want ${want}, got ${got}`)
      }
    }
    expect(characters).toBe(count)
  })

  it('refuses a sequence cut short', () => {
    const lead = [...rows.keys()].find(b => single[b] === undefined && trails(page, b).length)!
    expect(decoded(cp, [0x41, lead])).toBeUndefined()
    expect(decoded(cp, [])).toBe('')
  })
})

it('joins runs across the special bytes', () => {
  expect(decoded(10002, [0x41, 0xa4, 0x40, 0xfd, 0xa4, 0x41, 0xa1, 0x41, 0x80, 0x42])).toBe('A一©乙，\\B')
  expect(decoded(10001, [0x43, 0x3a, 0x5c, 0x93, 0xfa, 0x96, 0x7b, 0x80, 0xb1, 0x81, 0x42])).toBe('C:\\日本\\ｱ。')
  expect(decoded(10003, [0xc7, 0xd1, 0xb1, 0xdb, 0x83, 0xa1, 0xa1])).toBe('한글©\u3000')
  expect(decoded(10008, [0xd6, 0xd0, 0xce, 0xc4, 0xfe, 0xa1, 0xa3])).toBe('中文™。')
})

it.each([
  [10001, '\x90\xbf\x8b\x81\x8f\x91\x81\x46', '請求書：'],
  [10002, '\xb5\x6f\xb2\xbc\xc1\x60\xad\x70\xa1\x47\xa1\x75\xb3\xc6\xb5\xf9\xa1\x76\xff', '發票總計：「備註」…'],
  [10003, '\xc3\xbb\xb1\xb8\xbc\xad', '청구서'],
  [10008, '\xb7\xa2\xc6\xb1\xd7\xdc\xbc\xc6\xa3\xba', '发票总计：'],
])('reads a macro saved with code page %i', (cp, bytes, text) => {
  const source = (label: string) => 'Sub Total()\r\n  MsgBox "' + label + '" & 42 \' ' + label + '\r\nEnd Sub\r\n'
  const project = readProject(fixture(metadata.replace('Document=Book/&H00000000', 'Module=Book'), 3, cp, source(bytes)), true)
  if (project.protected) throw Error('protected')
  expect(project.modules[0].text).toBe(source(text))
})
