import { readFileSync } from 'node:fs'
import { expect, it } from 'vitest'
import { VbaError } from '../src/core/vba/compound'
import { macChineseTraditional } from '../src/core/vba/macChineseTraditional'
import { readProject } from '../src/core/vba/source'
import { fixture, metadata } from './helpers/vba-fixture'

// What macOS 27.2.1 itself decodes for every one- and two-byte sequence of its
// Traditional Chinese encoding, captured with scripts/mac-codepage-table.jxa.js.
const capture = readFileSync('validation/vba-native/2027-01-01/mac-chinese-traditional.txt', 'utf8').trim().split(/\r?\n/)
// The Mac marks a glyph variant with a private character after the real one, and
// gives the two unassigned single bytes private characters. Neither is text.
function expected(cell: string) {
  const units = cell.split('+').map(hex => parseInt(hex, 16)).filter(unit => unit < 0xf87c || unit > 0xf87f)
  return cell && !units.some(unit => unit === 0xf880 || unit === 0xf881) ? String.fromCharCode(...units) : undefined
}
function decoded(bytes: number[]) {
  try { return macChineseTraditional().decode(Uint8Array.from(bytes)) } catch (e) {
    if (e instanceof VbaError && e.code === 'invalid') return undefined
    throw e
  }
}

it('decodes every byte sequence as the Mac does', () => {
  let characters = 0
  for (const line of capture) {
    const [key, cells] = line.split(':')
    if (cells === undefined) continue
    cells.split(',').forEach((cell, i) => {
      const bytes = key === 'S' ? [i] : [parseInt(key, 16), 0x30 + i]
      const want = expected(cell)
      if (want !== undefined) characters++
      if (decoded(bytes) !== want) throw Error(`${bytes.map(b => b.toString(16)).join(' ')}: want ${cell || 'a refusal'}, got ${decoded(bytes)}`)
    })
  }
  expect(capture.filter(line => line.includes(':'))).toHaveLength(128)
  expect(characters).toBeGreaterThan(13461)
})

it('refuses a sequence cut short and joins runs across the special bytes', () => {
  expect(decoded([0xa4, 0x40, 0xa4])).toBeUndefined()
  expect(decoded([0x41, 0xa4, 0x40, 0xfd, 0xa4, 0x41, 0xa1, 0x41, 0x80, 0x42])).toBe('A一©乙，\\B')
  expect(decoded([])).toBe('')
})

it('reads a macro saved by Traditional Chinese Excel for Mac', () => {
  const big5 = (text: string) => Array.from(text, c => c.charCodeAt(0) < 128 ? c : ({ 發: '\xb5\x6f', 票: '\xb2\xbc', 總: '\xc1\x60', 計: '\xad\x70', '：': '\xa1\x47', 備: '\xb3\xc6', 註: '\xb5\xf9', '…': '\xff', '「': '\xa1\x75', '」': '\xa1\x76' } as Record<string, string>)[c]).join('')
  const source = 'Sub Total()\r\n  MsgBox "發票總計：" & 42 \' 「備註」…\r\nEnd Sub\r\n'
  const project = readProject(fixture(metadata.replace('Document=Book/&H00000000', 'Module=Book'), 3, 10002, big5(source)), true)
  if (project.protected) throw Error('protected')
  expect(project.modules[0].text).toBe(source)
})
