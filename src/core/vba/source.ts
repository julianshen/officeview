import { check, compound, VbaError } from './compound'
import { decompress } from './compression'
import { macChineseTraditional } from './macChineseTraditional'

export interface VbaModule {
  name: string
  kind: 'standard' | 'document' | 'class' | 'form'
  text: string
  automatic: string[]
}
export type Project = { protected: true } | { protected: false; modules: VbaModule[] }

// MS-OVBA §§2.3.1.15–17. Accept only the canonical unprotected metadata:
// no restrictions, empty password marker, visible project. Compare the public
// constants in their stored representation. Never read a password or hash.
function matchesMarker(hex: string, key: number, expected: number[]) {
  if (!/^[0-9a-f]{16,28}$/i.test(hex)) return false
  const at = (n: number) => parseInt(hex.slice(n * 2, n * 2 + 2), 16)
  const seed = at(0), padding = (seed >> 1) & 3
  if (hex.length !== 2 * (7 + padding + expected.length) || at(1) !== (seed ^ 2) || at(2) !== (seed ^ key)) return false
  let previous = key
  for (let i = 3; i < 3 + padding; i++) previous = at(i) ^ ((previous + at(i - 2)) & 255)
  let i = 3 + padding
  for (const byte of [expected.length, 0, 0, 0, ...expected]) {
    if (at(i) !== (byte ^ ((previous + at(i - 2)) & 255))) return false
    previous = byte
    i++
  }
  return true
}

function unlocked(project: Uint8Array) {
  const fields = new Map<string, string>()
  for (const line of new TextDecoder('windows-1252').decode(project).split(/\r\n?|\n/)) {
    if (!/^\s*(?:ID|CMG|DPB|GC)\b/i.test(line)) continue
    const field = /^(ID|CMG|DPB|GC)="([^"]{1,64})"$/.exec(line)
    if (!field || fields.has(field[1])) return false
    fields.set(field[1], field[2])
  }
  const id = fields.get('ID') ?? ''
  if (!/^\{[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\}$/i.test(id)) return false
  const key = [...id].reduce((sum, c) => sum + c.charCodeAt(0), 0) & 255
  return matchesMarker(fields.get('CMG') ?? '', key, [0, 0, 0, 0])
    && matchesMarker(fields.get('DPB') ?? '', key, [0])
    && matchesMarker(fields.get('GC') ?? '', key, [255])
}

type Decoder = { decode(bytes: Uint8Array): string }
function decoder(cp: number): Decoder {
  if (cp === 10002) return macChineseTraditional()
  const labels: Record<number, string> = { 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 65001: 'utf-8', 10000: 'macintosh', 874: 'windows-874' }
  const label = cp >= 1250 && cp <= 1258 ? 'windows-' + cp : labels[cp]
  check(label, 'encoding')
  return new TextDecoder(label, { fatal: true })
}

// MS-OVBA §2.3.4.2. Skip length-delimited project and reference records,
// never search inside a reference or a name for a module header.
function directory(data: Uint8Array) {
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength)
  let p = 0, records = 0
  function take(n: number) {
    check(p + n <= data.length)
    const start = p
    p += n
    return start
  }
  const word = () => view.getUint16(take(2), true)
  const uint = () => view.getUint32(take(4), true)
  const peek = () => { check(p + 2 <= data.length); return view.getUint16(p, true) }
  function record(tag: number, size?: number) {
    check(++records <= 8192, 'limit')
    check(word() === tag)
    const n = uint()
    check(size === undefined || size === n)
    const start = take(n)
    return data.subarray(start, p)
  }
  const number = (tag: number, size: 2 | 4) => {
    record(tag, size)
    return size === 2 ? view.getUint16(p - size, true) : view.getUint32(p - size, true)
  }
  record(1, 4)
  if (peek() === 0x4a) record(0x4a, 4)
  record(2, 4)
  record(0x14, 4)
  const ansi = decoder(number(3, 2))
  const wide = new TextDecoder('utf-16le', { fatal: true })
  while (peek() !== 0x0f) {
    const tag = peek()
    check([4, 5, 6, 7, 8, 9, 12, 13, 14, 0x16, 0x2f, 0x30, 0x33, 0x3c, 0x3d, 0x3e, 0x40].includes(tag))
    if (tag === 9) { record(tag, 4); take(2) } // PROJECTVERSION has a reserved field instead of a size.
    else record(tag)
  }
  const count = number(15, 2)
  check(count <= 256, 'limit')
  record(0x13, 2)
  const modules = []
  function name(tag: number, encoding: Decoder) {
    const bytes = record(tag)
    check(bytes.length <= 512, 'limit')
    const text = encoding.decode(bytes)
    check(text.length && !/[\0\r\n/\\]/.test(text))
    return text
  }
  for (let i = 0; i < count; i++) {
    let title = name(0x19, ansi)
    if (peek() === 0x47) title = name(0x47, wide)
    const legacy = name(0x1a, ansi)
    const stream = record(0x32)
    check(stream.length <= 128, 'limit')
    const streamName = wide.decode(stream) || legacy
    record(0x1c)
    record(0x48)
    const offset = number(0x31, 4)
    record(0x1e, 4)
    record(0x2c, 2)
    const kind = peek()
    check(kind === 0x21 || kind === 0x22)
    record(kind, 0)
    if (peek() === 0x25) record(0x25, 0)
    if (peek() === 0x28) record(0x28, 0)
    record(0x2b, 0)
    modules.push({ title, streamName, offset, standard: kind === 0x21 })
  }
  record(0x10, 0)
  check(p === data.length)
  return { ansi, modules }
}

export function readProject(bytes: Uint8Array, requireIdentity = false): Project {
  try {
    const file = compound(bytes)
    const project = file.project()
    if (!unlocked(project)) return { protected: true }
    const mode = requireIdentity ? 'strict' : 'view'
    const dir = directory(decompress(file.module('dir'), new Uint8Array(1024 * 1024), mode))
    const kinds = new Map<string, VbaModule['kind']>()
    for (const line of dir.ansi.decode(project).split(/\r\n?|\n/)) {
      const match = /^(Document|BaseClass|Class|Module)=([^/]+)/.exec(line)
      if (match && requireIdentity) check(!kinds.has(match[2].toUpperCase()))
      if (match) kinds.set(match[2].toUpperCase(), match[1] === 'Document' ? 'document' : match[1] === 'BaseClass' ? 'form' : match[1] === 'Module' ? 'standard' : 'class')
    }
    if (requireIdentity) check(kinds.size === dir.modules.length)
    const seen = new Set<string>()
    const titles = new Set<string>()
    const arena = new Uint8Array(4 * 1024 * 1024)
    let total = 0
    const modules = dir.modules.map(({ title, streamName, offset, standard }): VbaModule => {
      if (requireIdentity) {
        const kind = kinds.get(title.toUpperCase())
        check(kind && (kind === 'standard') === standard && !seen.has(streamName.toUpperCase()))
        seen.add(streamName.toUpperCase())
        check(!titles.has(title.toUpperCase()))
        titles.add(title.toUpperCase())
      }
      const raw = file.module(streamName)
      check(offset < raw.length)
      const source = decompress(raw.subarray(offset), arena.subarray(total, total + 1024 * 1024), mode)
      total += source.length
      const text = dir.ansi.decode(source)
      const automatic = new Set<string>()
      for (const m of text.matchAll(/^[ \t]*(?:(?:Private|Public|Friend|Static)[ \t]+)?Sub[ \t]+(Auto_?Open|Auto_?Close|Document_Open|Document_Close|Workbook_Open|Workbook_BeforeClose)\b/gim)) automatic.add(m[1].toLowerCase())
      return { name: title, kind: kinds.get(title.toUpperCase()) ?? (standard ? 'standard' : 'class'), text, automatic: [...automatic] }
    })
    return { protected: false, modules }
  } catch (e) {
    if (e instanceof VbaError) throw e
    throw new VbaError('invalid')
  }
}
