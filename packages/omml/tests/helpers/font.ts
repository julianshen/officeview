import { readFileSync } from 'node:fs'

export const fontBytes = (): Uint8Array => new Uint8Array(readFileSync(new URL('../../fonts/STIXTwoMath-Regular.otf', import.meta.url)))

export function fixture<T = any>(name: 'metrics' | 'outlines' | 'math'): T {
  return JSON.parse(readFileSync(new URL(`../fixtures/stix-oracle-${name}.json`, import.meta.url), 'utf8'))
}

/** The byte offset of the table directory record for `tag`, or -1. */
export function recordOffset(bytes: Uint8Array, tag: string): number {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const count = view.getUint16(4)
  for (let i = 0; i < count; i++) {
    const at = 12 + i * 16
    if (String.fromCharCode(...bytes.subarray(at, at + 4)) === tag) return at
  }
  return -1
}

/** A copy of the font with one table's directory tag renamed. */
export function renameTable(bytes: Uint8Array, from: string, to: string): Uint8Array {
  const copy = bytes.slice()
  const at = recordOffset(copy, from)
  if (at < 0) throw new Error(`no ${from} table`)
  for (let i = 0; i < 4; i++) copy[at + i] = to.charCodeAt(i)
  return copy
}

/** The [offset, length] of a table. */
export function tableRange(bytes: Uint8Array, tag: string): [number, number] {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const at = recordOffset(bytes, tag)
  return [view.getUint32(at + 8), view.getUint32(at + 12)]
}
