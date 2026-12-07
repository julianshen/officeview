/** The sfnt table directory. Every record is validated (offset + length within the file) before any table is read. */
import { FontReadError, Reader } from './reader.js'

export type TableDirectory = Map<string, Reader>

const VERSIONS = new Set([0x00010000, 0x4f54544f /* OTTO */, 0x74727565 /* true */])

export function readDirectory(file: Reader): TableDirectory {
  const version = file.u32(0)
  if (!VERSIONS.has(version)) throw new FontReadError(`unknown sfnt version 0x${version.toString(16)}`)
  const count = file.u16(4)
  const tables: TableDirectory = new Map()
  for (let i = 0; i < count; i++) {
    const record = 12 + i * 16
    const tag = file.tag(record)
    const offset = file.u32(record + 8)
    const length = file.u32(record + 12)
    if (offset + length > file.length) throw new FontReadError(`table ${tag} at ${offset}+${length} past ${file.length}`)
    if (!tables.has(tag)) tables.set(tag, file.sub(offset, length))
  }
  return tables
}
