// MS-CFB §§2.2–2.6. Read only the three namespaces used by MS-OVBA.
// No recursion, unbounded directory traversal or allocation from a stream size.
export const MAX_PROJECT = 16 * 1024 * 1024
export class VbaError extends Error {
  constructor(readonly code: 'invalid' | 'limit' | 'encoding') { super('VBA source: ' + code) }
}
export function check(ok: unknown, code: VbaError['code'] = 'invalid'): asserts ok {
  if (!ok) throw new VbaError(code)
}

const END = 0xfffffffe, FREE = 0xffffffff
const SECTOR = 0xfffffffd, DIFAT = 0xfffffffc
const MAX_DIRECTORY = 4096
interface Entry { name: string; kind: number; start: number; size: number; left: number; right: number; child: number }

export function compound(bytes: Uint8Array) {
  check(bytes.length <= MAX_PROJECT, 'limit')
  check(bytes.length >= 512)
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const word = (i: number) => v.getUint16(i, true)
  const uint = (i: number) => v.getUint32(i, true)
  check(uint(0) === 0xe011cfd0 && uint(4) === 0xe11ab1a1 && word(28) === 0xfffe)
  const version = word(26)
  check((version === 3 && word(30) === 9) || (version === 4 && word(30) === 12))
  check(word(32) === 6 && uint(56) === 4096)
  const width = 1 << word(30), count = bytes.length / width - 1
  check(Number.isInteger(count) && count > 0)
  const used = new Set<number>()
  function claim(id: number) {
    check(id < count && !used.has(id))
    used.add(id)
    return (id + 1) * width
  }

  const fatCount = uint(44), difCount = uint(72)
  check(fatCount > 0 && fatCount <= count && difCount <= count)
  const fat: number[] = [], fatIds: number[] = [], difIds: number[] = []
  function appendFat(id: number) {
    if (id === FREE) return
    check(fatIds.length < fatCount)
    const base = claim(id)
    fatIds.push(id)
    for (let j = 0; j < width && fat.length < count; j += 4) fat.push(uint(base + j))
  }
  for (let p = 76; p < 512; p += 4) appendFat(uint(p))
  let dif = uint(68)
  for (let n = 0; n < difCount; n++) {
    const base = claim(dif)
    difIds.push(dif)
    for (let j = 0; j < width - 4; j += 4) appendFat(uint(base + j))
    dif = uint(base + width - 4)
  }
  check((dif === END || (!difCount && dif === FREE)) && fatIds.length === fatCount && fat.length === count)
  check(fatIds.every(i => fat[i] === SECTOR) && difIds.every(i => fat[i] === DIFAT))

  // Each sector belongs to one chain. Validate the chain before allocating.
  function chain(start: number, limit: number, size?: number) {
    const offsets: number[] = []
    for (let id = start; id !== END; id = fat[id]) {
      check(offsets.length * width < limit, 'limit')
      offsets.push(claim(id))
    }
    const length = size ?? offsets.length * width
    check(length <= limit && offsets.length === Math.ceil(length / width))
    const out = new Uint8Array(length)
    offsets.forEach((p, i) => out.set(bytes.subarray(p, p + Math.min(width, length - i * width)), i * width))
    return out
  }
  const dir = chain(uint(48), MAX_DIRECTORY * 128)
  check(dir.length && (version === 3 || dir.length === uint(40) * width))
  const d = new DataView(dir.buffer)
  const entries = new Set<number>()
  function entry(id: number) {
    const p = id * 128
    check(p < dir.length && !entries.has(id))
    const len = d.getUint16(p + 64, true), kind = dir[p + 66]
    check(len >= 4 && len <= 64 && !(len % 2) && !d.getUint16(p + len - 2, true))
    check(id === 0 ? kind === 5 : kind === 1 || kind === 2)
    const name = new TextDecoder('utf-16le').decode(dir.subarray(p, p + len - 2)).toUpperCase()
    check(!/[\0/\\]/.test(name))
    const field = (n: number) => d.getUint32(p + n, true)
    const e = { name, kind, left: field(68), right: field(72), child: field(76), start: field(116), size: field(120) }
    check((version === 3 || !field(124)) && e.size <= MAX_PROJECT, 'limit')
    entries.add(id)
    return e
  }
  const root = entry(0)
  check(root.name === 'ROOT ENTRY' && root.left === FREE && root.right === FREE)
  function children(parent: Entry) {
    const result = new Map<string, Entry>()
    const todo = [parent.child]
    while (todo.length) {
      const id = todo.pop()!
      if (id === FREE) continue
      const e = entry(id)
      check(!result.has(e.name))
      result.set(e.name, e)
      todo.push(e.left, e.right)
    }
    return result
  }
  const top = children(root), storage = top.get('VBA')
  check(storage?.kind === 1)
  const vba = children(storage)
  const mini = chain(root.start, MAX_PROJECT, root.size)
  const table = chain(uint(60), MAX_PROJECT, uint(64) * width)
  const miniFat = new DataView(table.buffer), smallUsed = new Set<number>()
  function stream(e: Entry | undefined, limit = MAX_PROJECT) {
    check(e?.kind === 2 && e.child === FREE)
    check(e.size <= limit, 'limit')
    if (e.size >= 4096) return chain(e.start, MAX_PROJECT, e.size)
    const out = new Uint8Array(e.size)
    let id = e.start
    for (let p = 0; p < e.size; p += 64) {
      const take = Math.min(64, e.size - p)
      check(id * 4 + 4 <= table.length && id * 64 + take <= mini.length && !smallUsed.has(id))
      smallUsed.add(id)
      out.set(mini.subarray(id * 64, id * 64 + take), p)
      id = miniFat.getUint32(id * 4, true)
    }
    check(id === END)
    return out
  }
  return { project: () => stream(top.get('PROJECT'), 256 * 1024), module: (name: string) => stream(vba.get(name.toUpperCase())) }
}
