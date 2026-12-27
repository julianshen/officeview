import { LOCALS } from './program'
import { Kind, type Scalars } from './scalars'
import { LIMIT, type Syntax } from './syntax'

// Worker-local, arena-backed ordered scalar collections.
// Scalar slots 52000..56095 sit above Excel's sheet-name band (..51639) and
// below LocalArrays (57344..65535). One node index (1..4096) owns slot
// BASE_SLOT + node - 1 and MAX_KEY normalized ASCII bytes in keyBytes.
const SLOTS = LIMIT.frames * LOCALS // 8192 (valid collection ids: 1..8191)
const BASE_SLOT = 52000
const MAX_NODES = 4096
const PER_COLLECTION = 1024
const MAX_KEY = 64

export class LocalCollections {
  private readonly ready: Int32Array
  private readonly head: Int32Array
  private readonly tail: Int32Array
  private readonly length: Int32Array
  private readonly next: Int32Array
  private readonly prev: Int32Array
  private readonly owner: Int32Array
  private readonly keyLen: Int32Array
  private readonly keyBytes: Uint8Array
  private readonly scratch: Uint8Array
  private freeHead = 0
  private bump = 0

  constructor(private readonly s: Syntax, private readonly v: Scalars) {
    this.ready = s.words(SLOTS)
    this.head = s.words(SLOTS)
    this.tail = s.words(SLOTS)
    this.length = s.words(SLOTS)
    this.next = s.words(MAX_NODES + 1)
    this.prev = s.words(MAX_NODES + 1)
    this.owner = s.words(MAX_NODES + 1)
    this.keyLen = s.words(MAX_NODES + 1)
    const keys = s.words((MAX_NODES * MAX_KEY) / 4)
    this.keyBytes = new Uint8Array(s.memory, keys.byteOffset, MAX_NODES * MAX_KEY)
    const temp = s.words(MAX_KEY / 4)
    this.scratch = new Uint8Array(s.memory, temp.byteOffset, MAX_KEY)
  }

  private checkId(id: number, t: number): void {
    if (id < 1 || id >= SLOTS) this.s.fail('Limit', 'collection slots', t)
  }

  private requireReady(id: number, t: number): void {
    this.checkId(id, t)
    if (!this.ready[id]) this.s.fail('Runtime', 'uninitialized collection', t)
  }

  private checkSlot(slot: number, t: number): void {
    if (slot < 0 || slot >= this.v.type.length) this.s.fail('Limit', 'value slots', t)
  }

  private alloc(t: number): number {
    if (this.freeHead) {
      const node = this.freeHead
      this.freeHead = this.next[node]
      return node
    }
    if (this.bump < MAX_NODES) return ++this.bump
    this.s.fail('Limit', 'collection storage', t)
  }

  private release(node: number, t: number): void {
    this.owner[node] = 0
    this.prev[node] = 0
    this.keyLen[node] = 0
    this.v.put(BASE_SLOT + node - 1, Kind.Empty, 0, t)
    this.next[node] = this.freeHead
    this.freeHead = node
  }

  // Validate a 1..64 ASCII [A-Za-z][A-Za-z0-9_-]* key and write its
  // ASCII-lowercased bytes into scratch.
  private parseKey(slot: number, t: number): number {
    this.checkSlot(slot, t)
    const type = this.v.type[slot]
    if (type === Kind.Missing) this.s.fail('Unsupported', 'missing argument', t)
    if (type !== Kind.String) this.s.fail('Unsupported', 'collection key', t)
    const text = this.v.text(slot, t)
    const len = text.length
    if (len < 1 || len > MAX_KEY) this.s.fail('Unsupported', 'collection key', t)
    this.s.spend(t, len)
    for (let i = 0; i < len; i++) {
      let c = text.charCodeAt(i)
      if (c >= 65 && c <= 90) c += 32
      const alpha = c >= 97 && c <= 122
      const valid = alpha || (c >= 48 && c <= 57) || c === 95 || c === 45
      if (i === 0 ? !alpha : !valid) this.s.fail('Unsupported', 'collection key', t)
      this.scratch[i] = c
    }
    return len
  }

  private findByKey(id: number, len: number, t: number): number {
    for (let node = this.head[id]; node; node = this.next[node]) {
      this.s.spend(t)
      if (this.keyLen[node] !== len) continue
      const offset = (node - 1) * MAX_KEY
      let match = true
      for (let i = 0; i < len; i++) {
        this.s.spend(t)
        if (this.keyBytes[offset + i] !== this.scratch[i]) {
          match = false
          break
        }
      }
      if (match) return node
    }
    return 0
  }

  private locate(id: number, indexSlot: number, t: number): number {
    this.checkSlot(indexSlot, t)
    const type = this.v.type[indexSlot]
    if (type === Kind.Missing) this.s.fail('Unsupported', 'missing argument', t)
    if (type === Kind.Long) {
      const index = this.v.value[indexSlot]
      const count = this.length[id]
      if (index < 1 || index > count) this.s.fail('Runtime', 'collection index', t)
      if (index <= (count >> 1)) {
        let node = this.head[id]
        for (let i = 1; i < index; i++) {
          this.s.spend(t)
          node = this.next[node]
        }
        return node
      }
      let node = this.tail[id]
      for (let i = count; i > index; i--) {
        this.s.spend(t)
        node = this.prev[node]
      }
      return node
    }
    if (type === Kind.String) {
      const len = this.parseKey(indexSlot, t)
      const node = this.findByKey(id, len, t)
      if (!node) this.s.fail('Runtime', 'collection key', t)
      return node
    }
    this.s.fail('Unsupported', 'collection index', t)
  }

  reset(id: number, ready: boolean, t: number): void {
    this.s.spend(t)
    this.checkId(id, t)
    let node = this.head[id]
    while (node) {
      this.s.spend(t)
      const next = this.next[node]
      this.release(node, t)
      node = next
    }
    this.head[id] = 0
    this.tail[id] = 0
    this.length[id] = 0
    this.ready[id] = ready ? 1 : 0
  }

  count(id: number, t: number): number {
    this.s.spend(t)
    this.requireReady(id, t)
    return this.length[id]
  }

  add(id: number, itemSlot: number, keySlot: number, t: number): void {
    this.s.spend(t)
    this.requireReady(id, t)
    this.checkSlot(itemSlot, t)
    const itemType = this.v.type[itemSlot]
    if (itemType === Kind.Missing) this.s.fail('Unsupported', 'missing argument', t)
    if (itemType !== Kind.Empty && itemType !== Kind.Long && itemType !== Kind.Double &&
        itemType !== Kind.String && itemType !== Kind.Boolean && itemType !== Kind.Currency &&
        itemType !== Kind.Date) {
      this.s.fail('Unsupported', 'collection item', t)
    }
    const len = keySlot === -1 ? 0 : this.parseKey(keySlot, t)
    if (len > 0 && this.findByKey(id, len, t)) this.s.fail('Runtime', 'duplicate collection key', t)
    if (this.length[id] >= PER_COLLECTION) this.s.fail('Limit', 'collection items', t)
    const node = this.alloc(t)
    this.v.copy(BASE_SLOT + node - 1, itemSlot, t)
    this.keyLen[node] = len
    if (len > 0) {
      this.s.spend(t, len)
      const offset = (node - 1) * MAX_KEY
      for (let i = 0; i < len; i++) this.keyBytes[offset + i] = this.scratch[i]
    }
    const prev = this.tail[id]
    this.owner[node] = id
    this.prev[node] = prev
    this.next[node] = 0
    if (prev) this.next[prev] = node
    else this.head[id] = node
    this.tail[id] = node
    this.length[id]++
  }

  remove(id: number, indexSlot: number, t: number): void {
    this.s.spend(t)
    this.requireReady(id, t)
    const node = this.locate(id, indexSlot, t)
    const prev = this.prev[node]
    const next = this.next[node]
    if (prev) this.next[prev] = next
    else this.head[id] = next
    if (next) this.prev[next] = prev
    else this.tail[id] = prev
    this.length[id]--
    this.release(node, t)
  }

  item(id: number, indexSlot: number, destSlot: number, t: number): void {
    this.s.spend(t)
    this.requireReady(id, t)
    const node = this.locate(id, indexSlot, t)
    this.v.copy(destSlot, BASE_SLOT + node - 1, t)
  }

  first(id: number, t: number): number {
    this.s.spend(t)
    this.requireReady(id, t)
    return this.head[id]
  }

  advance(id: number, node: number, destSlot: number, t: number): number {
    this.s.spend(t)
    this.requireReady(id, t)
    if (node < 1 || node > MAX_NODES || this.owner[node] !== id) this.s.fail('Runtime', 'collection iterator', t)
    this.v.copy(destSlot, BASE_SLOT + node - 1, t)
    return this.next[node]
  }
}
