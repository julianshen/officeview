import { ArrayOp, LOCALS, type Program } from './program'
import { Kind, type Scalars } from './scalars'
import { join, split } from './strings'
import { LIMIT, Tag } from './syntax'

// Slots 57344..65535 are above the worksheet's last sheet name. Calls
// append to this region and can resize only their own tail of it. No
// reference to an element can cross a call or a statement boundary.
export class LocalArrays {
  private readonly mark: Int32Array
  private readonly head: Int32Array
  private readonly next: Int32Array
  private readonly start: Int32Array
  private readonly size: Int32Array
  private readonly lower: Int32Array
  private readonly upper: Int32Array
  private top: number

  constructor(private readonly program: Program, private readonly values: Scalars) {
    const s = program.s, slots = LIMIT.frames * LOCALS
    this.top = values.type.length - LIMIT.arrayStorage
    this.mark = s.words(LIMIT.frames)
    this.head = s.words(LIMIT.frames)
    this.next = s.words(slots)
    this.start = s.words(slots)
    this.size = s.words(slots)
    this.lower = s.words(2 * slots)
    this.upper = s.words(2 * slots)
  }
  enter(frame: number) {
    this.mark[frame] = this.top
    this.head[frame] = 0
  }
  leave(frame: number) {
    this.top = this.mark[frame]
  }
  declare(frame: number, decl: number) {
    const { s, slot } = this.program, id = frame * LOCALS + slot[decl]
    this.next[id] = this.head[frame]
    this.head[frame] = id
    this.size[id] = 0
    const first = s.c[decl], second = s.next[first]
    if (s.tag[first] === Tag.Dimension)
      this.resize(frame, decl, s.token[decl], false, s.a[first], s.b[first],
        second ? s.a[second] : 0, second ? s.b[second] : -1, !!second)
  }
  // A one-dimensional array has no second interval (0..-1). All actual
  // intervals are nonempty. Compute extents as numbers before narrowing.
  private resize(frame: number, decl: number, t: number, preserve: boolean,
    lo: number, hi: number, lo2: number, hi2: number, two: boolean) {
    const { s, slot } = this.program, id = frame * LOCALS + slot[decl], d = id * 2
    const old = this.size[id], rows = hi - lo + 1, cols = two ? hi2 - lo2 + 1 : 1
    if (rows < 1 || cols < 1) s.fail('Runtime', 'array bounds', t)
    if (preserve && old && (this.lower[d] !== lo || this.hasSecondDimension(id) !== two ||
        (two && (this.upper[d] !== hi || this.lower[d + 1] !== lo2))))
      s.fail('Runtime', 'ReDim Preserve', t)
    const otherElements = this.top - this.mark[frame] - old
    if (rows > LIMIT.arrayElements || cols > LIMIT.arrayElements || rows * cols > LIMIT.arrayElements - otherElements)
      s.fail('Limit', 'array elements', t)
    const size = rows * cols
    this.reserve(frame, id, size, t)
    this.lower[d] = lo
    this.upper[d] = hi
    this.lower[d + 1] = lo2
    this.upper[d + 1] = hi2
    // First subscript varies fastest. Changing only the last upper
    // bound preserves a contiguous prefix, including in two dimensions.
    this.reset(id, decl, preserve ? Math.min(old, size) : 0, t)
  }
  private hasSecondDimension(id: number) {
    return this.upper[2 * id + 1] >= this.lower[2 * id + 1]
  }
  private reserve(frame: number, id: number, size: number, t: number) {
    const s = this.program.s, old = this.size[id], delta = size - old
    if (!delta) return
    if (this.top + delta > this.values.type.length) s.fail('Limit', 'array storage', t)
    if (!old) this.start[id] = this.top
    const end = this.start[id] + old
    if (end < this.top) {
      this.values.move(end + delta, end, this.top, t)
      for (let other = this.head[frame]; other; other = this.next[other]) {
        s.spend(t)
        if (this.size[other] && this.start[other] >= end) this.start[other] += delta
      }
    }
    this.size[id] = size
    this.top += delta
  }
  private reset(id: number, decl: number, from: number, t: number) {
    this.program.s.spend(t, this.size[id] - from)
    for (let i = from; i < this.size[id]; i++)
      this.values.put(this.start[id] + i, this.program.locals[decl], 0, t)
  }
  private integer(slot: number, arg: number, t: number, feature: string) {
    if (this.values.type[slot] === Kind.Double && this.program.minimumLong(arg)) return -2147483648
    if (this.values.type[slot] !== Kind.Long) this.program.s.fail('Unsupported', feature, t)
    return this.values.value[slot]
  }
  change(frame: number, stmt: number, first: number) {
    const { s, array, slot } = this.program, decl = array[stmt], t = s.token[stmt]
    if (s.tag[stmt] === Tag.Erase) {
      const id = frame * LOCALS + slot[decl]
      if (s.tag[s.c[decl]] === Tag.Dynamic) this.reserve(frame, id, 0, t)
      else this.reset(id, decl, 0, t)
      return
    }
    const d = s.b[stmt], second = s.next[d]
    const bound = (i: number, arg: number) => this.integer(first + i, arg, s.token[arg], 'array bound type')
    this.resize(frame, decl, t, !!s.flags[stmt], bound(0, s.a[d]), bound(1, s.b[d]),
      second ? bound(2, s.a[second]) : 0, second ? bound(3, s.b[second]) : -1, !!second)
  }
  private allocated(frame: number, decl: number, t: number) {
    const id = frame * LOCALS + this.program.slot[decl]
    // A Variant before its first range load is Empty. Do not let an
    // error handler mistake this unsupported access for VBA error 9.
    if (!this.size[id] && !this.program.s.c[decl]) this.program.s.fail('Unsupported', 'empty Variant array', t)
    if (!this.size[id]) this.program.s.fail('Runtime', 'unallocated array', t)
    return id
  }
  // Replace a dynamic array with an empty one-based rectangle.
  allocate(frame: number, decl: number, rows: number, cols: number, t: number) {
    this.resize(frame, decl, t, false, 1, rows, 1, cols, true)
    return this.start[frame * LOCALS + this.program.slot[decl]]
  }
  split(frame: number, stmt: number, first: number) {
    const { s, array, count, slot } = this.program, decl = array[stmt], rhs = s.b[stmt], t = s.token[s.a[rhs]]
    split(this.values, first, t, count[rhs], size => {
      this.resize(frame, decl, t, false, 0, size - 1, 0, -1, false)
      return this.start[frame * LOCALS + slot[decl]]
    })
  }
  // Pass the storage of a two-dimensional array to one synchronous transfer.
  matrix(frame: number, decl: number, t: number, use: (start: number, rows: number, cols: number) => void) {
    const id = this.allocated(frame, decl, t), d = 2 * id
    if (!this.hasSecondDimension(id)) this.program.s.fail('Runtime', 'array rank', t)
    use(this.start[id], this.upper[d] - this.lower[d] + 1, this.upper[d + 1] - this.lower[d + 1] + 1)
  }
  // Resolve the address anew on each step. Resizing a different local
  // can move this allocation while its For Each loop is active.
  visit(frame: number, decl: number, index: number, dest: number, t: number) {
    const id = this.allocated(frame, decl, t), size = this.size[id]
    this.program.s.spend(t)
    // MS-VBAL 5.4.2.4 leaves the final element on normal completion.
    // Exit For bypasses the last copy.
    this.values.copy(dest, this.start[id] + Math.min(index, size - 1), t)
    return index < size
  }
  operation(frame: number, node: number, slot: number, t: number) {
    const { s, array, count } = this.program, op = s.flags[node]
    const id = this.allocated(frame, array[node], t), rank = this.hasSecondDimension(id) ? 2 : 1
    if (op === ArrayOp.Join) {
      if (rank !== 1) s.fail('Runtime', 'array rank', t)
      join(this.values, slot, t, count[node], this.start[id], this.size[id])
      return 0
    }
    if (op === ArrayOp.Lower || op === ArrayOp.Upper) {
      const n = count[node] ? this.integer(slot, s.next[s.b[node]], t, 'array index type') : 1
      if (n < 1 || n > rank) s.fail('Runtime', 'array dimension', t)
      const d = 2 * id + n - 1
      this.values.put(slot, Kind.Long, op === ArrayOp.Lower ? this.lower[d] : this.upper[d], t)
      return 0
    }
    if (rank !== count[node]) s.fail('Runtime', 'array rank', t)
    let element = this.start[id], stride = 1, arg = s.b[node]
    for (let i = 0; i < rank; i++, arg = s.next[arg]) {
      s.spend(t)
      const d = 2 * id + i, n = this.integer(slot + i, arg, t, 'array index type')
      if (n < this.lower[d] || n > this.upper[d]) s.fail('Runtime', 'array subscript', t)
      element += (n - this.lower[d]) * stride
      stride *= this.upper[d] - this.lower[d] + 1
    }
    if (op === ArrayOp.Write) return element
    this.values.copy(slot, element, t)
    return 0
  }
}
