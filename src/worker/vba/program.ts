import { currencyLiteral, fromNumber } from './currency'
import { LIMIT, ParamMode, Syntax, Tag } from './syntax'
import { ErrOp } from './errors'
import { InputOp, type RangeInputs } from './rangeInputs'
import { Kind, numberKind, scalar } from './scalars'

export const STRIDE = 1024
export const LOCALS = 256
export const STACK = 512
export enum CollectionOp { Count, Item, Add, Remove }
export enum ArrayOp { Read, Write, Lower, Upper, Join }
// Flags of an Assign that moves an array instead of one scalar.
export enum Transfer { None, Load, Store, Copy, Split }
const builtins = new Map([
  ['dateserial', 3], ['dateadd', 3], ['datediff', 3], ['cdate', 1],
  ['year', 1], ['month', 1], ['day', 1], ['weekday', 1],
  ['lbound', 1], ['ubound', 1], ['cdbl', 1], ['cbool', 1], ['cstr', 1],
  ['isempty', 1], ['ismissing', 1], ['abs', 1], ['ccur', 1], ['cint', 1], ['clng', 1], ['round', 1], ['int', 1], ['fix', 1],
  ['len', 1], ['left', 2], ['right', 2], ['mid', 2], ['trim', 1],
  ['ucase', 1], ['lcase', 1], ['instr', 2], ['replace', 3], ['split', 1], ['join', 1],
])
function signature(name: string, count: number) {
  const min = builtins.get(name)
  if (!min || count < min) return false
  const optional = name === 'replace' || name === 'split' ? 2 : ['mid', 'round', 'instr', 'join'].includes(name) ? 1 : 0
  return count <= min + optional
}
export interface Adapter {
  // A declared identifier must never silently acquire a host capability.
  reserves(name: string): boolean
  // Return a positive closed operation ID and append only the arguments.
  // Captures and references are positive With/Each nodes or negative local
  // offsets. Zero never names storage.
  bind(id: number, write: boolean, invoke: boolean, argument: (id: number) => void,
    capture: number, reference: (node: number) => number): number
  // Turn a bound range read into one that also keeps its rectangle for a
  // transfer. Return zero for any other operation.
  transfer(op: number): number
}

// Validate reachable procedures before dispatch, including dead branches. Every
// executable expression has a postorder list, so nested calls resume without
// recursion. No bytecode or JS is generated from source.
export class Program {
  readonly locals: Int32Array
  readonly count: Int32Array
  readonly slot: Int32Array
  // Array operations name a declaration. Its slot selects frame-local storage.
  readonly array: Int32Array
  // Local, Set, Each and each bound operation point to a Collection declaration.
  readonly collection: Int32Array
  // One plus the argument position of the Range parameter that a parameter,
  // Each or bound read uses. The flags of a read hold its InputOp.
  readonly input: Int32Array
  readonly callee: Int32Array
  readonly member: Int32Array
  // ErrOp of a bound member of Err.
  readonly err: Int32Array
  readonly begin: Int32Array
  readonly after: Int32Array
  readonly params: Int32Array
  readonly required: Int32Array
  private readonly declarations: Int32Array
  // Lexical scope while binding one procedure. Each Next closes its
  // iterator even when the loop body contains a conditional exit.
  private readonly iterators: Int32Array
  private readonly traversals: Int32Array
  private readonly matrixUses: Int32Array
  private readonly todo: Int32Array
  private readonly args: Int32Array
  private readonly reachable: Int32Array
  private readonly queue: Int32Array
  private end = 0
  private proc = 0
  private variables = 0
  private elements = 0
  private hasIndexedLocals = false
  private hasInputs = false
  private last = 0
  constructor(readonly s: Syntax, readonly pure: boolean, private readonly adapter?: Adapter,
    readonly inputs?: RangeInputs) {
    const table = () => s.words(LIMIT.nodes + 1)
    this.reachable = table()
    this.queue = table()
    this.locals = table()
    this.count = table()
    this.slot = table()
    this.array = table()
    this.collection = table()
    this.input = table()
    this.callee = table()
    this.member = table()
    this.err = table()
    this.begin = table()
    this.after = table()
    this.params = table()
    this.required = table()
    this.declarations = s.words(LOCALS)
    this.iterators = s.words(LOCALS)
    this.traversals = s.words(LOCALS)
    this.matrixUses = s.words(LOCALS)
    this.todo = s.words(STACK)
    this.args = s.words(64)
  }
  private resolve(t: number) {
    const s = this.s, name = s.word(t)
    for (let id = s.first; id; id = s.next[s.jump[id]]) {
      s.spend(t)
      if (name === s.word(s.a[id])) return id
    }
    return 0
  }
  private local(t: number) {
    const name = this.s.word(t)
    for (let i = 1; i <= this.variables; i++) {
      this.s.spend(t)
      if (this.s.word(this.s.a[this.declarations[i]]) === name) return i
    }
    return 0
  }
  private reserved(name: string) {
    return builtins.has(name) || ['date', 'time', 'now', 'timer', 'msgbox', 'err'].includes(name) || this.adapter?.reserves(name)
  }
  private declare(id: number) {
    const s = this.s, t = s.a[id]
    if (s.tag[id] === Tag.Local && s.c[id]) {
      this.hasIndexedLocals = true
      this.array[id] = id
    }
    if (this.array[id] && s.tag[s.c[id]] === Tag.Dimension) {
      let size = 1
      for (let d = s.c[id]; d; d = s.next[d]) {
        s.spend(s.token[d])
        const extent = s.b[d] - s.a[d] + 1
        if (extent < 1 || extent > LIMIT.arrayElements || size * extent > LIMIT.arrayElements - this.elements)
          s.fail('Limit', 'array elements', s.token[d])
        size *= extent
      }
      this.elements += size
    }
    if (this.local(t) || this.reserved(s.word(t)) || (id !== this.proc && this.resolve(t)))
      s.fail('Unsupported', 'ambiguous declaration', t)
    if (++this.variables >= LOCALS) s.fail('Limit', 'locals', t)
    this.declarations[this.variables] = id
    this.slot[id] = this.variables
    this.locals[id] = scalar(s.word(id === this.proc ? s.c[id] : s.b[id]))
    if (s.tag[id] === Tag.Local && s.word(s.b[id]) === 'collection') {
      this.hasIndexedLocals = true
      this.collection[id] = id
    } else if (s.tag[id] === Tag.Local && s.word(s.b[id]) === 'range') {
      // A pure procedure can use a Range only as a snapshot cursor.
      if (!this.hasInputs && (!this.adapter || this.pure)) s.fail('Unsupported', 'range variable', t)
    } else if (s.tag[id] === Tag.Parameter && s.word(s.b[id]) === 'range') {
      // Only a formula chain supplies snapshots.
      if (!this.pure || !this.inputs) s.fail('Unsupported', 'range parameter', t)
      this.hasInputs = true
    } else if (!this.locals[id]) s.fail('Unsupported', 'scalar type', t)
  }
  // The positive magnitude of the smallest Long is a Double in isolation.
  // Recognize it in signed defaults and array subscripts.
  minimumLong(root: number) {
    const s = this.s
    return s.tag[root] === Tag.Unary && s.word(s.token[root]) === '-' &&
      s.tag[s.a[root]] === Tag.Number && /^0*2147483648$/.test(s.raw(s.token[s.a[root]]))
  }
  private literalKind(tag: Tag, t: number) {
    switch (tag) {
      case Tag.Number: return numberKind(this.s.raw(t))
      case Tag.Date: return Kind.Date
      case Tag.Currency: return Kind.Currency
      case Tag.Text: return Kind.String
      case Tag.Boolean: return Kind.Boolean
      default: return this.s.fail('Unsupported', 'literal type', t)
    }
  }
  // The parser limits defaults to scalar literals with an optional sign.
  // Validate even when an explicit argument overrides the default.
  private checkDefault(param: number) {
    const s = this.s, root = s.c[param], id = s.tag[root] === Tag.Unary ? s.a[root] : root
    const t = s.token[id], tag = s.tag[id], type = this.locals[param]
    const kind = this.literalKind(tag, t)
    s.spend(t)
    if (type === Kind.Long && this.minimumLong(root)) return
    if (type === Kind.Integer && kind === Kind.Long) {
      const n = Number(s.raw(t))
      if (n > (s.word(s.token[root]) === '-' ? 32768 : 32767)) s.fail('Runtime', 'overflow', t)
      return
    }
    if (kind === Kind.Currency) currencyLiteral(s, t)
    if (tag === Tag.Number) {
      const n = Number(s.raw(t))
      if (n > Number.MAX_SAFE_INTEGER) s.fail('Unsupported', 'numeric precision', t)
      if (type === Kind.Currency) fromNumber(s, t, s.word(s.token[root]) === '-' ? -n : n)
    }
    if (type !== Kind.Variant && type !== kind && !(type === Kind.Double && kind === Kind.Long) &&
        !(type === Kind.Currency && (kind === Kind.Long || kind === Kind.Double)))
      s.fail('Unsupported', 'Optional default type', t)
  }
  // Validate actuals while the caller's declarations are in scope. The
  // callee might not have been bound yet, so read its declared type directly.
  // Only ByVal expressions belong on the value stack. Keep the full argument
  // list linked in the AST so enter() can resolve the original variable slots.
  private bindArguments(proc: number, count: number) {
    const s = this.s
    let param = s.b[proc], values = 0
    for (let i = 0; i < count; i++, param = s.next[param]) {
      // A Range parameter is always required, so this finds every one.
      if (s.word(s.b[param]) === 'range') s.fail('Unsupported', 'range argument', s.token[this.args[i]])
      if (s.flags[param] !== ParamMode.ByRef) {
        this.args[values++] = this.args[i]
        continue
      }
      const arg = this.args[i], t = s.token[arg]
      s.spend(t)
      const local = s.tag[arg] === Tag.Name && !s.flags[arg] ? this.local(t) : 0
      const decl = this.declarations[local]
      if (!local || this.collection[decl] || this.array[decl] || (s.tag[decl] !== Tag.Local && s.tag[decl] !== Tag.Parameter))
        s.fail('Unsupported', 'ByRef argument', t)
      if (this.locals[decl] !== scalar(s.word(s.b[param]))) s.fail('Unsupported', 'ByRef type', t)
      this.slot[arg] = local
    }
    return values
  }
  private enqueue(p: number) {
    if (this.reachable[p]) return
    this.reachable[p] = 1
    this.queue[this.end++] = p
  }
  bind(module: number, name: string) {
    const s = this.s
    let entry = 0
    // A formula chain may have several public roots sharing helpers.
    // Index signatures once and bind only newly reachable procedures.
    const start = this.end
    for (let p = s.first; p; p = s.next[s.jump[p]]) {
      const t = s.a[p]
      s.spend(t)
      if (!start && (this.resolve(t) !== p || this.reserved(s.word(t))))
        s.fail('Unsupported', 'ambiguous procedure', t)
      if (s.mod[t] === module && s.word(t) === name.toLowerCase() && !s.flags[p]) entry = p
      for (let a = s.b[p]; a; a = s.next[a]) {
        s.spend(s.token[a])
        if (p === entry && s.flags[a] === ParamMode.ByRef) s.fail('Unsupported', 'ByRef entry', s.token[a])
        if (!start) {
          if (s.flags[a] !== ParamMode.Optional) this.required[p]++
          this.params[p]++
        }
      }
      if (this.params[p] > this.args.length) s.fail('Limit', 'parameters', t)
    }
    if (!entry || !!s.c[entry] !== this.pure || (!this.pure && this.params[entry]))
      s.fail('Unsupported', 'entry point')
    // Unrelated button procedures may use the workbook even when the
    // selected function is pure. Validate every branch of every callee.
    this.enqueue(entry)
    for (let cursor = start; cursor < this.end; cursor++) {
      const p = this.queue[cursor]
      this.proc = p
      this.variables = 0
      this.elements = 0
      this.hasIndexedLocals = false
      this.hasInputs = false
      if (s.c[p]) this.declare(p)
      for (let a = s.b[p], position = 1; a; a = s.next[a], position++) {
        this.declare(a)
        if (s.word(s.b[a]) === 'range') this.input[a] = position
        if (s.c[a]) this.checkDefault(a)
      }
      let firstEach = 0, variant = false
      for (let i = s.next[p]; i !== s.jump[p]; i = s.next[i]) {
        s.spend(s.token[i])
        if (s.tag[i] === Tag.Local) {
          this.declare(i)
          if (!s.c[i] && this.locals[i] === Kind.Variant) variant = true
        }
        if (s.tag[i] === Tag.Each && !firstEach) firstEach = i
      }
      if (variant && !this.pure) this.identifyMatrices(p)
      // Reserve cursors for the entire procedure, even before the loop or
      // in a handler. A cursor must never fall back to a saved local target.
      for (let i = firstEach; i && i !== s.jump[p]; i = s.next[i]) {
        s.spend(s.token[i])
        if (s.tag[i] !== Tag.Each) continue
        const slot = this.slot[i] = this.local(s.token[s.a[i]])
        if (this.rangeLocal(slot)) s.flags[this.declarations[slot]] = 1
      }
      for (let i = s.next[p]; i !== s.jump[p]; i = s.next[i]) this.statement(i)
    }
    return entry
  }
  // A plain local Variant may hold a rectangle. Require both a Value
  // assignment and array use in this procedure. Ordinary single-cell
  // reads remain scalar. Bind all branches under the same classification,
  // so a scalar assignment, ByRef alias or other escape still fails.
  private identifyMatrices(p: number) {
    const s = this.s, uses = this.matrixUses
    const load = 1, indexed = 2
    uses.fill(0, 0, this.variables + 1)
    // Expressions and statements are allocated between Procedure and End.
    for (let i = p + 1; i < s.jump[p]; i++) {
      s.spend(s.token[i])
      if (s.tag[i] === Tag.Assign && s.tag[s.b[i]] === Tag.Member) {
        const member = s.word(s.token[s.b[i]])
        if (member === 'value' || member === 'value2') uses[this.bare(s.a[i])] |= load
      } else if (s.tag[i] === Tag.Each) uses[this.bare(s.b[i])] |= indexed
      else if (s.tag[i] === Tag.Call && s.tag[s.a[i]] === Tag.Name) {
        const name = s.word(s.token[s.a[i]])
        const operand = name === 'lbound' || name === 'ubound' ? s.b[i] : s.a[i]
        uses[this.bare(operand)] |= indexed
      }
    }
    for (let slot = 1; slot <= this.variables; slot++) {
      const decl = this.declarations[slot]
      if (uses[slot] !== (load | indexed) || s.tag[decl] !== Tag.Local || s.c[decl] ||
          this.locals[decl] !== Kind.Variant) continue
      this.array[decl] = decl
      this.hasIndexedLocals = true
    }
  }
  private caseLiteral(start: number, test: number, id: number) {
    const s = this.s, literal = s.tag[id] === Tag.Unary ? s.a[id] : id
    const tag = s.tag[literal], t = s.token[literal]
    // Intersect permitted selector kinds across *all* clauses. A Long
    // matches both Currency and Double, which cannot match each other.
    const kind = this.literalKind(tag, t)
    let permitted = 1 << kind
    if (kind === Kind.Long) permitted |= (1 << Kind.Currency) | (1 << Kind.Double)
    if (kind === Kind.Currency || kind === Kind.Double) permitted |= 1 << Kind.Long
    if (s.flags[start]) permitted &= s.flags[start]
    if (!permitted) s.fail('Unsupported', 'mixed Case literals', t)
    s.flags[start] = permitted
    if (tag === Tag.Number && Number(s.raw(t)) > Number.MAX_SAFE_INTEGER) s.fail('Unsupported', 'numeric precision', t)
    this.expression(test, id)
  }
  private statement(i: number) {
    const s = this.s, tag = s.tag[i], t = s.token[i]
    this.last = 0
    if (tag === Tag.Set) {
      const slot = this.local(s.a[i]), decl = this.collection[this.declarations[slot]]
      if (decl && !s.b[i]) {
        if (this.traversals[slot]) s.fail('Unsupported', 'collection in use', s.a[i])
        this.collection[i] = decl
      } else {
        if (s.flags[i]) s.fail('Unsupported', 'collection target', s.a[i])
        if (!this.rangeLocal(slot)) s.fail('Unsupported', 'range target', s.a[i])
        this.slot[i] = slot
        if (s.b[i]) this.expression(i, s.b[i])
      }
    } else if (tag === Tag.ReDim || tag === Tag.Erase) {
      const slot = this.local(s.a[i]), decl = this.array[this.declarations[slot]]
      if (!decl || !s.c[decl] || (tag === Tag.ReDim && s.tag[s.c[decl]] !== Tag.Dynamic))
        s.fail('Unsupported', tag === Tag.ReDim ? 'ReDim target' : 'Erase target', s.a[i])
      if (this.traversals[slot]) s.fail('Unsupported', 'array in use', s.a[i])
      this.array[i] = decl
      // The statement runs only after all bounds have evaluated, so a
      // bound can read the old allocation or suspend for a helper call.
      for (let d = s.b[i]; d; d = s.next[d]) {
        this.expression(i, s.a[d])
        this.expression(i, s.b[d])
      }
    } else if (tag === Tag.Each) {
      const variable = this.slot[i], decl = this.declarations[variable]
      if (s.tag[decl] !== Tag.Local || this.array[decl] || this.collection[decl] || this.iterators[variable])
        s.fail('Unsupported', 'For Each variable', t)
      const source = s.b[i]
      if (this.locals[decl] === Kind.Variant) {
        const slot = s.tag[source] === Tag.Name && !s.flags[source] ? this.local(s.token[source]) : 0
        const sourceDecl = this.declarations[slot]
        if (this.collection[sourceDecl]) this.collection[i] = sourceDecl
        else if (this.array[sourceDecl]) this.array[i] = sourceDecl
        else s.fail('Unsupported', 'For Each source', t)
        this.traversals[slot]++
      } else if (!this.locals[decl]) {
        this.input[i] = this.snapshot(source)
        if (!this.input[i]) this.expression(i, source)
      } else s.fail('Unsupported', 'For Each variable', t)
      this.iterators[variable] = i
    } else if (tag === Tag.Next) {
      const start = s.a[i], source = this.array[start] || this.collection[start]
      this.iterators[this.slot[start]] = 0
      if (source) this.traversals[this.slot[source]]--
    } else if (tag === Tag.With) {
      this.expression(i, s.a[i])
    } else if (tag === Tag.Assign) {
      const lhs = s.a[i], rhs = s.b[i]
      // Split has no scalar representation. Evaluate just its arguments
      // before replacing the destination, which they may themselves read.
      if (s.tag[rhs] === Tag.Call && s.tag[s.a[rhs]] === Tag.Name && s.word(s.token[s.a[rhs]]) === 'split') {
        const slot = this.bare(lhs), decl = this.array[this.declarations[slot]]
        if (!decl || this.locals[decl] !== Kind.String || s.tag[s.c[decl]] !== Tag.Dynamic)
          s.fail('Unsupported', 'Split target', t)
        if (this.traversals[slot]) s.fail('Unsupported', 'array in use', t)
        for (let a = s.b[rhs]; a; a = s.next[a]) {
          s.spend(s.token[a])
          this.count[rhs]++
        }
        if (!signature('split', this.count[rhs])) s.fail('Unsupported', 'built-in signature', s.token[s.a[rhs]])
        for (let a = s.b[rhs]; a; a = s.next[a]) this.expression(i, a)
        this.array[i] = decl
        s.flags[i] = Transfer.Split
        return
      }
      if (s.tag[lhs] === Tag.Member) {
        const source = this.matrix(rhs)
        if (source) {
          // The array is named, never evaluated. Only the range is bound.
          this.expression(i, lhs, true)
          if (!this.member[lhs]) s.fail('Unsupported', 'array value', s.token[rhs])
          this.array[i] = source
          s.flags[i] = Transfer.Store
          return
        }
      }
      // A function on the right may update an index through ByRef. Finish
      // computing the value before resolving the indexed destination.
      this.expression(i, rhs)
      if (s.tag[lhs] === Tag.Name) {
        const target = this.matrix(lhs), op = this.transfer(rhs)
        if (target && op && (!s.c[target] || s.tag[s.c[target]] === Tag.Dynamic)) {
          if (this.traversals[this.slot[target]]) s.fail('Unsupported', 'array in use', t)
          this.member[rhs] = op
          this.array[i] = target
          s.flags[i] = Transfer.Load
          return
        }
        this.slot[i] = this.local(s.token[lhs])
        if (!this.slot[i] || this.array[this.declarations[this.slot[i]]]) s.fail('Unsupported', 'assignment', t)
        if (this.collection[this.declarations[this.slot[i]]]) s.fail('Unsupported', 'collection assignment', t)
        this.locals[i] = this.locals[this.declarations[this.slot[i]]]
        if (!this.locals[i]) s.fail('Unsupported', 'range value', t)
      } else {
        this.expression(i, lhs, true)
        if (this.array[lhs]) this.locals[i] = this.locals[this.array[lhs]]
        const op = this.member[lhs] ? this.transfer(rhs) : 0
        if (op) {
          this.member[rhs] = op
          s.flags[i] = Transfer.Copy
        }
      }
    } else if (tag === Tag.For) {
      const init = s.a[i]
      this.slot[i] = this.local(s.token[s.a[init]])
      if (!this.slot[i] || this.array[this.declarations[this.slot[i]]] || this.iterators[this.slot[i]])
        s.fail('Unsupported', 'counter', t)
      this.iterators[this.slot[i]] = i
      this.locals[i] = this.locals[this.declarations[this.slot[i]]]
      if (this.locals[i] !== Kind.Long && this.locals[i] !== Kind.Integer) s.fail('Unsupported', 'For counter type', t)
      this.expression(i, s.b[init])
      this.expression(i, s.b[i])
      if (s.c[i]) this.expression(i, s.c[i])
    } else if (tag === Tag.Select) {
      this.expression(i, s.a[i])
    } else if (tag === Tag.Case) {
      for (let test = s.a[i]; test; test = s.next[test]) {
        s.spend(s.token[test])
        this.last = 0
        this.caseLiteral(s.b[i], test, s.a[test])
        if (s.b[test]) this.caseLiteral(s.b[i], test, s.b[test])
      }
    } else if (tag === Tag.If || tag === Tag.ElseIf || tag === Tag.While || tag === Tag.Invoke) {
      this.expression(i, s.a[i])
    }
  }
  private transfer(node: number) {
    return this.member[node] ? this.adapter?.transfer(this.member[node]) ?? 0 : 0
  }
  // The declaration of a bare local Variant array that can hold two
  // dimensions. The rank of a dynamic array is known only at run time.
  private matrix(node: number) {
    const s = this.s
    if (!this.hasIndexedLocals || s.tag[node] !== Tag.Name || s.flags[node]) return 0
    const decl = this.array[this.declarations[this.local(s.token[node])]], shape = s.c[decl]
    return decl && this.locals[decl] === Kind.Variant && (!shape || s.tag[shape] === Tag.Dynamic || s.next[shape]) ? decl : 0
  }
  private rangeLocal(slot: number) {
    const s = this.s, decl = this.declarations[slot]
    return !this.pure && s.tag[decl] === Tag.Local && !s.flags[decl] && s.word(s.b[decl]) === 'range'
  }
  private reference(node: number) {
    const s = this.s
    if (s.tag[node] === Tag.WithRef) return s.a[node]
    if (s.tag[node] !== Tag.Name || s.flags[node]) return 0
    const slot = this.local(s.token[node])
    if (this.rangeLocal(slot)) return -slot
    return slot && !this.locals[this.declarations[slot]] ? this.iterators[slot] : 0
  }
  // The bare variable a node names, or zero.
  private bare(node: number) {
    return this.s.tag[node] === Tag.Name && !this.s.flags[node] ? this.local(this.s.token[node]) : 0
  }
  private snapshot(node: number) {
    return this.hasInputs ? this.input[this.declarations[this.bare(node)]] : 0
  }
  // Bind one complete read of a Range parameter or of its For Each cell.
  // Anything else stays unbound, so a Range is never a value or a target.
  private read(id: number, argument: (id: number) => void) {
    const s = this.s, name = s.word(s.token[id]), base = s.a[id]
    const value = name === 'value' || name === 'value2'
    const bound = (input: number, op: InputOp) => {
      this.input[id] = input
      s.flags[id] = op
      return true
    }
    const slot = this.bare(base)
    if (slot) {
      const input = this.input[this.declarations[slot]], each = this.input[this.iterators[slot]]
      if (input && value) return bound(input, InputOp.Single)
      if (input && name === 'count') return bound(input, InputOp.Count)
      if (!each || !value) return false
      this.slot[id] = slot
      return bound(each, InputOp.Current)
    }
    if (s.tag[base] === Tag.Member && name === 'count') {
      const input = this.snapshot(s.a[base]), axis = s.word(s.token[base])
      if (input && axis === 'rows') return bound(input, InputOp.Rows)
      if (input && axis === 'columns') return bound(input, InputOp.Columns)
    } else if (s.tag[base] === Tag.Call && value) {
      const target = s.a[base], row = s.b[base], col = s.next[row]
      if (s.tag[target] !== Tag.Member || s.word(s.token[target]) !== 'cells' || !row || !col || s.next[col]) return false
      const input = this.snapshot(s.a[target])
      if (!input) return false
      argument(row)
      argument(col)
      return bound(input, InputOp.Cell)
    }
    return false
  }
  private errOp(id: number, write: boolean, invoke: boolean): ErrOp | 0 {
    const s = this.s
    const member = invoke && s.tag[id] === Tag.Call && !s.b[id] ? s.a[id] : id, base = s.a[member]
    if (s.tag[member] !== Tag.Member || s.tag[base] !== Tag.Name || s.flags[base] || s.word(s.token[base]) !== 'err') return 0
    const name = s.word(s.token[member])
    if (invoke && name === 'clear') return ErrOp.Clear
    if (!invoke && !write && name === 'number') return ErrOp.Number
    if (!invoke && !write && name === 'description') return ErrOp.Description
    return s.fail('Unsupported', 'Err member', s.token[member])
  }
  isInteger(id: number) {
    return this.locals[id] === Kind.Integer
  }
  // Expression nodes record only a declared type of Integer. A Variant is not
  // one, whatever it holds, so its arithmetic can widen. Operands precede
  // their operator in postorder.
  private markInteger(id: number) {
    const s = this.s, tag = s.tag[id], t = s.token[id]
    let integer = false
    if (tag === Tag.Number) {
      // An unsuffixed literal up to 32767 is an Integer. A larger one is a
      // Long, which makes every enclosing operation a Long.
      const raw = s.raw(t)
      integer = numberKind(raw) === Kind.Long && Number(raw) <= 32767
    } else if (tag === Tag.Unary || tag === Tag.Binary) {
      integer = ['+', '-', '*'].includes(s.word(t)) && this.isInteger(s.a[id]) &&
        (tag === Tag.Unary || this.isInteger(s.b[id]))
    } else if (this.callee[id]) integer = scalar(s.word(s.c[this.callee[id]])) === Kind.Integer
    else if (this.array[id]) integer = s.flags[id] === ArrayOp.Read && this.isInteger(this.array[id])
    else if (tag === Tag.Name) integer = this.isInteger(this.declarations[this.slot[id]])
    else if (tag === Tag.Call && s.tag[s.a[id]] === Tag.Name) {
      const name = s.word(s.token[s.a[id]])
      integer = name === 'cint' || ((name === 'abs' || name === 'int' || name === 'fix') && this.isInteger(s.b[id]))
    }
    if (integer) this.locals[id] = Kind.Integer
  }
  private expression(stmt: number, root: number, write = false) {
    const { s, todo, args } = this
    let pending = 1
    todo[0] = root
    while (pending) {
      const id = todo[--pending]
      s.spend(s.token[Math.abs(id)])
      if (id < 0) {
        if (this.last) this.after[this.last] = -id
        else this.begin[stmt] = -id
        this.last = -id
        this.markInteger(-id)
        continue
      }
      const tag = s.tag[id], t = s.token[id], invoke = id === root && s.tag[stmt] === Tag.Invoke
      if (tag === Tag.Currency) currencyLiteral(s, t)
      let count = 0
      const argument = (a: number) => {
        if (count >= args.length) s.fail('Limit', 'arguments', t)
        args[count++] = a
      }
      const capture = id === root && (s.tag[stmt] === Tag.With || s.tag[stmt] === Tag.Each || s.tag[stmt] === Tag.Set)
      if (tag === Tag.IsNothing) {
        const slot = this.local(s.a[id])
        if (!this.rangeLocal(slot)) s.fail('Unsupported', 'range test', s.a[id])
        this.slot[id] = slot
      } else if (capture) {
        // Only the adapter can bind a receiver. Its scalar arguments
        // still go through ordinary validation, including helper calls.
        const target = s.tag[stmt] === Tag.Set ? -this.slot[stmt] : stmt
        const op = this.pure ? 0 : this.adapter?.bind(id, false, false, argument, target, node => this.reference(node)) ?? 0
        if (op <= 0) s.fail('Unsupported', target < 0 ? 'range source' : s.tag[stmt] === Tag.With ? 'With receiver' : 'For Each source', t)
        this.member[id] = op
      } else if ((this.err[id] = this.errOp(id, write && id === root, invoke))) {
        s.spend(t)
      } else if (tag === Tag.Binary || tag === Tag.Unary) {
        argument(s.a[id])
        if (tag === Tag.Binary) argument(s.b[id])
      } else if (this.hasInputs && tag === Tag.Member && !invoke && !(write && id === root) && this.read(id, argument)) {
        s.spend(t)
      } else if (tag === Tag.Call || tag === Tag.Member || tag === Tag.Name || tag === Tag.WithRef) {
        const target = tag === Tag.Call ? s.a[id] : id
        const nt = s.token[target], name = s.word(nt)
        const simple = s.tag[target] === Tag.Name
        const local = simple && (tag === Tag.Name || this.hasIndexedLocals) ? this.local(nt) : 0
        const array = local && this.array[this.declarations[local]]
        const proc = simple && this.resolve(nt)
        const store = write && id === root
        // A bare name followed by an index is the default Item member.
        // No adapter dispatch, aliases or arbitrary property chains.
        const receiver = simple ? target : s.tag[target] === Tag.Member ? s.a[target] : 0
        const owner = simple ? local : this.hasIndexedLocals && s.tag[receiver] === Tag.Name ? this.local(s.token[receiver]) : 0
        const collection = owner && this.collection[this.declarations[owner]]
        if (store && tag === Tag.Call && !array) s.fail('Unsupported', 'indexed assignment', nt)
        if (collection) {
          if (s.flags[receiver] || store || (simple && tag !== Tag.Call)) s.fail('Unsupported', 'collection value', nt)
          if (tag === Tag.Call) for (let a = s.b[id]; a; a = s.next[a]) argument(a)
          this.collection[id] = collection
          if (!invoke && !simple && name === 'count' && tag === Tag.Member) s.flags[id] = CollectionOp.Count
          else if (!invoke && (simple || name === 'item') && count === 1) s.flags[id] = CollectionOp.Item
          else if (invoke && !simple && ((name === 'add' && (count === 1 || count === 2)) || (name === 'remove' && count === 1))) {
            if (this.traversals[owner]) s.fail('Unsupported', 'collection in use', nt)
            s.flags[id] = name === 'add' ? CollectionOp.Add : CollectionOp.Remove
          } else s.fail('Unsupported', 'collection member', nt)
        } else if (array) {
          if (store && this.traversals[local]) s.fail('Unsupported', 'array in use', nt)
          if (invoke || tag !== Tag.Call) s.fail('Unsupported', 'array value', nt)
          for (let a = s.b[id]; a; a = s.next[a]) argument(a)
          const shape = s.c[array], dynamic = s.tag[shape] === Tag.Dynamic
          const rank = !shape || s.next[shape] ? 2 : 1
          if (dynamic ? count < 1 || count > 2 : count !== rank)
            s.fail('Unsupported', 'array rank', nt)
          this.array[id] = array
          s.flags[id] = store ? ArrayOp.Write : ArrayOp.Read
        } else if (local && tag === Tag.Name && !invoke) {
          if (this.locals[this.declarations[local]]) this.slot[id] = local
          else {
            // Only an adapter-designated rectangle operand can consume a
            // bare local. In particular it is never passed as a scalar.
            const op = this.rangeLocal(local) ? this.adapter?.bind(id, false, false, argument, 0, node => this.reference(node)) ?? 0 : 0
            if (op <= 0) s.fail('Unsupported', 'range value', nt)
            this.member[id] = op
          }
        } else if (proc || (simple && (builtins.has(name) || ['date', 'time', 'now', 'timer', 'msgbox'].includes(name)))) {
          if (tag === Tag.Call) for (let a = s.b[id]; a; a = s.next[a]) argument(a)
          if (proc) {
            if (s.flags[proc] && s.mod[s.a[proc]] !== s.mod[nt]) s.fail('Unsupported', 'private procedure', nt)
            if (count < this.required[proc] || count > this.params[proc] || invoke === !!s.c[proc] || (this.pure && !s.c[proc]))
              s.fail('Unsupported', 'call signature', nt)
            count = this.bindArguments(proc, count)
            this.enqueue(proc)
            this.callee[id] = proc
          } else if (name === 'split') s.fail('Unsupported', 'Split target', nt)
          else if (name === 'join') {
            if (invoke || !signature(name, count)) s.fail('Unsupported', 'built-in signature', nt)
            const decl = this.array[this.declarations[this.bare(args[0])]]
            if (!decl || this.locals[decl] !== Kind.String || s.next[s.c[decl]])
              s.fail('Unsupported', 'Join source', nt)
            this.array[id] = decl
            s.flags[id] = ArrayOp.Join
            // Only the separator is a scalar operand.
            if (--count) args[0] = args[1]
          } else if (name === 'lbound' || name === 'ubound') {
            const arg = s.b[id]
            const slot = s.tag[arg] === Tag.Name && !s.flags[arg] ? this.local(s.token[arg]) : 0
            const decl = slot && this.array[this.declarations[slot]]
            if (invoke || !decl || count > 2) s.fail('Unsupported', 'array bound', nt)
            this.array[id] = decl
            s.flags[id] = name === 'lbound' ? ArrayOp.Lower : ArrayOp.Upper
            // The first argument names storage. Only evaluate the dimension.
            count--
            if (count) args[0] = args[1]
          } else if (name === 'ismissing') {
            // Inspect the argument slot directly. Never load or pass a Missing value.
            const arg = s.b[id]
            const direct = count === 1 && s.tag[arg] === Tag.Name && s.token[arg] === t + 1
            const slot = direct ? this.local(s.token[arg]) : 0
            const param = this.declarations[slot]
            if (invoke || !slot || s.tag[param] !== Tag.Parameter || s.flags[param] !== ParamMode.Optional || this.locals[param] !== Kind.Variant)
              s.fail('Unsupported', 'IsMissing parameter', nt)
            s.flags[id] = slot
            count = 0
          } else if (name === 'msgbox') {
            if (!invoke || this.pure || s.c[this.proc] || count !== 1) s.fail('Forbidden', 'MsgBox context', nt)
          } else if (invoke || !signature(name, count))
            s.fail('Unsupported', 'built-in signature', nt)
        } else {
          if (!this.adapter || this.pure) s.fail('Unsupported', 'unbound member', nt)
          const op = this.adapter!.bind(id, store, invoke, argument, 0, node => this.reference(node))
          if (op <= 0) s.fail('Unsupported', 'member', nt)
          this.member[id] = op
        }
      }
      this.count[id] = count
      if (pending + count + 1 > todo.length) s.fail('Limit', 'expression stack', t)
      todo[pending++] = -id
      for (let j = count - 1; j >= 0; j--) todo[pending++] = args[j]
    }
  }
}
