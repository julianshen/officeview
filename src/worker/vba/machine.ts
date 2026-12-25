import { currencyLiteral } from './currency'
import { LIMIT, ParamMode, Tag } from './syntax'
import { Kind, numberKind, Scalars } from './scalars'
import { ArrayOp, LOCALS, Program, STACK, STRIDE } from './program'

export interface Effects {
  message(text: string, t: number): void
  member(id: number, op: number, slot: number, base: number): void
  advance(start: number, base: number, index: number): boolean
  assign(target: number, source: number, t: number): void
}

// Execution is private to the disposable worker. Each frame has independent
// locals, saved For limits/steps and a value stack. A return resumes the
// caller's expression at its next AST node, never a JS callback from VBA.
export function interpret(program: Program, values: Scalars, entry: number, argc: number, effects: Effects) {
  const { s } = program
  const savedSp = s.words(LIMIT.frames), resumes = s.words(LIMIT.frames)
  const destinations = s.words(LIMIT.frames), loops = s.words(LIMIT.frames)
  const procedures = s.words(LIMIT.frames), returnPc = s.words(LIMIT.frames)
  let frame = -1, base = 0, pc = 0, expr = 0, sp = 0, branch = false
  // Map each bound local to its storage slot. A forwarded reference points
  // straight to its owner, never to another mapping or to an expression slot.
  const locations = s.words(LIMIT.frames * LOCALS)
  // Arrays grow down from the end of the existing scalar arena. Restore
  // the cursor on return. Slots 57344..65535 are above the worksheet's
  // last sheet-name slot (35000 + 16384 + 255).
  const cursors = s.words(LIMIT.frames)
  let cursor = values.type.length
  function local(offset: number, owner = frame) {
    return locations[owner * LOCALS + offset]
  }
  function initialize(id: number) {
    const offset = program.slot[id], slot = base + offset
    const size = program.count[id], t = s.token[id]
    if (size) {
      if (cursor - size < values.type.length - 8192) s.fail('Limit', 'array storage', t)
      s.spend(t, size)
      cursor -= size
      locations[frame * LOCALS + offset] = cursor
      for (let i = 0; i < size; i++) values.put(cursor + i, program.locals[id], 0, t)
    } else {
      locations[frame * LOCALS + offset] = slot
      values.put(slot, program.locals[id], 0, t)
    }
  }
  function enter(proc: number, args: number, valueCount: number, actual: number) {
    const t = s.token[proc]
    if (++frame >= LIMIT.frames) s.fail('Limit', 'call frames', t)
    cursors[frame] = cursor
    procedures[frame] = proc
    destinations[frame] = args
    loops[frame] = 0
    base = (frame + 1) * STRIDE
    if (s.c[proc]) initialize(proc)
    for (let a = s.b[proc]; a; a = s.next[a], actual = s.next[actual]) {
      const offset = program.slot[a], type = program.locals[a], root = s.c[a]
      const index = frame * LOCALS + offset, slot = base + offset
      s.spend(s.token[a])
      if (s.flags[a] === ParamMode.ByRef) {
        const source = program.slot[actual]
        if (!frame || !actual || !source) s.fail('Unsupported', 'ByRef argument', t)
        const target = local(source, frame - 1)
        if (target < STRIDE || target >= base || !(target % STRIDE) || target % STRIDE >= LOCALS)
          s.fail('Unsupported', 'ByRef target', t)
        if (values.type[target] === Kind.Missing) s.fail('Unsupported', 'missing argument', s.token[actual])
        locations[index] = target
        continue
      }
      locations[index] = slot
      if (valueCount > 0) {
        values.copy(slot, args++, t, type)
        valueCount--
      } else if (type === Kind.Long && program.minimumLong(root)) {
        values.put(slot, Kind.Long, -2147483648, t)
      } else if (root) {
        const id = s.tag[root] === Tag.Unary ? s.a[root] : root
        literal(s.tag[id], slot, s.token[id])
        if (root !== id) values.unary(slot, s.token[root])
        values.copy(slot, slot, s.token[root], type)
      } else values.put(slot, Kind.Missing, 0, t)
    }
    for (let i = s.next[proc]; i !== s.jump[proc]; i = s.next[i]) {
      s.spend(t)
      if (s.tag[i] === Tag.Local) initialize(i)
    }
    pc = s.next[proc]
  }
  function subscript(slot: number, t: number, arg: number) {
    if (values.type[slot] === Kind.Double && program.minimumLong(arg)) return -2147483648
    if (values.type[slot] !== Kind.Long) s.fail('Unsupported', 'array index type', t)
    return values.value[slot]
  }
  function arrayOperation(id: number, decl: number, slot: number, t: number) {
    const op = s.flags[id], first = s.c[decl], second = s.next[first]
    if (op === ArrayOp.Lower || op === ArrayOp.Upper) {
      const rank = program.count[id] ? subscript(slot, t, s.next[s.b[id]]) : 1
      const d = rank === 1 ? first : rank === 2 ? second : 0
      if (!d) s.fail('Runtime', 'array dimension', t)
      values.put(slot, Kind.Long, op === ArrayOp.Lower ? s.a[d] : s.b[d], t)
      return 0
    }
    let offset = 0
    for (let d = first, i = slot, arg = s.b[id]; d; d = s.next[d], i++, arg = s.next[arg]) {
      s.spend(t)
      const n = subscript(i, t, arg)
      if (n < s.a[d] || n > s.b[d]) s.fail('Runtime', 'array subscript', t)
      offset = offset * (s.b[d] - s.a[d] + 1) + n - s.a[d]
    }
    const element = local(program.slot[decl]) + offset
    if (op === ArrayOp.Write) return element
    values.copy(slot, element, t)
    return 0
  }
  // Reuse the counted-loop slots. The iterator index never comes from
  // the control variable, which the loop body can change.
  function each(start: number, loop: number, index: number, t: number) {
    const decl = program.array[start]
    if (decl ? index >= program.count[decl] : !effects.advance(start, base, index)) {
      // MS-VBAL 5.4.2.4: normal completion leaves the last element
      // in the variable even if the body reassigned it. Exit For bypasses
      // this path. Both storage orders end at the same nonempty slot.
      if (decl) {
        s.spend(t)
        values.copy(local(program.slot[start]), local(program.slot[decl]) + program.count[decl] - 1, t)
      }
      loops[frame]--
      return s.next[s.jump[start]]
    }
    values.put(loop, Kind.Long, index, t)
    if (decl) {
      s.spend(t)
      const first = s.c[decl], second = s.next[first]
      let offset = index
      if (second) {
        // VBA advances the first subscript fastest. Indexed storage
        // keeps the second subscript contiguous.
        const rows = s.b[first] - s.a[first] + 1
        const cols = s.b[second] - s.a[second] + 1
        offset = (index % rows) * cols + Math.floor(index / rows)
      }
      values.copy(local(program.slot[start]), local(program.slot[decl]) + offset, t)
    }
    return s.next[start]
  }
  function testFor(start: number, slot: number, loop: number, t: number) {
    const v = values.number(slot, t), end = values.number(loop, t), step = values.number(loop + 1, t)
    if (step >= 0 ? v > end : v < end) {
      loops[frame]--
      return s.next[s.jump[start]]
    }
    return s.next[start]
  }

  function literal(kind: Tag, slot: number, token: number) {
    if (kind === Tag.Empty) values.put(slot, Kind.Empty, 0, token)
    else if (kind === Tag.Currency) values.amount(slot, currencyLiteral(s, token), token)
    else if (kind === Tag.Number) {
      const raw = s.raw(token), number = Number(raw)
      if (number > Number.MAX_SAFE_INTEGER) s.fail('Unsupported', 'numeric precision', token)
      values.put(slot, numberKind(raw), number, token)
    } else if (kind === Tag.Boolean) values.put(slot, Kind.Boolean, Number(s.word(token) === 'true'), token)
    else if (kind === Tag.Text) values.string(slot, s.raw(token).slice(1, -1).replace(/""/g, '"'), token)
    else if (kind === Tag.Unary) values.unary(slot, token)
    else s.fail('Unsupported', 'Case literal', token)
  }

  // Locals, For bounds, selectors and the expression stack occupy disjoint
  // regions of a frame. Lexical slots need no pop on Exit For/Do or return.
  function select(start: number, first: number) {
    const t = s.token[start], selector = base + LOCALS + 2 * LIMIT.depth + s.depth[start] - 1
    if (!s.depth[start] || selector >= first) s.fail('Limit', 'selector slots', t)
    if (values.type[first] === Kind.Empty) s.fail('Unsupported', 'empty selector', t)
    const kind = values.type[first]
    if ((kind === Kind.Double || kind === Kind.Currency) && !(s.flags[start] & (1 << kind)))
      s.fail('Unsupported', 'incompatible Case literals', t)
    values.copy(selector, first, t)
    const end = s.jump[start]
    for (let clause = s.next[start]; clause !== end; clause = s.jump[clause]) {
      s.spend(s.token[clause])
      if (!s.a[clause]) return s.next[clause]
      for (let test = s.a[clause]; test; test = s.next[test]) {
        const token = s.token[test]
        s.spend(token)
        let top = first
        // The binder links only scalar literals and their optional signs.
        for (let id = program.begin[test]; id; id = program.after[id]) {
          s.spend(s.token[id])
          top -= program.count[id]
          if (top < first || top > first + 1) s.fail('Limit', 'Case operands', token)
          literal(s.tag[id], top++, s.token[id])
        }
        // Ordinary comparisons are charged as expression nodes. These
        // implicit operators need their own charge, including both bounds.
        s.spend(token, s.b[test] ? 2 : 1)
        const match = s.b[test]
          ? values.compare(selector, first, '>=', token) && values.compare(selector, first + 1, '<=', token)
          : values.compare(selector, first, s.c[test] ? s.word(s.c[test]) : '=', token)
        if (match) return s.next[clause]
      }
    }
    return s.next[end]
  }

  enter(entry, 0, argc, 0)
  dispatch: while (pc) {
    const t = s.token[pc], tag = s.tag[pc]
    s.spend(t)
    // A resumed ElseIf is already evaluating its condition. The callee has
    // consumed the branch flag, but the caller still owns the saved stack.
    if ((tag === Tag.ElseIf || tag === Tag.Else) && !branch && !savedSp[frame]) {
      do { s.spend(t); pc = s.jump[pc] } while (s.tag[pc] !== Tag.EndIf)
      pc = s.next[pc]
      continue
    }
    branch = false
    const first = base + STACK
    sp = first
    expr = program.begin[pc]
    if (savedSp[frame]) {
      expr = resumes[frame]
      sp = savedSp[frame]
      savedSp[frame] = 0
    }
    // An indexed target is always the last operation before assignment.
    let target = 0
    while (expr) {
      const id = expr, token = s.token[id], kind = s.tag[id]
      s.spend(token)
      expr = program.after[id]
      const n = program.count[id]
      sp -= n
      if (sp < first || sp >= base + STRIDE) s.fail('Limit', 'value stack', token)
      if (program.callee[id]) {
        resumes[frame] = expr
        savedSp[frame] = sp + 1
        const parent = pc
        enter(program.callee[id], sp, n, s.b[id])
        // Statement to resume is recorded separately from the stack pointer.
        returnPc[frame] = parent
        continue dispatch
      }
      if (program.array[id]) target = arrayOperation(id, program.array[id], sp, token)
      else if (program.member[id]) effects.member(id, program.member[id], sp, base)
      else if (program.slot[id]) values.copy(sp, local(program.slot[id]), token)
      else if (kind === Tag.Call && s.flags[id])
        values.put(sp, Kind.Boolean, Number(values.type[local(s.flags[id])] === Kind.Missing), token)
      else if (kind === Tag.Empty || kind === Tag.Currency || kind === Tag.Number || kind === Tag.Boolean || kind === Tag.Text || kind === Tag.Unary)
        literal(kind, sp, token)
      else if (kind === Tag.Binary) values.binary(sp, token)
      else {
        const name = s.token[s.a[id]]
        if (s.word(name) === 'msgbox') effects.message(values.text(sp, name), name)
        else values.builtin(sp, name, n)
      }
      sp++
    }
    let next = s.next[pc]
    const slot = local(program.slot[pc])
    switch (tag) {
      case Tag.Select:
        next = select(pc, first)
        break
      case Tag.Case:
        // Fall-through from a matched body skips every remaining clause.
        next = s.next[s.jump[s.b[pc]]]
        break
      case Tag.EndSelect: break
      case Tag.Assign:
        if (program.slot[pc]) values.copy(slot, first, t, program.locals[pc])
        else if (target) values.copy(target, first, t, program.locals[pc])
        else effects.assign(first + 1, first, t)
        break
      case Tag.If: case Tag.ElseIf:
        if (!values.bool(first, t)) { next = s.jump[pc]; branch = true }
        break
      case Tag.While:
        if (!values.bool(first, t)) next = s.next[s.jump[pc]]
        break
      case Tag.Loop:
        next = s.a[pc]
        break
      case Tag.With: case Tag.EndWith: break // receiver captured by the bound expression
      case Tag.Each:
        next = each(pc, base + LOCALS + 2 * loops[frame]++, 0, t)
        break
      case Tag.For: {
        const loop = base + LOCALS + 2 * loops[frame]++
        if (values.type[slot] !== Kind.Long) s.fail('Unsupported', 'For counter type', t)
        values.copy(slot, first, t, Kind.Long)
        values.copy(loop, first + 1, t, Kind.Long)
        if (s.c[pc]) values.copy(loop + 1, first + 2, t, Kind.Long)
        else values.put(loop + 1, Kind.Long, 1, t)
        next = testFor(pc, slot, loop, t)
        break
      }
      case Tag.Next: {
        const start = s.a[pc], counter = local(program.slot[start])
        const loop = base + LOCALS + 2 * (loops[frame] - 1)
        if (s.tag[start] === Tag.Each) {
          next = each(start, loop, values.number(loop, t) + 1, t)
          break
        }
        values.put(counter, Kind.Long, values.number(counter, t) + values.number(loop + 1, t), t)
        next = testFor(start, counter, loop, t)
        break
      }
      case Tag.Exit: case Tag.End: {
        if (tag === Tag.Exit && s.tag[s.a[pc]] !== Tag.Procedure) {
          loops[frame] -= s.b[pc]
          next = s.next[s.jump[s.a[pc]]]
          break
        }
        const dest = destinations[frame]
        if (s.c[procedures[frame]]) values.copy(dest, base + 1, t)
        else values.put(dest, Kind.Empty, 0, t)
        if (!frame) return
        cursor = cursors[frame]
        next = returnPc[frame--]
        base -= STRIDE
        break
      }
      case Tag.Local: case Tag.Invoke: case Tag.Else: case Tag.EndIf: break
      default: s.fail('Unsupported', 'instruction', t)
    }
    pc = next
  }
  s.fail('Syntax', 'procedure end')
}
