import { LocalCollections } from './collections'
import { dateSerial } from './dates'
import { currencyLiteral } from './currency'
import { ErrOp, ErrState, errorNumber, OnError, ResumeAt } from './errors'
import { LIMIT, ParamMode, Tag } from './syntax'
import { Kind, numberKind, Scalars } from './scalars'
import { LocalArrays } from './arrays'
import { InputOp } from './rangeInputs'
import { ArrayOp, CollectionOp, LOCALS, Program, STACK, STRIDE, Transfer } from './program'

export interface Effects {
  message(text: string, t: number): void
  member(id: number, op: number, slot: number, base: number): void
  clearRange(slot: number): void
  isNothing(slot: number): boolean
  advance(start: number, base: number, index: number): boolean
  assign(target: number, source: number, t: number): void
  // Rectangle transfers. A target or source names a slot whose bounds the
  // adapter recorded while the statement's operands were evaluated.
  load(target: number, op: number, t: number, allocate: (rows: number, cols: number) => number): void
  store(target: number, start: number, rows: number, cols: number, scratch: number, t: number): void
  copy(target: number, source: number, op: number, t: number): void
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
  // Error handling, per frame. Handling holds the interrupted statement while
  // a handler runs, and depths the number of loops that were open there.
  const err = new ErrState(s)
  const modes = s.words(LIMIT.frames), handlers = s.words(LIMIT.frames)
  const handling = s.words(LIMIT.frames), depths = s.words(LIMIT.frames), captured = s.words(LIMIT.frames)
  // An error is trappable only while an expression node is evaluated or one
  // variable is stored. Neither leaves a partial effect.
  let operation = 0, storing = false
  // Map each bound local to its storage slot. A forwarded reference points
  // straight to its owner, never to another mapping or to an expression slot.
  const locations = s.words(LIMIT.frames * LOCALS)
  const arrays = new LocalArrays(program, values)
  const collections = new LocalCollections(s, values)
  // Offset zero holds the number of live collection locals in this frame.
  const owned = s.words(LIMIT.frames * LOCALS)
  const collectionId = (decl: number) => frame * LOCALS + program.slot[decl]
  function local(offset: number, owner = frame) {
    return locations[owner * LOCALS + offset]
  }
  function initialize(id: number) {
    const offset = program.slot[id], slot = base + offset
    if (program.collection[id]) {
      const owner = frame * LOCALS
      const index = collectionId(id), count = ++owned[owner]
      if (count >= LOCALS) s.fail('Limit', 'collection locals', s.token[id])
      owned[owner + count] = index
      collections.reset(index, !!s.flags[id], s.token[id])
    } else if (program.array[id]) arrays.declare(frame, id)
    else {
      locations[frame * LOCALS + offset] = slot
      // Reused call frames, including ones unwound by an error, must
      // never lend their previous Range targets to a new invocation.
      if (!program.pure && !program.locals[id]) effects.clearRange(slot)
      values.put(slot, program.locals[id], 0, s.token[id])
    }
  }
  function enter(proc: number, args: number, valueCount: number, actual: number) {
    const t = s.token[proc]
    if (++frame >= LIMIT.frames) s.fail('Limit', 'call frames', t)
    arrays.enter(frame)
    procedures[frame] = proc
    destinations[frame] = args
    loops[frame] = modes[frame] = handling[frame] = 0
    // An error may have unwound this frame mid-expression.
    savedSp[frame] = resumes[frame] = 0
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
      if (program.input[a]) {
        // The chain keeps the snapshot. Its argument slot is never read.
        if (frame || valueCount <= 0) s.fail('Unsupported', 'range argument', t)
        values.put(slot, Kind.Missing, 0, t)
        args++
        valueCount--
        continue
      }
      if (valueCount > 0) {
        if (!frame && type === Kind.Date)
          values.put(slot, Kind.Date, values.worksheetDate(values.number(args++, t), t), t)
        else values.copy(slot, args++, t, type)
        valueCount--
      } else if (type === Kind.Long && program.minimumLong(root)) {
        values.put(slot, Kind.Long, -2147483648, t)
      } else if (root) {
        const id = s.tag[root] === Tag.Unary ? s.a[root] : root
        literal(id, slot)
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
  function leave(t: number) {
    const owner = frame * LOCALS
    while (owned[owner]) {
      const index = owner + owned[owner]--
      collections.reset(owned[index], false, t)
    }
    arrays.leave(frame--)
    base -= STRIDE
  }
  const resumable = (at: number) => s.tag[at] === Tag.Assign || s.tag[at] === Tag.Invoke ||
    (s.tag[at] === Tag.Set && !!s.b[at])
  // Whether a statement lies inside a With, or a For Each over the array or
  // collection decl (any For Each if zero). Statement IDs follow source order.
  function inside(at: number, decl: number) {
    for (let i = s.next[procedures[frame]]; i !== at; i = s.next[i]) {
      s.spend(s.token[at])
      if (s.jump[i] <= at) continue
      if (s.tag[i] === Tag.Each ? !decl || program.array[i] === decl || program.collection[i] === decl : !decl && s.tag[i] === Tag.With)
        return true
    }
    return false
  }
  // The binder refuses to change what an enclosing For Each traverses. A
  // handler runs outside that loop but can still return to it.
  function change(decl: number, t: number) {
    if (handling[frame] && inside(handling[frame], decl)) s.fail('Unsupported', 'change during For Each', t)
  }
  function openLoop(t: number) {
    if (loops[frame] >= LIMIT.depth) s.fail('Limit', 'loop depth', t)
    return base + LOCALS + 2 * loops[frame]++
  }
  // Find the nearest frame that can handle the error before unwinding any.
  // A frame whose own handler is running passes the error to its caller.
  function recover(error: unknown) {
    const zero = !!operation && s.tag[operation] === Tag.Binary && values.value[sp] === 0
    const number = operation || storing ? errorNumber(error, !!program.member[operation], zero) : 0
    if (!number) throw error
    let owner = frame, at = pc
    while (modes[owner] === OnError.Off || handling[owner]) {
      if (!owner) throw error
      at = returnPc[owner--]
    }
    const t = s.token[at]
    s.spend(t, 16)
    if (modes[owner] === OnError.Next && !resumable(at)) s.fail('Unsupported', 'Resume target', t)
    while (frame > owner) leave(t)
    savedSp[frame] = operation = 0
    storing = branch = false
    err.set(number)
    if (modes[frame] === OnError.Next) pc = s.next[at]
    else {
      handling[frame] = at
      depths[frame] = loops[frame]
      captured[frame] = 0
      pc = handlers[frame]
    }
  }
  function resume(t: number) {
    const at = handling[frame], mode = s.flags[pc]
    if (!at) s.fail('Runtime', 'Resume without error', t)
    if (mode !== ResumeAt.Label) {
      if (!resumable(at)) s.fail('Unsupported', 'Resume target', t)
      // Receivers are stored by block depth, so the handler's own replaced
      // the ones that the interrupted blocks need.
      if (captured[frame] && inside(at, 0)) s.fail('Unsupported', 'Resume into block', t)
    }
    err.set(0)
    handling[frame] = 0
    loops[frame] = mode === ResumeAt.Label ? 0 : depths[frame]
    return mode === ResumeAt.Label ? s.jump[pc] : mode === ResumeAt.Next ? s.next[at] : at
  }
  // Whole numbers are Long, as in reads through the workbook adapter.
  function snapshot(id: number, slot: number, t: number) {
    const { inputs } = program, index = program.input[id] - 1
    if (!inputs || frame) return s.fail('Unsupported', 'range argument', t)
    const rows = inputs.rows(index), cols = inputs.cols(index)
    let offset = 0
    switch (s.flags[id]) {
      case InputOp.Rows: return values.put(slot, Kind.Long, rows, t)
      case InputOp.Columns: return values.put(slot, Kind.Long, cols, t)
      case InputOp.Count: return values.put(slot, Kind.Long, rows * cols, t)
      case InputOp.Single:
        if (rows !== 1 || cols !== 1) s.fail('Unsupported', 'array read', t)
        break
      case InputOp.Cell: {
        if (values.type[slot] !== Kind.Long || values.type[slot + 1] !== Kind.Long) s.fail('Unsupported', 'range index', t)
        const row = values.value[slot], col = values.value[slot + 1]
        if (row < 1 || row > rows || col < 1 || col > cols) s.fail('Protection', 'range bounds', t)
        offset = (row - 1) * cols + col - 1
        break
      }
      case InputOp.Current:
        offset = values.number(local(program.slot[id]), t)
        break
      default: s.fail('Unsupported', 'range operation', t)
    }
    const n = inputs.value(index, offset)
    values.put(slot, (n | 0) === n ? Kind.Long : Kind.Double, n, t)
  }
  // The control variable has no readable value, so its slot holds the offset.
  function visit(start: number, index: number, t: number) {
    const { inputs } = program, input = program.input[start] - 1
    if (!inputs || frame) return s.fail('Unsupported', 'range argument', t)
    s.spend(t)
    if (index >= inputs.rows(input) * inputs.cols(input)) return false
    values.put(local(program.slot[start]), Kind.Long, index, t)
    return true
  }
  // A counter separate from the control variable survives body assignments.
  function each(start: number, loop: number, index: number, t: number) {
    if (program.collection[start]) {
      // The two loop slots hold the next and current nodes. The body may
      // replace its Variant, but cannot mutate this collection.
      const dest = local(program.slot[start]), owner = collectionId(program.collection[start])
      const node = index === 0 ? collections.first(owner, t) : values.value[loop]
      if (node) {
        values.put(loop, Kind.Long, collections.advance(owner, node, dest, t), t)
        values.put(loop + 1, Kind.Long, node, t)
        return s.next[start]
      }
      if (index !== 0) collections.advance(owner, values.value[loop + 1], dest, t)
      loops[frame]--
      return s.next[s.jump[start]]
    }
    const decl = program.array[start]
    const more = program.input[start] ? visit(start, index, t)
      : decl ? arrays.visit(frame, decl, index, local(program.slot[start]), t)
      : effects.advance(start, base, index)
    if (!more) {
      loops[frame]--
      return s.next[s.jump[start]]
    }
    values.put(loop, Kind.Long, index, t)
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

  function literal(id: number, slot: number) {
    const kind = s.tag[id], token = s.token[id]
    if (kind === Tag.Empty) values.put(slot, Kind.Empty, 0, token)
    else if (kind === Tag.Date) values.put(slot, Kind.Date, dateSerial(s, token, s.a[id], s.b[id], s.c[id]), token)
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
    const constrained = kind === Kind.Double || kind === Kind.Currency || kind === Kind.Date || (s.flags[start] & (1 << Kind.Date))
    if (constrained && !(s.flags[start] & (1 << kind)))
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
          literal(id, top++)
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

  function run() {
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
        operation = program.callee[id] ? 0 : id
        if (program.callee[id]) {
          resumes[frame] = expr
          savedSp[frame] = sp + 1
          const parent = pc
          enter(program.callee[id], sp, n, s.b[id])
          // Statement to resume is recorded separately from the stack pointer.
          returnPc[frame] = parent
          continue dispatch
        }
        if (program.err[id]) {
          if (program.err[id] === ErrOp.Description) values.string(sp, err.description(token), token)
          else if (program.err[id] === ErrOp.Number) values.put(sp, Kind.Long, err.number(token), token)
          else {
            err.set(0)
            values.put(sp, Kind.Empty, 0, token)
          }
        } else if (program.input[id]) snapshot(id, sp, token)
        else if (program.collection[id]) {
          const owner = collectionId(program.collection[id])
          if (s.flags[id] === CollectionOp.Add || s.flags[id] === CollectionOp.Remove) change(program.collection[id], token)
          switch (s.flags[id]) {
            case CollectionOp.Count: values.put(sp, Kind.Long, collections.count(owner, token), token); break
            case CollectionOp.Item: collections.item(owner, sp, sp, token); break
            case CollectionOp.Add: collections.add(owner, sp, n === 2 ? sp + 1 : -1, token); break
            case CollectionOp.Remove: collections.remove(owner, sp, token); break
            default: s.fail('Unsupported', 'collection operation', token)
          }
        } else if (program.array[id]) {
          if (s.flags[id] === ArrayOp.Write) change(program.array[id], token)
          target = arrays.operation(frame, id, sp, token)
        } else if (program.member[id]) effects.member(id, program.member[id], sp, base)
        else if (kind === Tag.IsNothing)
          values.put(sp, Kind.Boolean, Number(effects.isNothing(local(program.slot[id])) !== !!s.flags[id]), token)
        else if (program.slot[id]) values.copy(sp, local(program.slot[id]), token)
        else if (kind === Tag.Call && s.flags[id])
          values.put(sp, Kind.Boolean, Number(values.type[local(s.flags[id])] === Kind.Missing), token)
        else if (kind === Tag.Empty || kind === Tag.Date || kind === Tag.Currency || kind === Tag.Number || kind === Tag.Boolean || kind === Tag.Text || kind === Tag.Unary)
          literal(id, sp)
        else if (kind === Tag.Binary) values.binary(sp, token)
        else {
          const name = s.token[s.a[id]]
          if (s.word(name) === 'msgbox') effects.message(values.text(sp, name), name)
          else values.builtin(sp, name, n)
        }
        if (program.isInteger(id) && (values.value[sp] < -32768 || values.value[sp] > 32767)) s.fail('Runtime', 'overflow', token)
        sp++
      }
      operation = 0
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
          if (s.flags[pc] === Transfer.Split) {
            change(program.array[pc], t)
            arrays.split(frame, pc, first)
          } else if (s.flags[pc] === Transfer.Load) {
            change(program.array[pc], t)
            effects.load(first, program.member[s.b[pc]], t, (rows, cols) => arrays.allocate(frame, program.array[pc], rows, cols, t))
          } else if (s.flags[pc] === Transfer.Store)
            // No value was pushed, so the range is at first. The next slot is free.
            arrays.matrix(frame, program.array[pc], t, (start, rows, cols) => effects.store(first, start, rows, cols, first + 1, t))
          else if (s.flags[pc] === Transfer.Copy) effects.copy(first + 1, first, program.member[s.b[pc]], t)
          else if (program.slot[pc] || target) {
            storing = true
            values.copy(program.slot[pc] ? slot : target, first, t, program.locals[pc])
            storing = false
          } else effects.assign(first + 1, first, t)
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
        case Tag.With: // receiver captured by the bound expression
          captured[frame] = 1
          break
        case Tag.Set: {
          const decl = program.collection[pc]
          if (!decl) {
            // A nonempty RHS captured its validated target as its final op.
            if (!s.b[pc]) effects.clearRange(slot)
            break
          }
          change(decl, t)
          // As New recreates an empty collection at the next reference.
          collections.reset(collectionId(decl), !!(s.flags[pc] || s.flags[decl]), t)
          break
        }
        case Tag.ReDim: case Tag.Erase:
          change(program.array[pc], t)
          arrays.change(frame, pc, first)
          break
        case Tag.Each:
          captured[frame] = 1
          next = each(pc, openLoop(t), 0, t)
          break
        case Tag.For: {
          const loop = openLoop(t)
          if (values.type[slot] !== Kind.Long) s.fail('Unsupported', 'For counter type', t)
          for (let i = s.c[pc] ? 2 : 1; i >= 0; i--)
            if (values.type[first + i] !== Kind.Long) s.fail('Unsupported', 'implicit conversion', t)
          const kind = program.locals[pc]
          values.copy(slot, first, t, kind)
          values.copy(loop, first + 1, t, kind)
          if (s.c[pc]) values.copy(loop + 1, first + 2, t, kind)
          else values.put(loop + 1, Kind.Long, 1, t)
          next = testFor(pc, slot, loop, t)
          break
        }
        case Tag.Next: {
          const start = s.a[pc], counter = local(program.slot[start])
          const loop = base + LOCALS + 2 * (loops[frame] - 1)
          if (s.tag[start] === Tag.Each) {
            next = each(start, loop, program.collection[start] ? 1 : values.number(loop, t) + 1, t)
            break
          }
          values.put(counter, program.locals[start], values.number(counter, t) + values.number(loop + 1, t), t)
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
          next = frame ? returnPc[frame] : 0
          leave(t)
          if (!next) return
          err.returned()
          break
        }
        case Tag.OnError:
          modes[frame] = s.flags[pc]
          handlers[frame] = s.jump[pc]
          err.set(0)
          break
        case Tag.Resume:
          next = resume(t)
          break
        case Tag.EndWith: case Tag.Label:
        case Tag.Local: case Tag.Invoke: case Tag.Else: case Tag.EndIf: break
        default: s.fail('Unsupported', 'instruction', t)
      }
      pc = next
    }
    s.fail('Syntax', 'procedure end')
  }

  enter(entry, 0, argc, 0)
  while (true) {
    try { return run() } catch (error) { recover(error) }
  }
}
