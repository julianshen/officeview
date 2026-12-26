import { interpret, type Effects } from './machine'
import { Program } from './program'
import { Kind, type Scalars } from './scalars'
import type { Syntax } from './syntax'
import { chainLimits, ChainOp, type Wire } from './wire'

// Calculate only a host-approved formula closure. No addresses, workbook
// adapter, messages or mutable sheet data cross this entry point.
export function calculateChain(s: Syntax, values: Scalars, input: Wire, output: Wire) {
  const program = new Program(s, true)
  const count = input.uint()
  if (!count || count > chainLimits.cells) s.fail('Limit', 'chain cells')
  const ends = s.words(count), used = s.words(count)
  const code = s.words(chainLimits.ops), arg = s.words(chainLimits.ops), proc = s.words(chainLimits.ops)
  function numbers(length: number) {
    const words = s.words(length * 2 + 1)
    return new Float64Array(s.memory, words.byteOffset + words.byteOffset % 8, length)
  }
  const literals = numbers(chainLimits.ops), stack = numbers(chainLimits.ops), results = numbers(count)
  let n = 0, calls = 0
  // Bind every call and check the complete postfix stream before evaluating.
  for (let cell = 0; cell < count; cell++) {
    s.spend(0)
    const length = input.uint()
    if (!length || length > chainLimits.ops - n) s.fail('Limit', 'chain operations')
    ends[cell] = n + length
    let depth = 0
    for (; n < ends[cell]; n++) {
      s.spend(0)
      const op = input.uint()
      if (op > ChainOp.Negate) s.fail('Unsupported', 'chain operator')
      code[n] = op
      if (op === ChainOp.Number) {
        const value = input.value()
        if (typeof value !== 'number') return s.fail('Unsupported', 'chain input')
        literals[n] = value
      } else if (op === ChainOp.Ref) {
        const ref = input.uint()
        if (ref >= cell) s.fail('Unsupported', 'chain reference')
        used[ref] = 1
        arg[n] = ref
      } else if (op === ChainOp.Call) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const module = input.uint(), name = input.text(255), argc = input.uint()
        if (module >= s.modules || !/^[a-z][a-z0-9_]*$/i.test(name)) s.fail('Unsupported', 'chain entry')
        const entry = program.bind(module, name)
        if (argc > chainLimits.args || argc < program.required[entry] || argc > program.params[entry])
          s.fail('Unsupported', 'argument count')
        arg[n] = argc
        proc[n] = entry
        depth -= argc
      } else depth -= op === ChainOp.Negate ? 1 : 2
      if (depth < 0) s.fail('Unsupported', 'chain operands')
      depth++
    }
    if (depth !== 1) s.fail('Unsupported', 'chain result')
  }
  input.done()
  if (!calls) s.fail('Unsupported', 'chain function')
  // Backward-only references and no unused intermediates guarantee that
  // every formula belongs to the closure of the final output.
  for (let i = 0; i < count - 1; i++) if (!used[i]) s.fail('Unsupported', 'unused formula')
  const deny = (): never => s.fail('Unsupported', 'function effects')
  const effects: Effects = { message: deny, member: deny, advance: deny, assign: deny, load: deny, store: deny, copy: deny }
  let pc = 0
  for (let cell = 0; cell < count; cell++) {
    let top = 0
    for (; pc < ends[cell]; pc++) {
      s.spend(0)
      const op = code[pc]
      if (op === ChainOp.Number) stack[top++] = literals[pc]
      else if (op === ChainOp.Ref) stack[top++] = results[arg[pc]]
      else if (op === ChainOp.Call) {
        const argc = arg[pc]
        top -= argc
        for (let i = 0; i < argc; i++) {
          s.spend(0)
          const v = stack[top + i]
          values.put(i, (v | 0) === v ? Kind.Long : Kind.Double, v, 0)
        }
        s.withFrames(() => interpret(program, values, proc[pc], argc, effects))
        stack[top++] = values.worksheetNumber(0, s.token[proc[pc]])
      } else if (op === ChainOp.Negate) stack[top - 1] = -stack[top - 1]
      else {
        const right = stack[--top], left = stack[top - 1]
        if (op === ChainOp.Divide && !right) s.fail('Runtime', 'division by zero')
        stack[top - 1] = op === ChainOp.Add ? left + right : op === ChainOp.Subtract ? left - right :
          op === ChainOp.Multiply ? left * right : left / right
      }
      if (!Number.isFinite(stack[top - 1])) s.fail('Runtime', 'chain overflow')
    }
    // Match formula/workbook.ts: normalize at a formula cell boundary,
    // never between arithmetic operators or nested calls in the same cell.
    const rounded = Number(stack[0].toPrecision(15))
    if (!Number.isFinite(rounded)) s.fail('Runtime', 'chain overflow')
    if (code[pc - 1] === ChainOp.Call && values.type[0] === Kind.Currency && rounded !== stack[0])
      s.fail('Unsupported', 'numeric precision')
    results[cell] = rounded === 0 ? 0 : rounded
  }
  output.write(0)
  output.write(count)
  for (let i = 0; i < count; i++) {
    s.spend(0)
    output.scalar(results[i])
  }
  output.finish()
}
