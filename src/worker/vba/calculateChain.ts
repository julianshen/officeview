import { exactLookup } from './lookup'
import { interpret, type Effects } from './machine'
import { Program } from './program'
import { Kind, type Scalars } from './scalars'
import type { Syntax } from './syntax'
import { chainLimits, ChainOp, type Wire } from './wire'

// Calculate only a host-approved formula closure. No addresses, workbook
// adapter, messages or mutable sheet data cross this entry point.
export function calculateChain(s: Syntax, values: Scalars, input: Wire, output: Wire) {
  const count = input.uint()
  if (!count || count > chainLimits.cells) s.fail('Limit', 'chain cells')
  const ends = s.words(count), used = s.words(count)
  const code = s.words(chainLimits.ops), arg = s.words(chainLimits.ops), proc = s.words(chainLimits.ops)
  function numbers(length: number) {
    const words = s.words(length * 2 + 1)
    return new Float64Array(s.memory, words.byteOffset + words.byteOffset % 8, length)
  }
  const literals = numbers(chainLimits.ops), stack = numbers(chainLimits.ops), results = numbers(count)
  // A range operand points to its closing Range opcode. Its preceding
  // Number/Ref ops are the snapshot, in row-major order. Zero means scalar.
  const ranges = s.words(chainLimits.ops), rows = s.words(chainLimits.ops), cols = s.words(chainLimits.ops)
  let base = 0, actual = 0
  function rangeAt(index: number) {
    if (!Number.isInteger(index) || index < 0 || index >= actual || !ranges[base + index])
      s.fail('Unsupported', 'range argument')
    return ranges[base + index]
  }
  const program = new Program(s, true, undefined, {
    rows: index => rows[rangeAt(index)],
    cols: index => cols[rangeAt(index)],
    value(index, offset) {
      const end = rangeAt(index), size = rows[end] * cols[end]
      if (!Number.isInteger(offset) || offset < 0 || offset >= size) s.fail('Runtime', 'range index')
      return literals[end - size + offset]
    },
  })
  let n = 0, calls = 0, udfCalls = 0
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
      if (op > ChainOp.VLookup) s.fail('Unsupported', 'chain operator')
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
      } else if (op === ChainOp.Range) {
        const height = input.uint(), width = input.uint()
        if (!height || !width) s.fail('Unsupported', 'range dimensions')
        if (height > chainLimits.rangeCells || width > Math.floor(chainLimits.rangeCells / height))
          s.fail('Limit', 'range elements')
        const area = height * width
        if (area > depth) s.fail('Unsupported', 'chain operands')
        // Only exact cell inputs may be packed, never arbitrary expressions
        // or other ranges. Do not permit packing across cell boundaries.
        for (let i = n - area; i < n; i++) {
          s.spend(0)
          if (code[i] !== ChainOp.Number && code[i] !== ChainOp.Ref) s.fail('Unsupported', 'range input')
        }
        rows[n] = height
        cols[n] = width
        depth -= area
      } else if (op === ChainOp.Match || op === ChainOp.VLookup) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        if (depth < 2) s.fail('Unsupported', 'chain operands')
        depth -= 2
        const end = ranges[depth + 1]
        if (ranges[depth] || !end) s.fail('Unsupported', 'lookup operands')
        if (op === ChainOp.Match) {
          if (rows[end] !== 1 && cols[end] !== 1) s.fail('Unsupported', 'lookup vector')
        } else {
          const column = input.uint()
          if (!column || column > cols[end]) s.fail('Unsupported', 'lookup column')
          arg[n] = column
        }
      } else if (op === ChainOp.Call) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        udfCalls++
        const module = input.uint(), name = input.text(255), argc = input.uint()
        if (module >= s.modules || !/^[a-z][a-z0-9_]*$/i.test(name)) s.fail('Unsupported', 'chain entry')
        const entry = program.bind(module, name)
        if (argc > chainLimits.args || argc < program.required[entry] || argc > program.params[entry])
          s.fail('Unsupported', 'argument count')
        arg[n] = argc
        proc[n] = entry
        if (argc > depth) s.fail('Unsupported', 'chain operands')
        depth -= argc
        let param = s.b[entry]
        for (let i = 0; i < argc; i++, param = s.next[param]) {
          s.spend(0)
          if (!!ranges[depth + i] !== (s.word(s.b[param]) === 'range')) s.fail('Unsupported', 'range argument')
        }
      } else {
        const operands = op === ChainOp.Negate ? 1 : 2
        if (depth < operands) s.fail('Unsupported', 'chain operands')
        for (let i = 0; i < operands; i++) if (ranges[--depth]) s.fail('Unsupported', 'range operand')
      }
      ranges[depth++] = op === ChainOp.Range ? n : 0
    }
    if (depth !== 1 || ranges[0]) s.fail('Unsupported', 'chain result')
  }
  input.done()
  if (!udfCalls) s.fail('Unsupported', 'chain function')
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
      if (op === ChainOp.Range) {
        top -= rows[pc] * cols[pc]
        ranges[top++] = pc
        continue
      }
      if (op === ChainOp.Ref) literals[pc] = results[arg[pc]]
      if (op === ChainOp.Number || op === ChainOp.Ref) stack[top++] = literals[pc]
      else if (op === ChainOp.Match || op === ChainOp.VLookup) {
        // A packed range holds only numeric literals and resolved cell
        // references. MATCH scans a vector, VLOOKUP the first column.
        const end = ranges[--top], key = stack[top - 1]
        const width = cols[end], area = rows[end] * width
        stack[top - 1] = exactLookup(s, 0, key, area, width, arg[pc], i => literals[end - area + i])
      } else if (op === ChainOp.Call) {
        const argc = arg[pc]
        top -= argc
        base = top
        actual = argc
        for (let i = 0; i < argc; i++) {
          s.spend(0)
          if (ranges[top + i]) continue
          const v = stack[top + i]
          values.put(i, (v | 0) === v ? Kind.Long : Kind.Double, v, 0)
        }
        s.withFrames(() => interpret(program, values, proc[pc], argc, effects))
        actual = 0
        stack[top++] = values.worksheetNumber(0, s.token[proc[pc]])
      } else if (op === ChainOp.Negate) stack[top - 1] = -stack[top - 1]
      else {
        const right = stack[--top], left = stack[top - 1]
        if (op === ChainOp.Divide && !right) s.fail('Runtime', 'division by zero')
        stack[top - 1] = op === ChainOp.Add ? left + right : op === ChainOp.Subtract ? left - right :
          op === ChainOp.Multiply ? left * right : left / right
      }
      ranges[top - 1] = 0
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
