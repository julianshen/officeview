import { finalSum } from '../../core/worksheetMath'
import { aggregate, summarize, sumProduct } from './aggregate'
import { checkVectors, exactLookup, indexValue, xlookup } from './lookup'
import { interpret, type Effects } from './machine'
import { Program } from './program'
import { worksheetRound } from './rounding'
import { Kind, type Scalars } from './scalars'
import type { Syntax } from './syntax'
import { aggregateKinds, aggregateRange, aggregateValueRange, BATCH, TABLE_BATCH, rowLimits, CHAIN, chainLimits, ChainOp, DEPENDENT, fitsSummaryRange, isLookupText, MAX_PRODUCT_RANGES, MAX_SUBTOTAL_RANGES, MAX_SUMMARY_RANGES, summaryKinds, subtotalKind, parseCriterion, roundingKinds, validAggregateArity, type Wire } from './wire'

// Only dashboard operations can carry text. Allocate handles densely so
// even a key after 16,384 table operations stays below collections (52,000).
const TEXT_BASE = 35000

// Calculate only a host-approved formula closure. No addresses, workbook
// adapter, messages or mutable sheet data cross this entry point.
export function calculateChain(s: Syntax, values: Scalars, input: Wire, output: Wire,
  kind: typeof CHAIN | typeof DEPENDENT | typeof BATCH) {
  const scratch = new DataView(s.memory, s.words(2).byteOffset, 8)
  const header = input.uint()
  const table = header === TABLE_BATCH && kind === BATCH
  const count = table ? input.uint() : header
  if (!count || count > chainLimits.cells + (table ? rowLimits.cells : 0)) s.fail('Limit', 'chain cells')
  const ends = s.words(count), used = s.words(count), usesSubtotal = s.words(count)
  if (kind === BATCH) {
    const outputs = input.uint()
    if (outputs < 2 || outputs > count || outputs > chainLimits.cells) s.fail('Unsupported', 'batch outputs')
    let previous = -1
    for (let i = 0; i < outputs; i++) {
      s.spend(0)
      const index = input.uint()
      if (index <= previous || index >= count) s.fail('Unsupported', 'batch index')
      used[index] = 1
      previous = index
    }
  } else used[count - 1] = 1
  const dashboardCapacity = chainLimits.ops + (table ? rowLimits.subtotalRefs : 0)
  const capacity = dashboardCapacity + (table ? rowLimits.ops : 0)
  const code = s.words(capacity), arg = s.words(capacity), proc = s.words(capacity)
  // 0 for ordinary formulas, 1 for column definitions, 2 for repetitions.
  const columns = s.words(count)
  let rowCells = 0, rowOps = 0, rowRounds = 0, subtotalRefs = 0
  function numbers(length: number) {
    const words = s.words(length * 2 + 1)
    return new Float64Array(s.memory, words.byteOffset + words.byteOffset % 8, length)
  }
  const literals = numbers(capacity), stack = numbers(capacity), results = numbers(count)
  // Operand tags: zero for a number, a positive Range opcode index for a
  // packed rectangle, or -(index + 1) for lookup or comparison text.
  // Range inputs are contiguous in row-major order immediately before Range.
  const ranges = s.words(capacity), rows = s.words(capacity), cols = s.words(capacity)
  let base = 0, actual = 0
  function rangeAt(index: number) {
    if (!Number.isInteger(index) || index < 0 || index >= actual || ranges[base + index] <= 0)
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
  let textCount = 0
  let n = 0, calls = 0, udfCalls = 0, unclaimed = 0
  // Bind every call and check the complete postfix stream before evaluating.
  for (let cell = 0; cell < count; cell++) {
    s.spend(0)
    let length = input.uint(), replay = -1
    const row = table && length === 0
    if (row) {
      // A first instance carries a postfix definition. Later instances
      // only supply scalar values and backward references in its operand slots.
      if (used[cell]) s.fail('Unsupported', 'table output')
      if (++rowCells > rowLimits.cells) s.fail('Limit', 'table cells')
      const origin = input.uint()
      if (origin === cell) {
        columns[cell] = 1
        length = input.uint()
      } else {
        if (origin >= cell || columns[origin] !== 1) s.fail('Unsupported', 'table template')
        columns[cell] = 2
        replay = origin ? ends[origin - 1] : 0
        length = ends[origin] - replay
      }
      if (!length || length > rowLimits.ops - rowOps) s.fail('Limit', 'table operations')
      rowOps += length
    } else {
      if (cell - rowCells >= chainLimits.cells) s.fail('Limit', 'chain cells')
      if (!length || length > dashboardCapacity - (n - rowOps)) s.fail('Limit', 'chain operations')
    }
    ends[cell] = n + length
    let depth = 0, largeRanges = 0
    for (; n < ends[cell]; n++) {
      s.spend(0)
      const op = replay < 0 ? input.uint() : code[replay++]
      if (row && op !== ChainOp.Number && op !== ChainOp.Ref && op !== ChainOp.Rounding &&
          op !== ChainOp.Negate && op !== ChainOp.FinalAdd && op !== ChainOp.FinalSubtract &&
          op !== ChainOp.Add && op !== ChainOp.Subtract && op !== ChainOp.Multiply && op !== ChainOp.Divide)
        s.fail('Unsupported', 'table operator')
      if (op > ChainOp.SubtotalRanges) s.fail('Unsupported', 'chain operator')
      if ((op === ChainOp.FinalAdd || op === ChainOp.FinalSubtract) && n + 1 !== ends[cell])
        s.fail('Unsupported', 'final operator')
      code[n] = op
      if (op === ChainOp.Ignored) {
        unclaimed++
      } else if (op === ChainOp.LookupText) {
        const text = input.text(255)
        if (!isLookupText(text)) s.fail('Unsupported', 'lookup text')
        arg[n] = TEXT_BASE + textCount++
        values.string(arg[n], text, 0)
      } else if (op === ChainOp.Number) {
        const value = input.value()
        if (typeof value !== 'number') return s.fail('Unsupported', 'chain input')
        literals[n] = value
      } else if (op === ChainOp.Ref) {
        const ref = input.uint()
        if (ref >= cell) s.fail('Unsupported', 'chain reference')
        if (row && !columns[ref]) s.fail('Unsupported', 'table reference')
        used[ref] = 1
        if (usesSubtotal[ref]) usesSubtotal[cell] = 1
        arg[n] = ref
      } else if (op === ChainOp.Range) {
        const height = input.uint(), width = input.uint()
        if (!height || !width) s.fail('Unsupported', 'range dimensions')
        if (!fitsSummaryRange(height, width, table))
          s.fail('Limit', 'range elements')
        const area = height * width
        const large = area > chainLimits.rangeCells
        if (large) largeRanges++
        if (area > depth) s.fail('Unsupported', 'chain operands')
        // Only exact cell inputs may be packed, never arbitrary expressions
        // or other ranges. Do not permit packing across cell boundaries.
        for (let i = n - area; i < n; i++) {
          s.spend(0)
          if (large && (code[i] !== ChainOp.Ref || !columns[arg[i]])) s.fail('Limit', 'range elements')
          if (code[i] === ChainOp.LookupText) arg[n]++ // count text cells, never a numeric UDF range
          else if (code[i] === ChainOp.Ignored) proc[n]++
          else if (code[i] !== ChainOp.Number && code[i] !== ChainOp.Ref) s.fail('Unsupported', 'range input')
        }
        rows[n] = height
        cols[n] = width
        depth -= area
      } else if (op === ChainOp.Match || op === ChainOp.VLookup) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        if (depth < 2) s.fail('Unsupported', 'chain operands')
        depth -= 2
        const end = ranges[depth + 1]
        if (ranges[depth] > 0 || end <= 0) s.fail('Unsupported', 'lookup operands')
        const text = ranges[depth] < 0
        if (op === ChainOp.Match) {
          if (rows[end] !== 1 && cols[end] !== 1) s.fail('Unsupported', 'lookup vector')
        } else {
          const column = input.uint()
          if (!column || column > cols[end]) s.fail('Unsupported', 'lookup column')
          if (text && column === 1) s.fail('Unsupported', 'lookup column')
          arg[n] = column
        }
        // Validate the full key vector before running even an earlier UDF.
        // The rest of a VLOOKUP table must remain numeric.
        if (text || arg[end]) {
          const start = end - rows[end] * cols[end]
          for (let i = start; i < end; i++) {
            s.spend(0)
            const keyCell = op === ChainOp.Match || (i - start) % cols[end] === 0
            if ((code[i] === ChainOp.LookupText) !== (text && keyCell)) s.fail('Unsupported', 'lookup type')
          }
        }
      } else if (op === ChainOp.Rounding) {
        if (row) {
          if (++rowRounds > rowLimits.rounds) s.fail('Limit', 'table rounds')
        } else if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const mode = replay < 0 ? input.uint() : arg[replay - 1]
        if (row && roundingKinds[mode] !== 'round') s.fail('Unsupported', 'table rounding')
        if (mode >= roundingKinds.length) s.fail('Unsupported', 'rounding mode')
        if (depth < 2) s.fail('Unsupported', 'chain operands')
        depth -= 2
        if (ranges[depth] || ranges[depth + 1]) s.fail('Unsupported', 'rounding operands')
        arg[n] = mode
      } else if (op === ChainOp.Subtotal || op === ChainOp.SubtotalRanges) {
        if (kind === CHAIN) s.fail('Unsupported', 'subtotal mode')
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const fn = input.uint()
        if (!subtotalKind(fn)) s.fail('Unsupported', 'subtotal code')
        const argc = op === ChainOp.Subtotal ? 1 : input.uint()
        if (!argc || argc > MAX_SUBTOTAL_RANGES) s.fail('Unsupported', 'subtotal arguments')
        if (depth < argc) s.fail('Unsupported', 'chain operands')
        depth -= argc
        usesSubtotal[cell] = 1
        for (let a = 0; a < argc; a++) {
          const tag = ranges[depth + a]
          if (tag <= 0 || arg[tag] || rows[tag] !== rows[ranges[depth]] ||
              (op === ChainOp.Subtotal && cols[tag] !== 1)) s.fail('Unsupported', 'subtotal operands')
          if (rows[tag] * cols[tag] > chainLimits.rangeCells) largeRanges--
          // Even the last column of a later range must be free of
          // subtotal dependencies before evaluation can start.
          for (let i = tag - rows[tag] * cols[tag]; i < tag; i++) {
            s.spend(0)
            if (code[i] !== ChainOp.Ref) continue
            if (usesSubtotal[arg[i]]) s.fail('Unsupported', 'subtotal input')
            if (columns[arg[i]] && subtotalRefs < rowLimits.subtotalRefs) subtotalRefs++
          }
          unclaimed -= proc[tag]
        }
        // Both encodings now have a validated count and share evaluation.
        code[n] = ChainOp.Subtotal
        proc[n] = fn
        arg[n] = argc
      } else if (op === ChainOp.Summary) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const fn = input.uint(), argc = input.uint()
        if (fn >= summaryKinds.length || !argc || argc > MAX_SUMMARY_RANGES)
          s.fail('Unsupported', 'summary arguments')
        if (depth < argc) s.fail('Unsupported', 'chain operands')
        depth -= argc
        for (let i = 0; i < argc; i++) {
          s.spend(0)
          const tag = ranges[depth + i]
          if (tag <= 0 || arg[tag]) s.fail('Unsupported', 'summary operands')
          unclaimed -= proc[tag]
        }
        proc[n] = fn
        arg[n] = argc
      } else if (op === ChainOp.SumProduct) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const argc = input.uint()
        if (!argc || argc > MAX_PRODUCT_RANGES) s.fail('Unsupported', 'product arguments')
        if (depth < argc) s.fail('Unsupported', 'chain operands')
        depth -= argc
        const first = ranges[depth]
        for (let i = 0; i < argc; i++) {
          s.spend(0)
          const tag = ranges[depth + i]
          if (tag <= 0) s.fail('Unsupported', 'product operands')
          if (arg[tag]) s.fail('Unsupported', 'expected number')
          if (rows[tag] !== rows[first] || cols[tag] !== cols[first]) s.fail('Unsupported', 'product shape')
        }
        arg[n] = argc
      } else if (op === ChainOp.Index) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const argc = input.uint()
        if (argc !== 2 && argc !== 3) s.fail('Unsupported', 'index arguments')
        if (depth < argc) s.fail('Unsupported', 'chain operands')
        depth -= argc
        const end = ranges[depth]
        if (end <= 0 || ranges[depth + 1] || (argc === 3 && ranges[depth + 2]))
          s.fail('Unsupported', 'index operands')
        if (arg[end]) s.fail('Unsupported', 'lookup type')
        if (argc === 2 && cols[end] !== 1) s.fail('Unsupported', 'index column')
        arg[n] = argc
      } else if (op === ChainOp.XLookup) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const fallback = input.value()
        if (fallback !== null) {
          if (typeof fallback !== 'number' || Math.abs(fallback) > Number.MAX_SAFE_INTEGER)
            return s.fail('Unsupported', 'lookup fallback')
          arg[n] = 1
          literals[n] = fallback
        }
        if (depth < 3) s.fail('Unsupported', 'chain operands')
        depth -= 3
        const key = ranges[depth], keys = ranges[depth + 1], output = ranges[depth + 2]
        if (key > 0 || keys <= 0 || output <= 0) s.fail('Unsupported', 'lookup operands')
        checkVectors(s, 0, rows[keys], cols[keys], rows[output], cols[output])
        if (arg[output] || arg[keys] !== (key < 0 ? rows[keys] * cols[keys] : 0))
          s.fail('Unsupported', 'lookup type')
      } else if (op === ChainOp.Aggregate) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        const fn = input.uint(), argc = input.uint()
        if (fn >= aggregateKinds.length || !validAggregateArity(aggregateKinds[fn], argc))
          s.fail('Unsupported', 'aggregate arguments')
        if (depth < argc) s.fail('Unsupported', 'chain operands')
        const kind = aggregateKinds[fn]
        proc[n] = fn
        arg[n] = argc
        depth -= argc
        const first = ranges[depth]
        // Preflight all shapes and types before the first UDF. A packed
        // range records its text count. No mixed column can pass this check.
        for (let i = 0; i < argc; i++) {
          s.spend(0)
          const tag = ranges[depth + i]
          if (aggregateRange(kind, i)) {
            if (tag <= 0) s.fail('Unsupported', 'aggregate operands')
            if (rows[tag] !== rows[first] || cols[tag] !== cols[first]) s.fail('Unsupported', 'aggregate shape')
            if (arg[tag] && i === aggregateValueRange(kind, argc))
              s.fail('Unsupported', 'aggregate type')
          } else {
            if (tag > 0) s.fail('Unsupported', 'aggregate operands')
            const end = ranges[depth + i - 1]
            const test = tag < 0 ? parseCriterion(values.text(arg[-tag - 1], 0)) : { value: 0 }
            if (!test) return s.fail('Unsupported', 'aggregate criterion')
            if (arg[end] !== (typeof test.value === 'string' ? rows[end] * cols[end] : 0))
              s.fail('Unsupported', 'aggregate type')
          }
        }
      } else if (op === ChainOp.Call) {
        if (++calls > chainLimits.calls) s.fail('Limit', 'chain calls')
        if (kind !== CHAIN) s.fail('Unsupported', 'dependent function')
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
          const tag = ranges[depth + i]
          if (tag < 0 || (tag && arg[tag])) s.fail('Unsupported', 'lookup argument')
          if (!!tag !== (s.word(s.b[param]) === 'range')) s.fail('Unsupported', 'range argument')
        }
      } else {
        const operands = op === ChainOp.Negate ? 1 : 2
        if (depth < operands) s.fail('Unsupported', 'chain operands')
        for (let i = 0; i < operands; i++) if (ranges[--depth]) s.fail('Unsupported', 'range operand')
      }
      ranges[depth++] = op === ChainOp.Range ? n : op === ChainOp.LookupText ? -n - 1 : 0
    }
    // A pack is consumed once. Larger pairs must all have reached
    // SUBTOTAL, even when a later operation produces a scalar result.
    if (largeRanges) s.fail('Limit', 'range elements')
    // Only Summary and Subtotal can consume ignored cells. Each contiguous input
    // belongs to at most one pack and each pack is popped exactly once.
    // Ref addresses numeric formula results only, never the input stream.
    // The capacity check made space for candidate references. Only packed
    // table results actually consumed by SUBTOTAL receive the extra budget.
    if (n - rowOps - subtotalRefs > chainLimits.ops) s.fail('Limit', 'chain operations')
    if (unclaimed) s.fail('Unsupported', 'summary input')
    if (depth !== 1 || ranges[0]) s.fail('Unsupported', 'chain result')
    // At this point no later cell has marked this cell as a prerequisite.
    // Only requested outputs are already marked.
    if (table && used[cell] && !usesSubtotal[cell]) s.fail('Unsupported', 'table subtotal')
  }
  if (table && !rowCells) s.fail('Unsupported', 'table template')
  input.done()
  if (kind === CHAIN && !udfCalls) s.fail('Unsupported', 'chain function')
  // Every non-output must be referenced by a later formula. With only
  // backward references, following consumers always reaches an output.
  for (let i = 0; i < count; i++) if (!used[i]) s.fail('Unsupported', 'unused formula')
  const deny = (): never => s.fail('Unsupported', 'function effects')
  const effects: Effects = {
    message: deny, member: deny, clearRange: deny, isNothing: deny, advance: deny, assign: deny, load: deny, store: deny, copy: deny,
  }
  function element(end: number, offset: number) {
    const index = end - rows[end] * cols[end] + offset
    return code[index] === ChainOp.LookupText ? values.text(arg[index], 0) : literals[index]
  }
  function scalar(index: number) {
    const tag = ranges[index]
    return tag < 0 ? values.text(arg[-tag - 1], 0) : stack[index]
  }
  let pc = 0
  for (let cell = 0; cell < count; cell++) {
    let top = 0
    for (; pc < ends[cell]; pc++) {
      s.spend(0)
      const op = code[pc]
      if (op === ChainOp.LookupText) {
        ranges[top++] = -pc - 1
        continue
      }
      if (op === ChainOp.Range) {
        top -= rows[pc] * cols[pc]
        ranges[top++] = pc
        continue
      }
      if (op === ChainOp.Ref) literals[pc] = results[arg[pc]]
      if (op === ChainOp.Number || op === ChainOp.Ref || op === ChainOp.Ignored) stack[top++] = literals[pc]
      else if (op === ChainOp.Match || op === ChainOp.VLookup) {
        const end = ranges[--top], width = cols[end]
        stack[top - 1] = exactLookup(s, 0, scalar(top - 1), rows[end] * width, width, arg[pc], i => element(end, i))
      } else if (op === ChainOp.Rounding) {
        const digits = stack[--top]
        stack[top - 1] = worksheetRound(s, 0, roundingKinds[arg[pc]], stack[top - 1], digits)
      } else if (op === ChainOp.Summary || op === ChainOp.Subtotal) {
        const argc = arg[pc], first = top - argc
        stack[first] = summarize(s, 0, op === ChainOp.Subtotal ? subtotalKind(proc[pc])! : summaryKinds[proc[pc]], argc,
          i => rows[ranges[first + i]], i => cols[ranges[first + i]], (i, j) => {
            const end = ranges[first + i], index = end - rows[end] * cols[end] + j
            return code[index] === ChainOp.Ignored ? undefined : literals[index]
          }, table && op === ChainOp.Subtotal)
        top = first + 1
      } else if (op === ChainOp.SumProduct) {
        const argc = arg[pc], first = top - argc
        stack[first] = sumProduct(s, 0, argc,
          i => rows[ranges[first + i]], i => cols[ranges[first + i]],
          (i, j) => element(ranges[first + i], j))
        top = first + 1
      } else if (op === ChainOp.Index) {
        const first = top - arg[pc], end = ranges[first]
        stack[first] = indexValue(s, 0, rows[end], cols[end], stack[first + 1],
          arg[pc] === 3 ? stack[first + 2] : undefined, i => element(end, i))
        top = first + 1
      } else if (op === ChainOp.XLookup) {
        const first = top - 3, keys = ranges[first + 1], output = ranges[first + 2]
        stack[first] = xlookup(s, 0, scalar(first), rows[keys] * cols[keys],
          i => element(keys, i), i => element(output, i), arg[pc] ? literals[pc] : undefined)
        top = first + 1
      } else if (op === ChainOp.Aggregate) {
        const argc = arg[pc], first = top - argc
        stack[first] = aggregate(s, 0, aggregateKinds[proc[pc]], argc,
          i => rows[ranges[first + i]], i => cols[ranges[first + i]],
          i => scalar(first + i), (i, j) => element(ranges[first + i], j))
        top = first + 1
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
        switch (op) {
          case ChainOp.FinalAdd: stack[top - 1] = finalSum(left, right, scratch); break
          case ChainOp.FinalSubtract: stack[top - 1] = finalSum(left, -right, scratch); break
          case ChainOp.Add: stack[top - 1] = left + right; break
          case ChainOp.Subtract: stack[top - 1] = left - right; break
          case ChainOp.Multiply: stack[top - 1] = left * right; break
          case ChainOp.Divide:
            if (!right) s.fail('Runtime', 'division by zero')
            stack[top - 1] = left / right
            break
          default: s.fail('Unsupported', 'chain operator')
        }
      }
      ranges[top - 1] = 0
      if (!Number.isFinite(stack[top - 1])) s.fail('Runtime', 'chain overflow')
    }
    // Excel stores the raw binary64 result of a cell. References and output
    // both read it unrounded. The 15-digit value only decides refusals.
    const rounded = Number(stack[0].toPrecision(15))
    if (!Number.isFinite(rounded)) s.fail('Runtime', 'chain overflow')
    if (code[pc - 1] === ChainOp.Call && values.type[0] === Kind.Currency && rounded !== stack[0])
      s.fail('Unsupported', 'numeric precision')
    results[cell] = stack[0] === 0 ? 0 : stack[0]
  }
  output.write(0)
  output.write(count)
  for (let i = 0; i < count; i++) {
    s.spend(0)
    output.scalar(results[i])
  }
  output.finish()
}
