import { lex } from './lexer'
import { OnError, ResumeAt } from './errors'
import { LIMIT, ParamMode, Syntax, Tag, Token } from './syntax'

const scalar = new Set(['integer', 'long', 'double', 'string', 'boolean', 'currency', 'variant', 'date'])
const events = /^(?:auto_?(?:open|close|activate|deactivate|exec|exit|new)|(?:workbook|worksheet|document|presentation|application|userform)_.*)$/
const sortArgs = ['key1', 'order1', 'key2', 'order2', 'key3', 'order3', 'header']
const filterArgs = ['field', 'criteria1', 'operator', 'criteria2']
interface SheetArguments { fields: string[]; index: number; named: boolean }
const reserved = new Set(('as byref byval call case const dim do each else elseif empty end erase exit explicit false for function goto if in is let loop new next not nothing on option optional paramarray preserve private public redim resume select set static step sub then to true until while with and or').split(' '))
function precedence(op: string) {
  switch (op) {
    case 'or': return 1
    case 'and': return 2
    case 'not': return 3
    case '=': case '<>': case '<': case '<=': case '>': case '>=': return 4
    case '&': return 5
    case '+': case '-': return 6
    case '*': case '/': return 7
    default: return 0
  }
}

// One parser per run. The expression stack is a shunting yard with explicit
// group and argument markers. No source-controlled recursion or JS arrays.
export class Parser {
  private t = 0
  private proc = 0
  private level = 0
  private receiver = 0 // nearest open With
  private readonly block: Int32Array
  private readonly ops: Int32Array
  private readonly values: Int32Array
  private readonly arity: Int32Array
  private readonly priority: Int32Array
  private readonly heads: Int32Array
  private readonly tails: Int32Array
  constructor(readonly s = new Syntax()) {
    this.block = s.words(LIMIT.depth + 1)
    this.ops = s.words(LIMIT.depth + 1)
    this.values = s.words(LIMIT.depth + 2)
    this.arity = s.words(LIMIT.depth + 1)
    this.priority = s.words(LIMIT.depth + 1)
    this.heads = s.words(LIMIT.depth + 1)
    this.tails = s.words(LIMIT.depth + 1)
  }

  private word() { return this.s.word(this.t) }
  private eat(w: string) {
    if (this.word() !== w) return false
    this.t++
    return true
  }
  private need(w: string) {
    if (!this.eat(w)) this.s.fail('Syntax', w, this.t)
  }
  private name() {
    const w = this.word()
    if (this.s.type[this.t] !== Token.Word || reserved.has(w)) this.s.fail('Syntax', 'identifier', this.t)
    if (events.test(w)) this.s.fail('Forbidden', 'event procedure', this.t)
    return this.t++
  }
  // End is a block terminator everywhere except after a member dot.
  private memberName() {
    return this.word() === 'end' ? this.t++ : this.name()
  }
  private scalar(range = false) {
    this.need('as')
    if (!scalar.has(this.word()) && !(range && this.word() === 'range')) this.s.fail('Unsupported', 'scalar type', this.t)
    return this.t++
  }
  // Collections are local and never array elements, parameters or results.
  private local(t: number, name: number, dimensions: number) {
    const s = this.s
    const fresh = s.word(this.t + 1) === 'new'
    if (!dimensions && this.word() === 'as' && s.word(this.t + 1 + Number(fresh)) === 'collection') {
      this.t += 2 + Number(fresh)
      s.flags[this.statement(Tag.Local, t, name, this.t - 1)] = Number(fresh)
    } else this.statement(Tag.Local, t, name, this.scalar(!dimensions), dimensions)
  }
  private statement(tag: Tag, t: number, a = 0, b = 0, c = 0) {
    const s = this.s
    const id = s.node(tag, t, a, b, c)
    if (s.last) s.next[s.last] = id
    else s.first = id
    s.last = id
    return id
  }
  private push(id: number) {
    if (++this.level > LIMIT.depth) this.s.fail('Limit', 'block depth', this.t)
    this.block[this.level] = id
  }
  private pop(expected: Tag, t: number) {
    const id = this.block[this.level], tag = this.s.tag[id]
    if (!this.level || (tag !== expected && !(expected === Tag.If && (tag === Tag.ElseIf || tag === Tag.Else))))
      this.s.fail('Syntax', 'mismatched block', t)
    this.level--
    return id
  }

  // The lexer guarantees the shape #M/D/YYYY#.
  private date(t: number) {
    const s = this.s, raw = s.raw(t), slash = raw.indexOf('/'), last = raw.lastIndexOf('/')
    const month = Number(raw.slice(1, slash)), day = Number(raw.slice(slash + 1, last)), year = Number(raw.slice(last + 1, -1))
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)
    const days = month === 2 ? 28 + Number(leap) : month === 4 || month === 6 || month === 9 || month === 11 ? 30 : 31
    if (year < 100 || month < 1 || month > 12 || day < 1 || day > days) s.fail('Unsupported', 'date value', t)
    return s.node(Tag.Date, t, year, month, day)
  }

  // Only these two statement methods admit named arguments. Require names
  // beyond the first pair: Excel has a Type parameter before Order2.
  private sheetArgument(args: SheetArguments) {
    const s = this.s
    const { fields, index, named } = args
    const field = fields[index]
    if (!field) s.fail('Unsupported', 'worksheet arguments', this.t)
    args.index++
    if (s.word(this.t + 1) === ':=') {
      // Header ends the list after any complete key/order pair.
      if (fields === sortArgs && this.word() === 'header' && index >= 2 && index % 2 === 0) args.index = fields.length
      else if (this.word() !== field) s.fail('Unsupported', 'named argument', this.t)
      args.named = true
      this.t += 2
    } else if (named || index >= 2) s.fail('Unsupported', 'named argument', this.t)
  }
  private finishSheetArguments({ fields, index }: SheetArguments) {
    if (fields === sortArgs && index > 2 && index % 2 === 0)
      this.s.fail('Unsupported', 'sort header', this.t)
    if (index > 2 && index !== fields.length)
      this.s.fail('Unsupported', 'worksheet arguments', this.t)
  }

  private expression(stopAtAssignment = false, delimited = false) {
    const { s, ops, values, priority, arity, heads, tails } = this
    let top = 0, size = 0, expecting = true
    let method: SheetArguments | undefined
    const push = (id: number, depth: number) => {
      if (depth > LIMIT.depth || size >= values.length) s.fail('Limit', 'expression depth', this.t)
      s.depth[id] = depth
      values[size++] = id
    }
    const operator = (t: number, rank: number, args: number) => {
      if (++top > LIMIT.depth) s.fail('Limit', 'operator depth', t)
      ops[top] = t
      priority[top] = rank
      arity[top] = args
      heads[top] = tails[top] = 0
    }
    const reduce = () => {
      const t = ops[top], unary = arity[top--] === 1
      if (size < (unary ? 1 : 2)) s.fail('Syntax', 'operand', t)
      const right = values[--size]
      const left = unary ? 0 : values[--size]
      push(s.node(unary ? Tag.Unary : Tag.Binary, t, unary ? right : left, unary ? 0 : right),
        1 + Math.max(s.depth[left], s.depth[right]))
    }
    const argument = () => {
      const arg = values[--size]
      if (tails[top]) s.next[tails[top]] = arg
      else heads[top] = arg
      tails[top] = arg
    }
    while (true) {
      const t = this.t, type = s.type[t], w = this.word()
      if (w === '(') {
        const target = expecting ? 0 : values[--size]
        if (target && s.tag[target] === Tag.Name && s.flags[target]) s.fail('Unsupported', 'grouped call target', t)
        if (target && s.tag[target] !== Tag.Name && s.tag[target] !== Tag.Member) s.fail('Unsupported', 'indirect call', t)
        if (stopAtAssignment && !top && s.tag[target] === Tag.Member) {
          const member = s.word(s.token[target])
          if (member === 'sort' || member === 'autofilter')
            method = { fields: member === 'sort' ? sortArgs : filterArgs, index: 0, named: false }
        }
        operator(t, 0, target)
        expecting = true
        if (method && top === 1) {
          this.t++
          this.sheetArgument(method)
          continue
        }
      } else if (w === ')' || w === ',') {
        if (expecting && !(w === ')' && top && !priority[top] && arity[top] && !heads[top])) s.fail('Syntax', 'argument', t)
        while (top && priority[top]) reduce()
        if (!top) {
          // The caller owns the delimiter after a ReDim bound.
          if (delimited) break
          s.fail('Syntax', 'parenthesis', t)
        }
        const target = arity[top]
        if (!target) {
          if (w === ',') s.fail('Syntax', 'group', t)
          if (s.tag[values[size - 1]] === Tag.Name) s.flags[values[size - 1]] = 1
          top--
        } else {
          if (!expecting) argument()
          if (w === ')') {
            let depth = s.depth[target]
            for (let a = heads[top]; a; a = s.next[a]) depth = Math.max(depth, s.depth[a])
            push(s.node(Tag.Call, ops[top], target, heads[top]), depth + 1)
            if (top === 1 && method) {
              this.finishSheetArguments(method)
              method = undefined
            }
            top--
          } else if (method && top === 1) {
            this.t++
            this.sheetArgument(method)
            expecting = true
            continue
          }
        }
        expecting = w === ','
      } else if (expecting) {
        if (w === '.') {
          if (!this.receiver) s.fail('Syntax', 'member outside With', t)
          push(s.node(Tag.WithRef, t, this.receiver), 1)
          this.t++
          push(s.node(Tag.Member, this.memberName(), values[--size]), 2)
          expecting = false
          continue
        } else if (w === '-' || w === '+' || w === 'not') {
          operator(t, w === 'not' ? 3 : 8, 1)
        } else {
          if (type === Token.Text) push(s.node(Tag.Text, t), 1)
          else if (type === Token.Currency) push(s.node(Tag.Currency, t), 1)
          else if (type === Token.Date) push(this.date(t), 1)
          else if (type === Token.Number) push(s.node(Tag.Number, t), 1)
          else if (w === 'empty') push(s.node(Tag.Empty, t), 1)
          else if (w === 'true' || w === 'false') push(s.node(Tag.Boolean, t), 1)
          else { push(s.node(Tag.Name, this.name()), 1); expecting = false; continue }
          expecting = false
        }
      } else if (w === '.') {
        // After a space, the dot starts a With member: `Helper .Value` passes
        // it as an implicit argument. It never continues the operand before it.
        if (s.start[t] !== s.end[t - 1])
          s.fail(this.receiver ? 'Unsupported' : 'Syntax', this.receiver ? 'implicit argument' : 'member outside With', t)
        this.t++
        const base = values[--size]
        push(s.node(Tag.Member, this.memberName(), base), s.depth[base] + 1)
        continue
      } else {
        if (w === ':=') s.fail('Unsupported', 'named argument', t)
        const rank = precedence(w)
        if (!rank || w === 'not' || (stopAtAssignment && w === '=' && !top)) break
        while (top && priority[top] >= rank) reduce()
        operator(t, rank, 2)
        expecting = true
      }
      this.t++
    }
    if (expecting) s.fail('Syntax', 'operand', this.t)
    while (top) {
      if (!priority[top]) s.fail('Syntax', 'unclosed parenthesis', ops[top])
      reduce()
    }
    if (size !== 1) s.fail('Syntax', 'expression', this.t)
    return values[0]
  }

  // A single test on a named Range local. Nothing is never a scalar literal
  // or an argument, and general object identity comparisons remain closed.
  private condition() {
    const s = this.s, negated = this.word() === 'not'
    const at = this.t + Number(negated)
    if (s.word(at + 1) !== 'is' || s.word(at + 2) !== 'nothing') return this.expression()
    this.t = at
    const name = this.name(), id = s.node(Tag.IsNothing, this.t, name)
    s.flags[id] = Number(negated)
    this.t += 2
    return id
  }

  private declaration() {
    const t = this.t, s = this.s
    const hidden = this.eat('private')
    if (!hidden) this.eat('public')
    const fn = this.eat('function')
    if (!fn && !this.eat('sub')) s.fail('Unsupported', 'module declaration', t)
    const name = this.name()
    let head = 0, tail = 0
    if (this.eat('(') && !this.eat(')')) {
      do {
        const optional = this.eat('optional')
        if (!optional && tail && s.flags[tail] === ParamMode.Optional) s.fail('Syntax', 'required parameter after Optional', this.t)
        const byVal = this.eat('byval')
        if (!byVal && (optional || this.word() === 'paramarray')) s.fail('Unsupported', 'ByRef parameter', this.t)
        // An omitted passing mode means ByRef.
        if (!byVal) this.eat('byref')
        const param = this.name()
        if (this.word() === '(') s.fail('Unsupported', 'array parameter', this.t)
        // A formula passes a public function a read-only snapshot. Nothing
        // else can supply a Range, so no other signature may declare one.
        const type = this.scalar(fn && !hidden && byVal && !optional)
        const id = s.node(Tag.Parameter, param, param, type)
        s.flags[id] = optional ? ParamMode.Optional : byVal ? ParamMode.ByVal : ParamMode.ByRef
        if (optional) {
          // Only an omitted Variant has a Missing value.
          if (this.eat('=')) s.c[id] = this.literal(false, 'Optional default')
          else if (s.word(type) !== 'variant') s.fail('Unsupported', 'typed Optional without default', type)
        }
        if (tail) s.next[tail] = id
        else head = id
        tail = id
      } while (this.eat(','))
      this.need(')')
    }
    this.proc = this.statement(Tag.Procedure, t, name, head, fn ? this.scalar() : 0)
    s.flags[this.proc] = Number(hidden)
  }

  private literal(numeric: boolean, context = 'Case literal') {
    const t = this.t, s = this.s
    const signed = this.eat('-') || this.eat('+')
    const token = this.t
    if (s.type[token] === Token.Number || s.type[token] === Token.Currency) {
      this.t++
      const id = s.node(s.type[token] === Token.Currency ? Tag.Currency : Tag.Number, token)
      return signed ? s.node(Tag.Unary, t, id) : id
    }
    if (!signed && s.type[t] === Token.Date) return this.date(this.t++)
    if (signed || numeric) s.fail('Syntax', 'numeric ' + context, token)
    if (s.type[t] === Token.Text) return s.node(Tag.Text, this.t++)
    if (this.eat('true') || this.eat('false')) return s.node(Tag.Boolean, t)
    return s.fail(s.type[t] === Token.Word ? 'Unsupported' : 'Syntax', context, t)
  }

  // Bounds are values, not nodes. Zero is a valid bound and never means absent.
  private bound() {
    const s = this.s, t = this.t
    const negative = this.eat('-')
    if (!negative) this.eat('+')
    const token = this.t, raw = s.raw(token)
    if (s.type[token] === Token.Word || s.type[token] === Token.Currency || s.type[token] === Token.Text || s.type[token] === Token.Date)
      s.fail('Unsupported', 'array bound', token)
    if (s.type[token] !== Token.Number) s.fail('Syntax', 'array bound', token)
    const value = negative ? -Number(raw) : Number(raw)
    if (raw.includes('.') || value < -2147483648 || value > 2147483647) s.fail('Unsupported', 'array bound', t)
    this.t++
    return value
  }

  private dimensions() {
    const s = this.s
    if (!this.eat('(')) return 0
    if (this.eat(')')) return s.node(Tag.Dynamic, this.t - 1)
    let head = 0
    do {
      const t = this.t, lower = this.bound()
      // An omitted lower bound depends on Option Base.
      if (this.word() === ',' || this.word() === ')') s.fail('Unsupported', 'array lower bound', t)
      this.need('to')
      const upper = this.bound()
      if (lower > upper) s.fail('Syntax', 'reversed array bounds', t)
      if (head && s.next[head]) s.fail('Unsupported', 'array dimensions', t)
      const id = s.node(Tag.Dimension, t, lower, upper)
      if (head) s.next[head] = id
      else head = id
    } while (this.eat(','))
    this.need(')')
    return head
  }

  private bounds() {
    const s = this.s
    this.need('(')
    let head = 0
    do {
      const t = this.t, lower = this.expression(false, true)
      if (this.word() === ',' || this.word() === ')') s.fail('Unsupported', 'array lower bound', t)
      this.need('to')
      const upper = this.expression(false, true)
      if (head && s.next[head]) s.fail('Unsupported', 'array dimensions', t)
      const id = s.node(Tag.Bounds, t, lower, upper)
      if (head) s.next[head] = id
      else head = id
    } while (this.eat(','))
    this.need(')')
    return head
  }

  private clause(current: number, t: number) {
    const s = this.s
    const first = s.tag[current] === Tag.Select
    if (!first && (s.tag[current] !== Tag.Case || !s.a[current])) s.fail('Syntax', 'misplaced Case', t)
    const start = first ? current : s.b[current]
    let head = 0, tail = 0
    if (this.eat('else')) {
      if (first) s.fail('Syntax', 'missing ordinary Case', t)
    } else do {
      const test = this.t
      let op = 0
      if (this.eat('is')) {
        if (precedence(this.word()) !== 4) s.fail('Syntax', 'Case comparison', this.t)
        op = this.t++
      }
      const low = this.literal(!!op)
      let high = 0
      if (!op && this.eat('to')) {
        const dated = s.tag[low] === Tag.Date
        if (!dated && s.tag[low] !== Tag.Number && s.tag[low] !== Tag.Currency && s.tag[low] !== Tag.Unary) s.fail('Syntax', 'numeric range', test)
        high = this.literal(true)
        if (dated !== (s.tag[high] === Tag.Date)) s.fail('Unsupported', 'mixed Case range', test)
      }
      const id = s.node(Tag.Test, test, low, high, op)
      if (tail) s.next[tail] = id
      else head = id
      tail = id
    } while (this.eat(','))
    const id = this.statement(Tag.Case, t, head, start)
    if (!first) s.jump[current] = id
    this.block[this.level] = id
  }

  // Only `name.Add` and `name.Remove` take arguments without Call or
  // parentheses. The space ends the member, so `q.Add (x), k` has two arguments.
  private change(t: number) {
    const s = this.s, member = t + 2, args = t + 3
    const adjacent = (id: number) => s.start[id] === s.end[id - 1]
    const add = s.word(member) === 'add'
    if (s.type[t] !== Token.Word || s.word(t + 1) !== '.' || (!add && s.word(member) !== 'remove') || !adjacent(t + 1) ||
        !adjacent(member) || adjacent(args) || s.type[args] === Token.Line || s.word(args) === '=') return false
    const target = s.node(Tag.Member, member, s.node(Tag.Name, this.name()))
    this.t = args
    let head = 0, tail = 0, count = 0
    do {
      if (++count > (add ? 2 : 1)) s.fail('Unsupported', 'Collection arguments', this.t)
      const arg = this.expression(false, true)
      if (tail) s.next[tail] = arg
      else head = arg
      tail = arg
    } while (this.eat(','))
    this.statement(Tag.Invoke, t, s.node(Tag.Call, member, target, head))
    return true
  }

  private labelName() {
    if (this.s.type[this.t] === Token.Number || this.word() === '-') this.s.fail('Unsupported', 'line number', this.t)
    return this.name()
  }
  // Labels may follow the statements that name them, so link them at the end.
  private linkLabels(end: number) {
    const s = this.s, first = s.next[this.proc]
    const find = (name: number, from: number) => {
      const word = s.word(name)
      for (let i = from; i !== end; i = s.next[i]) {
        s.spend(name)
        if (s.tag[i] === Tag.Label && s.word(s.a[i]) === word) return i
      }
      return 0
    }
    for (let i = first; i !== end; i = s.next[i]) {
      s.spend(s.token[i])
      if (s.tag[i] === Tag.Label && find(s.a[i], s.next[i])) s.fail('Syntax', 'duplicate label', s.a[i])
      if ((s.tag[i] === Tag.OnError || s.tag[i] === Tag.Resume) && s.a[i]) {
        s.jump[i] = find(s.a[i], first)
        if (!s.jump[i]) s.fail('Syntax', 'undefined label', s.a[i])
      }
    }
  }

  private line() {
    const t = this.t, s = this.s
    const current = this.block[this.level]
    if (s.tag[current] === Tag.Select && this.word() !== 'case') s.fail('Syntax', 'missing Case', t)
    if (s.word(t + 1) === ':') {
      if (reserved.has(this.word())) s.fail('Unsupported', 'statement separator', t + 1)
      // A jump can then leave blocks but never enter one.
      if (this.level) s.fail('Unsupported', 'label in block', t)
      this.statement(Tag.Label, t, this.name())
      this.t++
    } else if (this.eat('on')) {
      if (!this.eat('error')) s.fail('Unsupported', 'statement', t)
      let mode = OnError.Off, name = 0
      if (this.eat('resume')) {
        this.need('next')
        mode = OnError.Next
      } else {
        this.need('goto')
        if (s.type[this.t] === Token.Number && s.raw(this.t) === '0') this.t++
        else {
          mode = OnError.Label
          name = this.labelName()
        }
      }
      s.flags[this.statement(Tag.OnError, t, name)] = mode
    } else if (this.eat('resume')) {
      let mode = ResumeAt.Retry, name = 0
      if (this.eat('next')) mode = ResumeAt.Next
      else if (s.type[this.t] !== Token.Line) {
        mode = ResumeAt.Label
        name = this.labelName()
      }
      s.flags[this.statement(Tag.Resume, t, name)] = mode
    } else if (this.eat('select')) {
      this.need('case')
      const id = this.statement(Tag.Select, t, this.expression())
      this.push(id)
      s.depth[id] = this.level
    } else if (this.eat('case')) {
      this.clause(current, t)
    } else if (this.eat('dim')) {
      this.local(t, this.name(), this.dimensions())
    } else if (this.eat('redim')) {
      const preserve = this.eat('preserve')
      const id = this.statement(Tag.ReDim, t, this.name(), this.bounds())
      s.flags[id] = Number(preserve)
      if (this.word() === 'as') s.fail('Unsupported', 'ReDim type', this.t)
      if (this.word() === ',') s.fail('Unsupported', 'multiple arrays', this.t)
    } else if (this.eat('erase')) {
      this.statement(Tag.Erase, t, this.name())
      if (this.word() === ',') s.fail('Unsupported', 'multiple arrays', this.t)
    } else if (this.eat('if')) {
      this.push(this.statement(Tag.If, t, this.condition()))
      this.need('then')
    } else if (this.word() === 'else' || this.word() === 'elseif') {
      const conditional = this.eat('elseif')
      if (!conditional) this.need('else')
      if (s.tag[current] === Tag.Else) s.fail('Syntax', 'duplicate Else', t)
      const prev = this.pop(Tag.If, t)
      const id = this.statement(conditional ? Tag.ElseIf : Tag.Else, t, conditional ? this.condition() : 0)
      if (conditional) this.need('then')
      s.jump[prev] = id
      this.push(id)
    } else if (this.eat('with')) {
      // A leading dot in the receiver still refers to the enclosing With.
      const id = this.statement(Tag.With, t, this.expression())
      this.push(id)
      s.depth[id] = this.level
      this.receiver = id
    } else if (this.eat('for')) {
      const each = this.eat('each'), name = this.name()
      if (each) {
        this.need('in')
        const id = this.statement(Tag.Each, t, s.node(Tag.Name, name), this.expression())
        this.push(id)
        s.depth[id] = this.level
        return
      }
      this.need('=')
      const init = s.node(Tag.Assign, t, s.node(Tag.Name, name), this.expression())
      this.need('to')
      const bound = this.expression()
      this.push(this.statement(Tag.For, t, init, bound, this.eat('step') ? this.expression() : 0))
    } else if (this.eat('do')) {
      this.need('while')
      this.push(this.statement(Tag.While, t, this.expression()))
    } else if (this.word() === 'next' || this.word() === 'loop') {
      const counted = this.eat('next')
      if (!counted) this.need('loop')
      const each = s.tag[current] === Tag.Each
      const start = this.pop(!counted ? Tag.While : each ? Tag.Each : Tag.For, t)
      if (counted && s.type[this.t] !== Token.Line) {
        const variable = each ? s.a[start] : s.a[s.a[start]]
        if (s.word(this.name()) !== s.word(s.token[variable])) s.fail('Syntax', 'Next variable', t)
      }
      s.jump[start] = this.statement(counted ? Tag.Next : Tag.Loop, t, start)
    } else if (this.eat('exit')) {
      if (this.word() === 'for' || this.word() === 'do') {
        const counted = this.eat('for')
        if (!counted) this.need('do')
        let level = this.level, unwind = 0
        while (level) {
          const tag = s.tag[this.block[level]], iterating = tag === Tag.For || tag === Tag.Each
          if (counted ? iterating : tag === Tag.While) break
          if (iterating) unwind++
          level--
        }
        if (!level) s.fail('Syntax', 'unmatched loop exit', t)
        this.statement(Tag.Exit, t, this.block[level], unwind + Number(counted))
      } else {
        this.need(s.c[this.proc] ? 'function' : 'sub')
        this.statement(Tag.Exit, t, this.proc)
      }
    } else if (this.eat('end')) {
      if (this.eat('select')) {
        const last = this.pop(Tag.Case, t)
        s.jump[s.b[last]] = s.jump[last] = this.statement(Tag.EndSelect, t)
      } else if (this.eat('with')) {
        const start = this.pop(Tag.With, t)
        s.jump[start] = this.statement(Tag.EndWith, t, start)
        let level = this.level
        while (level && s.tag[this.block[level]] !== Tag.With) level--
        this.receiver = level && this.block[level]
      } else if (this.eat('if')) {
        const prev = this.pop(Tag.If, t)
        s.jump[prev] = this.statement(Tag.EndIf, t)
      } else {
        if (this.level) s.fail('Syntax', 'unclosed block', t)
        this.need(s.c[this.proc] ? 'function' : 'sub')
        const end = s.jump[this.proc] = this.statement(Tag.End, t, this.proc)
        this.linkLabels(end)
        this.proc = 0
      }
    } else if (this.eat('msgbox')) {
      this.statement(Tag.Invoke, t, s.node(Tag.Call, t, s.node(Tag.Name, t), this.expression()))
    } else if (this.eat('set')) {
      if (s.word(t + 2) !== '=') s.fail('Unsupported', 'statement', t)
      const name = this.name()
      this.need('=')
      const fresh = this.eat('new')
      let source = 0
      if (!this.eat(fresh ? 'collection' : 'nothing')) {
        if (fresh || (s.type[this.t] !== Token.Word && this.word() !== '.') || this.word() === 'empty')
          s.fail('Unsupported', 'statement', t)
        source = this.expression()
      }
      s.flags[this.statement(Tag.Set, t, name, source)] = Number(fresh)
    } else if (!this.change(t)) {
      if (['goto', 'static', 'let'].includes(this.word())) s.fail('Unsupported', 'statement', t)
      const call = this.eat('call')
      if (this.word() === '(') s.fail('Unsupported', 'grouped statement target', this.t)
      const target = this.expression(true)
      const member = s.tag[target] === Tag.Member && s.word(s.token[target])
      if (!call && (member === 'sort' || member === 'autofilter') && this.word() !== '=') {
        if (s.start[this.t] === s.end[this.t - 1]) s.fail('Syntax', 'worksheet arguments', this.t)
        const args = { fields: member === 'sort' ? sortArgs : filterArgs, index: 0, named: false }
        let head = 0, tail = 0
        do {
          this.sheetArgument(args)
          const arg = this.expression(false, true)
          if (tail) s.next[tail] = arg
          else head = arg
          tail = arg
        } while (this.eat(','))
        this.finishSheetArguments(args)
        this.statement(Tag.Invoke, t, s.node(Tag.Call, s.token[target], target, head))
      } else if (!call && this.eat('=')) {
        // An indexed target needs a bare name and at least one subscript. The
        // binder decides whether that name is an array.
        const indexed = s.tag[target] === Tag.Call && s.tag[s.a[target]] === Tag.Name && s.b[target]
        if (s.tag[target] !== Tag.Name && s.tag[target] !== Tag.Member && !indexed) s.fail('Unsupported', 'assignment target', t)
        this.statement(Tag.Assign, t, target, this.expression())
      } else {
        if (s.tag[target] !== Tag.Call && s.tag[target] !== Tag.Name && s.tag[target] !== Tag.Member)
          s.fail('Unsupported', 'statement', t)
        // Without Call, the parentheses in `Helper (x)` group the argument.
        if (!call && s.tag[target] === Tag.Call) {
          const arg = s.b[target]
          if (s.next[arg]) s.fail('Syntax', 'argument list without Call', t)
          if (s.tag[arg] === Tag.Name) s.flags[arg] = 1
        }
        this.statement(Tag.Invoke, t, target)
      }
    }
  }

  // Discard the entire parser on any error. Binding and interpretation are
  // separate phases. A syntactically valid call does not imply permission.
  module(source: Uint8Array) {
    const s = this.s
    this.t = lex(s, source)
    let declarations = false, explicit = false, attribute = false
    while (s.type[this.t] !== Token.End) {
      if (this.proc) this.line()
      else if (!declarations && !attribute && !explicit && this.eat('attribute')) {
        this.need('vb_name')
        this.need('=')
        if (s.type[this.t] !== Token.Text) s.fail('Syntax', 'module name', this.t)
        attribute = true
        this.t++
      } else if (!declarations && !explicit && this.eat('option')) {
        this.need('explicit')
        explicit = true
      } else {
        declarations = true
        this.declaration()
      }
      if (s.type[this.t] !== Token.Line) s.fail('Unsupported', 'trailing syntax', this.t)
      this.t++
    }
    if (this.proc) s.fail('Syntax', 'unterminated procedure', this.t)
    return s
  }
}
