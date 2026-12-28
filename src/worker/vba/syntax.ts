// Private to the macro worker. The source, tokens, nodes and parser stacks are
// offsets in a single arena. Index zero means absent. Spans are module-local
// half-open UTF-8 byte offsets, never excerpts of document text.
export const LIMIT = {
  memory: 16 * 1024 * 1024, source: 1024 * 1024, tokens: 50_000, nodes: 20_000,
  arrayElements: 4096, arrayStorage: 8192,
  depth: 64, steps: 100_000, string: 32 * 1024, modules: 256, frames: 32,
} as const

export type Fault = 'Syntax' | 'Limit' | 'Unsupported' | 'Forbidden' | 'Runtime' | 'Protection'
export class MacroError extends Error {
  constructor(readonly fault: Fault, readonly feature: string, readonly module: number, readonly start: number, readonly end: number) {
    super(feature)
    this.name = 'Macro' + fault + 'Error'
  }
}

export enum Token { End, Line, Word, Number, Text, Symbol, Currency, Date }
export enum Tag {
  Procedure = 1, Parameter, Local, Assign, Invoke, If, ElseIf, Else, EndIf,
  For, Next, While, Loop, Exit, End, Name, Number, Text, Boolean, Unary, Binary, Call, Member,
  Select, Case, Test, EndSelect, Currency, Empty, Dimension,
  Each, With, EndWith, WithRef,
  Dynamic, ReDim, Bounds, Erase,
  Date,
  Set, IsNothing,
  Label, OnError, Resume,
}
// Stored in a parameter's flags.
export enum ParamMode { ByVal, Optional, ByRef }

// A module's statements form a linked list. Control nodes point to the next
// branch/end via jump. Expressions use a/b for children and next for arguments.
// Procedure: a = name, b = parameters, c = return type (0 for Sub), flags = private.
// Select: a = selector, depth = lexical block slot, jump = EndSelect.
// Case: a = linked tests (0 for Else), b = Select, jump = next Case or EndSelect.
// Each: a = Name node of the variable, b = source, depth = lexical block slot,
// jump = Next. Next: a = start (For or Each).
// With: a = receiver, depth = lexical block slot, jump = EndWith. EndWith: a = With.
// WithRef: a = nearest open With. It is only the base of a leading-dot Member.
// Exit: a = target, b = number of For and Each blocks left by a loop exit.
// Test: a = literal, b = optional upper endpoint, c = optional Is operator token.
// Local / parameter: a = name, b = type token. A Range can be a scalar Local
// or a required ByVal parameter of a public Function.
// For: a = initializer assignment, b = upper bound, c = optional step.
// Other statement fields are expression IDs.
// Local: c = first Dimension, or Dynamic for `a()` (0 for a scalar). Dimension: a, b = inclusive lower
// and upper bounds as signed values, next = second Dimension.
// ReDim: a = name, b = first Bounds, flags = 1 for Preserve. Erase: a = name.
// Bounds: a, b = lower and upper expressions, next = second Bounds.
// Collection Local: b = Collection token, c = 0, flags = 1 for As New.
// Set: a = name token, b = range expression, or 0 for Nothing / New Collection
// (flags = 1 for New Collection). IsNothing: a = name token, flags = 1 for Not.
// Range Local: flags = 1 after binding if reserved as a For Each cursor.
// Label: a = name token. OnError, Resume: flags = OnError or ResumeAt mode,
// a = label name token and jump = its Label when the mode names one.
// Date: a = year, b = month, c = day, as values of a valid Gregorian date.
// Parameter: c = default literal, flags = ParamMode. Name: flags = 1 if grouped,
// which makes an argument a value rather than a variable reference.
export class Syntax {

  private used = 0
  words(length: number) {
    const offset = (this.used + 3) & ~3
    if (!Number.isSafeInteger(length) || length < 0 || offset + length * 4 > 12 * 1024 * 1024) this.fail('Limit', 'arena')
    this.used = offset + length * 4
    return new Int32Array(this.memory, offset, length)
  }
  // Only the interpreter's frame tables are temporary. The parsed tree,
  // bound program, scalar pool, deadline and remaining steps span the run.
  withFrames(run: () => void) {
    const mark = this.used
    run()
    this.spend(0, Math.ceil((this.used - mark) / 1024))
    new Uint8Array(this.memory, mark, this.used - mark).fill(0)
    this.used = mark
  }
  readonly bytes = new Uint8Array(this.words(LIMIT.source / 4).buffer, 0, LIMIT.source)
  readonly base = this.words(LIMIT.modules)
  readonly mod = this.words(LIMIT.tokens + 2)
  readonly start = this.words(LIMIT.tokens + 2)
  readonly end = this.words(LIMIT.tokens + 2)
  readonly type = this.words(LIMIT.tokens + 2)
  readonly tag = this.words(LIMIT.nodes + 1)
  readonly token = this.words(LIMIT.nodes + 1)
  readonly a = this.words(LIMIT.nodes + 1)
  readonly b = this.words(LIMIT.nodes + 1)
  readonly c = this.words(LIMIT.nodes + 1)
  readonly flags = this.words(LIMIT.nodes + 1)
  readonly next = this.words(LIMIT.nodes + 1)
  readonly jump = this.words(LIMIT.nodes + 1)
  readonly depth = this.words(LIMIT.nodes + 1)
  tokens = 0
  nodes = 0
  modules = 0
  length = 0
  first = 0
  last = 0
  steps: number = LIMIT.steps
  private readonly decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true })
  constructor(private readonly deadline = Infinity, readonly memory = new ArrayBuffer(LIMIT.memory)) {}

  fail(fault: Fault, feature: string, t = this.tokens): never {
    const module = this.mod[t]
    throw new MacroError(fault, feature, module, this.start[t] - this.base[module], this.end[t] - this.base[module])
  }
  spend(t: number, units = 1) {
    this.steps -= units
    if (this.steps < 0 || performance.now() >= this.deadline) this.fail('Limit', 'work budget', t)
  }
  raw(t: number) {
    return this.decoder.decode(this.bytes.subarray(this.start[t], this.end[t]))
  }
  word(t: number) {
    return this.type[t] === Token.Word ? this.raw(t).toLowerCase() : this.type[t] === Token.Symbol ? this.raw(t) : ''
  }
  node(tag: Tag, t: number, a = 0, b = 0, c = 0) {
    this.spend(t)
    if (this.nodes >= LIMIT.nodes) this.fail('Limit', 'nodes', t)
    const id = ++this.nodes
    this.tag[id] = tag
    this.token[id] = t
    this.a[id] = a
    this.b[id] = b
    this.c[id] = c
    return id
  }
}
