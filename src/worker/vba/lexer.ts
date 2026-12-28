import { LIMIT, Syntax, Token } from './syntax'

// These names fail even in unreachable branches. Binding still needs a
// positive allowlist. This list is never used to grant access to a member.
const forbidden = new Set([
  'shell', 'createobject', 'getobject', 'declare', 'sendkeys', 'environ', 'environb',
  'open', 'close', 'kill', 'filecopy', 'getattr', 'setattr', 'filelen', 'filedatetime',
  'chdir', 'chdrive', 'curdir', 'mkdir', 'rmdir', 'dir', 'freefile', 'input', 'print',
  'write', 'put', 'get', 'reset', 'save', 'saveas', 'savecopyas', 'printout', 'workbooks',
  'getsetting', 'getallsettings', 'savesetting', 'deletesetting', 'ddeinitiate', 'ddeexecute',
  'ddepoke', 'dderequest', 'ddeterminate', 'ddeappreturncode', 'refresh', 'refreshall',
  'followhyperlink', 'callbyname', 'execute', 'executeexcel4macro', 'evaluate', 'run',
  'clipboard', 'sendmail', 'vbproject', 'vbe', 'activexobject', 'addressof',
])
const digit = (n: number) => n >= 48 && n <= 57
const letter = (n: number) => (n >= 65 && n <= 90) || (n >= 97 && n <= 122)

export function lex(s: Syntax, source: Uint8Array) {
  if (s.modules >= LIMIT.modules || source.length > LIMIT.source - s.length) s.fail('Limit', 'source')
  const module = s.modules++
  let i = s.base[module] = s.length
  const data = s.bytes
  data.set(source, i)
  const end = s.length += source.length
  const first = s.tokens + 1
  const emit = (type: Token, from: number) => {
    const t = s.tokens + 1
    s.type[t] = type
    s.mod[t] = module
    s.start[t] = from
    s.end[t] = i
    if (t > LIMIT.tokens) s.fail('Limit', 'tokens', t)
    s.tokens = t
    s.spend(t)
    return t
  }
  const reject = (from: number, feature: string, unsupported = false): never =>
    s.fail(unsupported ? 'Unsupported' : 'Syntax', feature, emit(Token.Symbol, from))
  // Validate in fixed blocks, including skipped comments. A split multibyte
  // sequence is carried across boundaries by the streaming decoder.
  const decoder = new TextDecoder('utf-8', { fatal: true })
  for (let j = i; j < end; j += 4096) {
    const block = data.subarray(j, Math.min(end, j + 4096))
    s.spend(s.tokens, Math.ceil(block.length / 32))
    if (block.includes(0)) reject(i, 'NUL')
    try { decoder.decode(block, { stream: j + 4096 < end }) } catch { reject(i, 'UTF-8') }
  }
  // A standalone colon can only end a label at the start of a line.
  // The separate := token is restricted to specific worksheet arguments.
  const label = (from: number) => data[i] !== 61 && s.tokens >= first && s.type[s.tokens] === Token.Word &&
    s.end[s.tokens] === from && (s.tokens === first || s.type[s.tokens - 1] === Token.Line)
  const comment = () => { while (i < end && data[i] !== 10 && data[i] !== 13) i++ }
  while (i < end) {
    const from = i, ch = data[i++]
    if (ch === 32 || ch === 9) continue
    if (ch === 39) { comment(); continue }
    if (ch === 13 || ch === 10) {
      if (ch === 13 && data[i] === 10) i++
      if (s.tokens >= first && s.type[s.tokens] !== Token.Line) emit(Token.Line, from)
      continue
    }
    if (letter(ch)) {
      while (i < end && (letter(data[i]) || digit(data[i]) || data[i] === 95)) i++
      const t = emit(Token.Word, from)
      if (i - from > 255) s.fail('Limit', 'identifier', t)
      const name = s.word(t)
      if (name === 'rem' && (t === first || s.type[t - 1] === Token.Line)) {
        s.tokens--
        comment()
      } else if (forbidden.has(name)) s.fail('Forbidden', name, t)
      continue
    }
    if (digit(ch)) {
      while (i < end && digit(data[i])) i++
      const wholeEnd = i
      if (i + 1 < end && data[i] === 46 && digit(data[i + 1])) {
        i++
        while (i < end && digit(data[i])) i++
      }
      const currency = i < end && data[i] === 64 // numeric @ suffix
      if (currency) i++
      const t = emit(currency ? Token.Currency : Token.Number, from)
      if (i - from > 64) s.fail('Limit', 'numeric literal', t)
      if (currency && i - wholeEnd > 6) s.fail('Unsupported', 'Currency scale', t)
      continue
    }
    if (ch === 34) {
      let closed = false
      while (i < end) {
        const c = data[i++]
        if (c === 10 || c === 13) break
        if (c !== 34) continue
        if (data[i] === 34) i++
        else { closed = true; break }
      }
      if (!closed) reject(from, 'unterminated string')
      const t = emit(Token.Text, from)
      if (i - from - 2 > LIMIT.string) s.fail('Limit', 'string', t)
      continue
    }
    // At the start of a line, # begins a directive. Directly after a word or
    // number, it is a type suffix.
    if (ch === 35 && s.tokens >= first && s.type[s.tokens] !== Token.Line && !letter(data[i - 2]) && !digit(data[i - 2]) && data[i - 2] !== 95) {
      const digits = (max: number) => {
        const start = i
        while (i < end && i - start < max && digit(data[i])) i++
        return i - start
      }
      const separator = (code: number) => {
        if (i >= end || data[i] !== code) return false
        i++
        return true
      }
      // Only #M/D/YYYY#. The parser checks the calendar.
      if (!(digits(2) && separator(47) && digits(2) && separator(47) && digits(4) === 4 && separator(35))) {
        i = from + 1
        reject(from, 'date literal', true)
      }
      emit(Token.Date, from)
      continue
    }
    if (ch === 60 && data[i] === 62 || (ch === 60 || ch === 62 || ch === 58) && data[i] === 61) i++
    else if (!'()+-*/&=<>.,'.includes(String.fromCharCode(ch)) && !(ch === 58 && label(from))) reject(from, 'character', true)
    emit(Token.Symbol, from)
  }
  if (s.tokens >= first && s.type[s.tokens] !== Token.Line) emit(Token.Line, end)
  emit(Token.End, end)
  return first
}
