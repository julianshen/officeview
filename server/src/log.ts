/**
 * The server's log lines (`OV_LOG_FORMAT`).
 *
 * `text` (the default) is what a person reads in a terminal: `[stream] listening …`. `json` is one object per line
 * for a log collector: `{"ts":"2027-01-02T10:00:00.000Z","level":"info","component":"stream","msg":"…", …fields}`.
 * Information goes to stdout, warnings and errors to stderr, in both formats. No line carries a token, a secret or a
 * document URL: callers pass only what may be kept.
 */
export type LogFormat = 'text' | 'json'
export type LogLevel = 'info' | 'warn' | 'error'
export type LogFields = Record<string, string | number | boolean | undefined>

export interface LogSink { out: (line: string) => void; err: (line: string) => void; now: () => Date }
const consoleSink: LogSink = { out: (l) => console.log(l), err: (l) => console.error(l), now: () => new Date() }

let format: LogFormat = 'text'
let sink: LogSink = consoleSink

/** Set once at start from the configuration; tests pass a sink and restore with no arguments. */
export function configureLog(next: LogFormat = 'text', to: LogSink = consoleSink): void { format = next; sink = to }
/** The format alone, from the configuration: the sink stays (a test's, or the console). */
export function setLogFormat(next: LogFormat): void { format = next }

const RESERVED = new Set(['ts', 'level', 'component', 'msg'])

/** The line for one event, without writing it. */
export function logLine(f: LogFormat, at: Date, level: LogLevel, component: string, msg: string, fields: LogFields = {}): string {
  const extra = Object.entries(fields).filter(([k, v]) => v !== undefined && !RESERVED.has(k))
  // U+2028 and U+2029 are legal inside a JSON string, and a line break to some collectors: escaped, like the rest.
  if (f === 'json') return JSON.stringify({ ts: at.toISOString(), level, component, msg, ...Object.fromEntries(extra) }).replace(/[\u2028\u2029]/g, (c) => c === '\u2028' ? '\\u2028' : '\\u2029')
  // One line always, and nothing a terminal would act on: a message with a line break would read as two events, and
  // one with an escape sequence could rewrite the lines around it. A field whose value has a space, a quote or an
  // `=` is quoted, so it cannot pass for further fields.
  const tail = extra.map(([k, v]) => ` ${k}=${fieldText(String(v))}`).join('')
  return clean(`[${component}] ${msg}${tail}`)
}

/** Control characters (C0, DEL, C1) and the Unicode line breaks, each run as one space. */
const clean = (s: string): string => s.replace(/[\u0000-\u001f\u007f-\u009f\u2028\u2029]+/g, ' ')
const fieldText = (v: string): string => /[\s"=]/.test(v) || v === '' ? JSON.stringify(clean(v)) : v

export function log(level: LogLevel, component: string, msg: string, fields?: LogFields): void {
  const line = logLine(format, sink.now(), level, component, msg, fields)
  if (level === 'info') sink.out(line); else sink.err(line)
}

/** An error as a field: its message only (a stack is for a debugger, and may hold paths). */
export const errorText = (e: unknown): string => e instanceof Error ? e.message : String(e)
