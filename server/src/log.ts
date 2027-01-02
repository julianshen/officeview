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

const RESERVED = new Set(['ts', 'level', 'component', 'msg'])

/** The line for one event, without writing it. */
export function logLine(f: LogFormat, at: Date, level: LogLevel, component: string, msg: string, fields: LogFields = {}): string {
  const extra = Object.entries(fields).filter(([k, v]) => v !== undefined && !RESERVED.has(k))
  if (f === 'json') return JSON.stringify({ ts: at.toISOString(), level, component, msg, ...Object.fromEntries(extra) })
  // One line always: a message with a line break would read as two events.
  const tail = extra.map(([k, v]) => ` ${k}=${String(v)}`).join('')
  return `[${component}] ${msg}${tail}`.replace(/[\r\n]+/g, ' ')
}

export function log(level: LogLevel, component: string, msg: string, fields?: LogFields): void {
  const line = logLine(format, sink.now(), level, component, msg, fields)
  if (level === 'info') sink.out(line); else sink.err(line)
}

/** An error as a field: its message only (a stack is for a debugger, and may hold paths). */
export const errorText = (e: unknown): string => e instanceof Error ? e.message : String(e)
