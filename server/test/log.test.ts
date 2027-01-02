import { afterEach, describe, expect, it } from 'bun:test'
import { ConfigError, loadConfig } from '../src/config'
import { configureLog, errorText, log, logLine, setLogFormat, type LogSink } from '../src/log'

const at = new Date('2027-01-02T10:00:00.000Z')
afterEach(() => configureLog())

describe('log lines', () => {
  it('text is one bracketed line, with fields after the message', () => {
    expect(logLine('text', at, 'info', 'stream', 'SIGTERM: draining')).toBe('[stream] SIGTERM: draining')
    expect(logLine('text', at, 'warn', 'auth', 'callback answered 500; session refused', { status: 500, skipped: undefined })).toBe('[auth] callback answered 500; session refused status=500')
    expect(logLine('text', at, 'error', 'audit', 'expiry failed', { error: 'disk\nfull' })).toBe('[audit] expiry failed error="disk full"')
  })
  it('text carries nothing a terminal acts on, and a field cannot pass for further fields', () => {
    expect(logLine('text', at, 'warn', 'auth', 'a\x1b[2Jb\rc\u2028d\u0085e\x9bf')).toBe('[auth] a [2Jb c d e f')
    expect(logLine('text', at, 'warn', 'auth', 'refused', { error: 'x status=200 ok=true' })).toBe('[auth] refused error="x status=200 ok=true"')
    expect(logLine('text', at, 'warn', 'auth', 'refused', { error: 'say "hi"\x1b[0m', empty: '' })).toBe('[auth] refused error="say \\"hi\\" [0m" empty=""')
  })
  it('json escapes the Unicode line breaks too', () => {
    const line = logLine('json', at, 'warn', 'auth', 'a\u2028b\u2029c', { error: '\u2028' })
    expect(line).not.toMatch(/[\u2028\u2029\n\r]/)
    expect(JSON.parse(line)).toMatchObject({ msg: 'a\u2028b\u2029c', error: '\u2028' })
  })
  it('setting the format alone keeps the sink', () => {
    const out: string[] = []
    configureLog('text', { out: (l) => out.push(l), err: () => {}, now: () => at })
    setLogFormat('json')
    log('info', 'stream', 'up')
    expect(JSON.parse(out[0]!).msg).toBe('up')
  })
  it('json is one object per line that a field cannot reshape', () => {
    const line = logLine('json', at, 'error', 'audit', 'expiry "failed"\nbadly', { error: 'x', n: 3, ok: false, none: undefined, level: 'info', ts: 'never', msg: 'other', component: 'other' })
    expect(line).not.toContain('\n')
    expect(JSON.parse(line)).toEqual({ ts: '2027-01-02T10:00:00.000Z', level: 'error', component: 'audit', msg: 'expiry "failed"\nbadly', error: 'x', n: 3, ok: false })
  })
  it('information goes to stdout, warnings and errors to stderr, in the configured format', () => {
    const out: string[] = [], err: string[] = []
    const sink: LogSink = { out: (l) => out.push(l), err: (l) => err.push(l), now: () => at }
    configureLog('json', sink)
    log('info', 'stream', 'up', { port: 8787 }); log('warn', 'media', 'unavailable'); log('error', 'stream', 'shutdown failed', { error: errorText(new Error('boom')) })
    expect(out.map((l) => JSON.parse(l))).toEqual([{ ts: at.toISOString(), level: 'info', component: 'stream', msg: 'up', port: 8787 }])
    expect(err.map((l) => JSON.parse(l).level)).toEqual(['warn', 'error'])
    expect(JSON.parse(err[1]!).error).toBe('boom')
    configureLog('text', sink)
    log('info', 'stream', 'up')
    expect(out[1]).toBe('[stream] up')
    expect(errorText('plain')).toBe('plain')
  })
  it('a start that fails says so in one JSON line when the logs are JSON, and exits 1', async () => {
    const env = { PATH: process.env.PATH ?? '', HOME: process.env.HOME ?? '', OV_LOG_FORMAT: 'json' }
    const p = Bun.spawn([process.execPath, new URL('../src/main.ts', import.meta.url).pathname], { env, stdout: 'pipe', stderr: 'pipe' })
    const [code, err, out] = await Promise.all([p.exited, new Response(p.stderr).text(), new Response(p.stdout).text()])
    expect(code).toBe(1)
    expect(out).toBe('')
    const lines = err.trim().split('\n')
    expect(lines).toHaveLength(1)
    expect(JSON.parse(lines[0]!)).toMatchObject({ level: 'error', component: 'stream', msg: 'failed to start', error: expect.stringContaining('OV_STREAM_KEY') })
  })
  it('OV_LOG_FORMAT is text by default, json when asked, and refuses anything else', () => {
    const base = { OV_STREAM_KEY: btoa('k'.repeat(32)), OV_AUDIT_DB: ':memory:' }
    expect(loadConfig(base, []).logFormat).toBe('text')
    expect(loadConfig({ ...base, OV_LOG_FORMAT: 'json' }, []).logFormat).toBe('json')
    expect(() => loadConfig({ ...base, OV_LOG_FORMAT: 'xml' }, [])).toThrow(ConfigError)
    expect(() => loadConfig({ ...base, OV_LOG_FORMAT: '' }, [])).toThrow(ConfigError)
  })
})
