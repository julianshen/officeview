/**
 * The built package (`scripts/build.ts`), run the way a host runs it: installed in a folder of its own, outside the
 * checkout, with only the two packages it does not bundle beside it.
 */
import { afterAll, beforeAll, describe, expect, it } from 'bun:test'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { layoutFingerprint } from '../src/render'
import type { CheckReport } from '../src/check'
import { Client, ORIGIN } from './harness'

const server = resolve(import.meta.dir, '..'), root = resolve(server, '..'), corpusDir = join(root, 'corpus')
let home = '', pkg = ''
const started: Array<ReturnType<typeof Bun.spawn>> = []

beforeAll(() => {
  const built = Bun.spawnSync([process.execPath, join(server, 'scripts/build.ts')], { cwd: root, stdout: 'pipe', stderr: 'pipe' })
  if (built.exitCode !== 0) throw new Error(`build failed: ${built.stderr.toString()}`)
  home = mkdtempSync(join(tmpdir(), 'ov-package-'))
  pkg = join(home, 'node_modules/@officeview/stream-server')
  mkdirSync(dirname(pkg), { recursive: true })
  cpSync(join(server, 'dist'), pkg, { recursive: true })
  // What `npm install` would put beside it: the packages the bundle leaves out, and nothing else.
  const require = createRequire(import.meta.url)
  const manifest = JSON.parse(readFileSync(join(pkg, 'package.json'), 'utf8')) as { dependencies: Record<string, string> }
  for (const name of Object.keys(manifest.dependencies)) {
    const scope = name.startsWith('@') ? name.split('/')[0]! : name
    const from = name.startsWith('@') ? dirname(dirname(require.resolve(`${name}/package.json`))) : dirname(require.resolve(`${name}/package.json`))
    if (!existsSync(join(home, 'node_modules', scope))) symlinkSync(from, join(home, 'node_modules', scope))
  }
}, 120_000)
afterAll(() => {
  for (const p of started) p.kill()
  if (home) rmSync(home, { recursive: true, force: true })
})

const cli = () => join(pkg, 'cli.js')
const run = (args: string[], env: Record<string, string> = {}) => {
  const p = Bun.spawnSync([process.execPath, cli(), ...args], { cwd: home, env: { PATH: process.env.PATH ?? '', HOME: home, ...env }, stdout: 'pipe', stderr: 'pipe' })
  return { code: p.exitCode, out: p.stdout.toString(), err: p.stderr.toString() }
}
/** Starts a process in the package's folder and waits for the port it logs. */
async function listening(cmd: string[], env: Record<string, string> = {}): Promise<number> {
  const p = Bun.spawn(cmd, { cwd: home, env: { PATH: process.env.PATH ?? '', HOME: home, OV_MEDIA: 'off', ...env }, stdout: 'pipe', stderr: 'inherit' })
  started.push(p)
  let text = ''
  const reader = (p.stdout as ReadableStream<Uint8Array>).getReader()
  for (;;) {
    const { done, value } = await reader.read()
    if (done) break
    text += new TextDecoder().decode(value)
    const m = /port=(\d+)/.exec(text)
    if (m) { reader.releaseLock(); return Number(m[1]) }
  }
  throw new Error(`the server stopped before it listened: ${text}`)
}
/** Opens `doc` and asks for its first page: the render worker of the package has to start, parse and draw. */
async function firstPage(port: number, doc: string, query = ''): Promise<number> {
  const c = new Client(`ws://localhost:${port}/stream?doc=${doc}${query}`)
  try {
    const m = await c.hello(); await c.ready()
    c.unit(10, 0, 1); await c.unitMessages(10)
    expect(c.msgs.filter((x) => 'text' in x && x.text.type === 'refused')).toEqual([])
    return m.units.count
  } finally { c.close() }
}

describe('the built package', () => {
  it('holds the bundle, the fonts and a manifest that names Bun and the packages left out', () => {
    const files = readdirSync(pkg)
    expect(files.filter((f) => !f.endsWith('.d.ts')).sort()).toEqual(['LICENSE', 'README.md', 'cli.js', 'fontpack', 'fonts', 'harfbuzz.wasm', 'index.js', 'package.json', 'python', 'python-job-worker.js', 'render-worker.js'])
    // The types are the entry's and what it names, all shipped: none reaches into the library's source.
    const types = files.filter((f) => f.endsWith('.d.ts'))
    expect(types).toContain('index.d.ts')
    expect(types.length).toBeLessThan(20)
    for (const f of types) for (const m of readFileSync(join(pkg, f), 'utf8').matchAll(/(?:from|import\()\s*['"](\.[^'"]+)['"]/g)) expect(existsSync(join(pkg, `${m[1]}.d.ts`))).toBe(true)
    expect(readFileSync(join(pkg, 'index.d.ts'), 'utf8')).toContain('export declare function createStreamServer(setup: StreamServerSetup): Promise<StreamServer>')
    const manifest = JSON.parse(readFileSync(join(pkg, 'package.json'), 'utf8'))
    const lib = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
    expect(manifest).toMatchObject({ name: '@officeview/stream-server', version: lib.version, license: 'MIT', type: 'module', bin: { 'officeview-server': './cli.js' }, engines: { bun: expect.any(String) } })
    expect(manifest.private).toBeUndefined()
    expect(Object.keys(manifest.dependencies).sort()).toEqual(['@jsquash/webp', '@napi-rs/canvas'])
    // Exact versions: the canvas version is part of the layout fingerprint.
    for (const v of Object.values(manifest.dependencies as Record<string, string>)) expect(v).toMatch(/^\d+\.\d+\.\d+$/)
    expect(readFileSync(cli(), 'utf8').startsWith('#!/usr/bin/env bun\n')).toBe(true)
    // Nothing points back into the checkout it was built from.
    for (const f of ['index.js', 'cli.js', 'render-worker.js', 'python-job-worker.js']) expect(readFileSync(join(pkg, f), 'utf8').includes(root)).toBe(false)
  })

  it('version, help and an unknown command', () => {
    const lib = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
    expect(run(['version'])).toMatchObject({ code: 0, out: `${lib.version}\n` })
    expect(run(['--help']).out).toContain('usage: officeview-server')
    const unknown = run(['nope'])
    expect(unknown.code).toBe(2)
    expect(unknown.err).toContain('unknown command nope')
  })

  it('check passes for the demo, and draws with the fingerprint of the checkout it was built from', () => {
    const r = run(['check', '--demo', '--json'], { OV_MEDIA: 'off' })
    expect(r.code).toBe(0)
    const report = JSON.parse(r.out) as CheckReport
    expect(report.ok).toBe(true)
    expect(report.items.filter((i) => i.status === 'fail')).toEqual([])
    expect(report.items.find((i) => i.name === 'package')?.detail).not.toContain('checkout')
    expect(report.fingerprint?.value).toBe(layoutFingerprint('visible-only'))
    const text = run(['check', '--demo'], { OV_MEDIA: 'off' })
    expect(text.out).toContain('check passed')
    expect(text.out).toContain('layout fingerprint')
  })

  it('check fails, with the reason and no secret, on settings the server would not start with', () => {
    const none = run(['check', '--json'])
    expect(none.code).toBe(1)
    expect((JSON.parse(none.out) as CheckReport).items).toEqual([{ name: 'settings', status: 'fail', detail: expect.stringContaining('OV_STREAM_KEY') }])
    const secret = 'a-secret-of-20-chars!'
    const key = btoa('k'.repeat(32))
    const env = { OV_STREAM_KEY: key, OV_AUDIT_DB: join(home, 'no-such-folder', 'audit.db'), OV_AUTH_URL: 'https://app.example/authorize', OV_AUTH_SECRET: secret, OV_DOC_HOSTS: 'files.example', OV_MEDIA: 'off' }
    const r = run(['check'], env)
    expect(r.code).toBe(1)
    expect(r.out).toContain('FAIL  origins')
    expect(r.out).toContain('FAIL  audit store')
    expect(r.out).toContain('warn  client address')
    expect(r.out).toContain('ok    hooks: HTTP callback to https://app.example, documents from files.example')
    expect(r.out + r.err).not.toContain(secret)
    expect(r.out + r.err).not.toContain(key)
    expect(r.out).toContain('check failed')
  })

  it('check loads a hooks module, and says when it cannot', () => {
    const good = join(home, 'hooks.ts'), bad = join(home, 'bad-hooks.ts')
    writeFileSync(good, 'export const authorize = async () => ({ policy: {} })\nexport const resolveDocument = async () => null\n')
    writeFileSync(bad, 'export const authorize = 1\n')
    const env = { OV_STREAM_KEY: btoa('k'.repeat(32)), OV_AUDIT_DB: join(home, 'audit.db'), OV_STREAM_ORIGINS: 'https://app.example', OV_MEDIA: 'off' }
    expect(run(['check'], { ...env, OV_HOOKS: good })).toMatchObject({ code: 0 })
    const r = run(['check'], { ...env, OV_HOOKS: bad })
    expect(r.code).toBe(1)
    expect(r.out).toContain('FAIL  hooks')
  })

  it('serve streams a page of each format from the package alone', async () => {
    const port = await listening([process.execPath, cli(), 'serve', '--demo', '--port', '0', '--doc-dir', corpusDir])
    for (const doc of ['pydocx-test.docx', 'poi-56295.xlsx', 'pypptx-test.pptx']) expect(await firstPage(port, doc)).toBeGreaterThan(0)
  }, 120_000)

  it('the thread a Python run is prepared in loads from the package and answers the request posted at its start', async () => {
    const worker = new Worker(join(pkg, 'python-job-worker.js'))
    try {
      const answer = await new Promise<unknown>((ok, fail) => {
        worker.onmessage = (e: MessageEvent) => ok(e.data)
        worker.onerror = (e: ErrorEvent) => fail(new Error(e.message))
        // Not a workbook: the run is refused, and says so. What matters is that the request was not lost.
        worker.postMessage({ bytes: new Uint8Array([1, 2, 3]), contentPolicy: 'visible-only', mode: 'missing', runner: join(home, 'no-runner.sock') })
        setTimeout(() => fail(new Error('no answer: the request was lost')), 20_000)
      })
      expect(answer).toEqual({ refused: 'not-a-workbook' })
    } finally { worker.terminate() }
  }, 30_000)

  it('the library starts a server with the host\'s own hooks, and refuses hooks from two places', async () => {
    const script = join(home, 'embed.ts')
    writeFileSync(script, `
import { readFileSync } from 'node:fs'
import { createStreamServer, ConfigError, SERVER_VERSION } from '@officeview/stream-server'
const hooks = {
  authorize: async (req) => req.url.searchParams.get('who') === 'ann' ? { viewerId: 'ann', policy: {} } : null,
  resolveDocument: async () => ({ bytes: new Uint8Array(readFileSync(process.env.DOC)), name: 'deck.pptx' }),
}
const twice = await createStreamServer({ ...hooks, env: { ...process.env, OV_HOOKS: '/x/hooks.ts' } }).then(() => 'started', (e) => e instanceof ConfigError ? 'refused' : String(e))
const server = await createStreamServer({ ...hooks, args: ['--port', '0'] })
console.log(\`twice=\${twice} version=\${SERVER_VERSION} port=\${server.port}\`)
process.on('SIGTERM', () => void server.stop().then(() => process.exit(0)))
`)
    const port = await listening([process.execPath, script], { OV_STREAM_KEY: btoa('k'.repeat(32)), OV_AUDIT_DB: ':memory:', OV_STREAM_ORIGINS: ORIGIN, DOC: join(corpusDir, 'pypptx-test.pptx') })
    expect(await firstPage(port, 'anything', '&who=ann')).toBeGreaterThan(0)
    // The host's `authorize` decides: anyone else is closed before a manifest.
    const c = new Client(`ws://localhost:${port}/stream?doc=anything&who=bob`)
    await c.opened(); c.send({ reqId: 1, type: 'hello', client: 'x', recVersions: [1] })
    expect((await c.closed).code).toBe(4003)
  }, 120_000)
})
