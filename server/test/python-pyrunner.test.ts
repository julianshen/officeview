import { afterEach, describe, expect, test } from 'bun:test'
import { mkdtempSync, rmSync, statSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { EXIT_REFUSED, main, serve, sharedKernelBackend } from '../src/python/pyrunner'
import { PythonRun } from '../src/python/run'
import { connect } from './python-connect'
import type { Probe, SandboxBackend } from '../src/python/runner'

const dirs: string[] = [], stops: Array<() => void> = []
afterEach(() => { for (const stop of stops.splice(0)) stop(); for (const dir of dirs.splice(0)) rmSync(dir, { recursive: true, force: true }) })
const socketPath = () => { const dir = mkdtempSync(join(tmpdir(), 'ovpy-')); dirs.push(dir); return join(dir, 'runner.sock') }
const PROBE: Probe = { kind: 'shared-kernel', version: 'test', image: 'none', unsafe: true }

const INIT = { code: 'import excel', date1904: false }
const cell = (id: number, code: string) => ({ id, returns: 'value' as const, code, args: {} })

describe('the runner service', () => {
  test('one connection is one run in one fresh sandbox', async () => {
    const path = socketPath(), service = serve({ listen: path, backend: sharedKernelBackend(), probe: PROBE })
    stops.push(service.stop)
    const a = await connect(path)
    expect(a.greeting).toEqual({ step: 'runner', ...PROBE })
    // The socket is never open to every user of the machine: the server reaches it through a shared group.
    expect(statSync(path).mode & 0o777).toBe(0o660)
    const run = await PythonRun.open(a.sandbox, INIT)
    expect(await run.cell(cell(0, 'x = 41\nx + 1'))).toMatchObject({ result: { value: 42 } })
    // A second connection gets its own interpreter: nothing of the first run is there.
    const b = await connect(path)
    const other = await PythonRun.open(b.sandbox, INIT)
    expect(await other.cell(cell(0, 'x'))).toMatchObject({ result: { type: 'error', error: '#PYTHON!' } })
    expect(service.busy()).toBe(2)
    run.close(); other.close()
    await Promise.all([a.closed, b.closed])
    await Bun.sleep(50)
    expect(service.busy()).toBe(0)
  })

  test('a large result crosses whole', async () => {
    const path = socketPath(), service = serve({ listen: path, backend: sharedKernelBackend(), probe: PROBE })
    stops.push(service.stop)
    const a = await connect(path)
    const run = await PythonRun.open(a.sandbox, INIT)
    const big = await run.cell(cell(0, '[["abcdefgh"] * 100] * 800'))
    expect(big).toMatchObject({ result: { type: 'grid', rows: 800, cols: 100 } })
    run.close()
  })

  test('a run over the cap is turned away at once', async () => {
    const path = socketPath(), service = serve({ listen: path, backend: sharedKernelBackend(), probe: PROBE, maxRuns: 1 })
    stops.push(service.stop)
    const first = await connect(path)
    const second = await connect(path)
    expect(second.greeting).toEqual({ step: 'runner', refused: 'busy' })
    await second.closed
    first.sandbox.kill()
    await first.closed
    await Bun.sleep(50)
    expect((await connect(path)).greeting).toMatchObject({ kind: 'shared-kernel' })
  })

  const counting = (): { backend: SandboxBackend; killed: () => number; started: () => number } => {
    let killed = 0, started = 0
    const inner = sharedKernelBackend()
    return {
      backend: { probe: inner.probe, async start(limits) { started++; const box = await inner.start(limits); let once = false; return { ...box, kill() { if (!once) { once = true; killed++ } box.kill() } } } },
      killed: () => killed, started: () => started,
    }
  }

  test('the sandbox is destroyed when the connection goes away', async () => {
    const path = socketPath(), count = counting(), service = serve({ listen: path, backend: count.backend, probe: PROBE })
    stops.push(service.stop)
    const a = await connect(path)
    const run = await PythonRun.open(a.sandbox, INIT)
    void run.cell(cell(0, 'while True: pass'))
    await Bun.sleep(200)
    a.sandbox.kill()
    await a.closed
    await Bun.sleep(100)
    expect([count.started(), count.killed(), service.busy()]).toEqual([1, 1, 0])
  })

  test('no run outlives the service\'s own limit, whatever the client does', async () => {
    const path = socketPath(), count = counting(), service = serve({ listen: path, backend: count.backend, probe: PROBE, lifetimeMs: 600 })
    stops.push(service.stop)
    const a = await connect(path)
    const run = await PythonRun.open(a.sandbox, INIT)
    const started = Date.now()
    expect(await run.cell(cell(0, 'while True: pass'))).toMatchObject({ ended: 'exited' })
    expect(Date.now() - started).toBeLessThan(3_000)
    expect(count.killed()).toBe(1)
  })

  test('a client that sends more than a run may take is cut off', async () => {
    const path = socketPath(), count = counting(), service = serve({ listen: path, backend: count.backend, probe: PROBE, inputMaxBytes: 64 * 1024 })
    stops.push(service.stop)
    const a = await connect(path)
    a.sandbox.write(new Uint8Array(200 * 1024))
    await a.closed
    await Bun.sleep(50)
    expect([count.killed(), service.busy()]).toEqual([1, 0])
  })

  test('a sandbox that cannot start is reported, and frees its place', async () => {
    const path = socketPath(), service = serve({ listen: path, backend: { probe: async () => PROBE, start: async () => { throw new Error('no') } }, probe: PROBE, maxRuns: 1 })
    stops.push(service.stop)
    const real = console.error
    console.error = () => {}
    try { for (let i = 0; i < 2; i++) { const c = await connect(path); expect(c.greeting).toEqual({ step: 'runner', refused: 'start-failed' }); await c.closed } } finally { console.error = real }
  })
})

describe('starting ov-pyrunner', () => {
  const quiet = async (argv: string[], env: Record<string, string>) => { const real = console.error, said: string[] = []; console.error = (...a: unknown[]) => { said.push(a.join(' ')) }; try { return { code: await main(argv, env), said: said.join('\n') } } finally { console.error = real } }

  test('it refuses a host with no sandbox, and bad settings', async () => {
    const env = { OV_PYRUNNER_LISTEN: socketPath() }
    // This machine has no KVM and no gVisor, and the tests may run as root: either way nothing starts.
    const plain = await quiet([], env)
    expect(plain.code).toBe(EXIT_REFUSED)
    expect(plain.said).toMatch(/refusing to start \((no-sandbox|runs-as-root|privileged-container|docker-socket)\)/)
    expect((await quiet(['--nope'], env)).code).toBe(EXIT_REFUSED)
    expect((await quiet([], {})).code).toBe(EXIT_REFUSED)
    expect((await quiet([], { OV_PYRUNNER_LISTEN: 'relative.sock' })).code).toBe(EXIT_REFUSED)
    expect((await quiet([], { ...env, OV_PYRUNNER_MAX_RUNS: '0' })).code).toBe(EXIT_REFUSED)
  })

  test('server settings in its environment stop it, even for development', async () => {
    const got = await quiet(['--unsafe-shared-kernel'], { OV_PYRUNNER_LISTEN: socketPath(), OV_KEYS: 'secret-value' })
    expect(got.code).toBe(EXIT_REFUSED)
    if (got.said.includes('server-settings')) { expect(got.said).toContain('OV_KEYS'); expect(got.said).not.toContain('secret-value') }
  })
})
