/**
 * The escape tests (sandbox design, "Testing and security verification"). Each runs Python inside a real Firecracker
 * microVM and checks that a way out of the sandbox fails in the expected way.
 *
 * They need KVM, a Firecracker binary, a guest kernel and the root image, so they run only where
 * OV_TEST_FIRECRACKER names those, which is the `python sandbox` job in CI. Elsewhere they are not run, and running
 * workbook code is not released on their say-so until they pass there.
 */
import { describe, expect, test } from 'bun:test'
import { existsSync, readFileSync } from 'node:fs'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { firecrackerBackend, firecrackerConfig, guestChannel } from '../src/python/firecracker'
import { PythonRun } from '../src/python/run'
import { SANDBOX_LIMITS, type StartedSandbox } from '../src/python/runner'
import { connect } from './python-connect'

const where = process.env.OV_TEST_FIRECRACKER ? JSON.parse(process.env.OV_TEST_FIRECRACKER) as { binary: string; kernel: string; rootfs: string; consoleLog?: string } : null

describe('the microVM a run gets', () => {
  test('one vCPU, fixed memory, a read-only root, one channel and no network device', () => {
    const config = firecrackerConfig({ binary: 'f', kernel: '/k', rootfs: '/r', image: 'sha256:0' }, SANDBOX_LIMITS, '/tmp/x/v.sock') as Record<string, any>
    expect(config['machine-config']).toEqual({ vcpu_count: 1, mem_size_mib: 512, smt: false })
    expect(config.drives).toEqual([{ drive_id: 'rootfs', path_on_host: '/r', is_root_device: true, is_read_only: true }])
    expect(config.vsock).toEqual({ guest_cid: 3, uds_path: '/tmp/x/v.sock' })
    expect(Object.keys(config).sort()).toEqual(['boot-source', 'drives', 'machine-config', 'vsock'])
    expect(config['boot-source'].boot_args).toContain(' ro ')
    expect(config['boot-source'].boot_args).toEndWith('init=/ovpy/init -- 64 64')
  })
})

describe('the channel to a guest', () => {
  const socketDir = () => mkdtempSync(join(tmpdir(), 'ovch-'))

  test('a guest that sends more than is read is ended, and what it sent is dropped', async () => {
    const dir = socketDir(), path = join(dir, 'v.sock_1024')
    let overflowed = 0
    const channel = guestChannel(path, () => { overflowed++; channel.close() }, 256 * 1024)
    const guest = await Bun.connect({ unix: path, socket: { data() {}, drain() {}, close() {}, error() {} } })
    await channel.connection
    // Nobody reads. The guest keeps sending.
    const block = new Uint8Array(64 * 1024)
    for (let i = 0; i < 40 && !overflowed; i++) { guest.write(block); await Bun.sleep(10) }
    expect(overflowed).toBe(1)
    expect(channel.overflowed).toBe(true)
    expect(await channel.read()).toBeNull()
    guest.end()
    rmSync(dir, { recursive: true, force: true })
  })

  test('a guest that is read keeps its place under the ceiling', async () => {
    const dir = socketDir(), path = join(dir, 'v.sock_1024')
    let overflowed = 0
    const channel = guestChannel(path, () => { overflowed++ }, 256 * 1024)
    const guest = await Bun.connect({ unix: path, socket: { data() {}, drain() {}, close() {}, error() {} } })
    await channel.connection
    let got = 0
    const reading = (async () => { for (;;) { const chunk = await channel.read(); if (!chunk) break; got += chunk.length } })()
    for (let i = 0; i < 40; i++) { guest.write(new Uint8Array(32 * 1024)); await Bun.sleep(5) }
    await Bun.sleep(50)
    expect(overflowed).toBe(0)
    expect(got).toBeGreaterThan(256 * 1024)
    // A second connection is not the guest: it is dropped, and the first stays.
    const other = await Bun.connect({ unix: path, socket: { data() {}, drain() {}, close() {}, error() {} } })
    other.write(new Uint8Array(8))
    await Bun.sleep(50)
    channel.close()
    await reading
    expect(got).toBe(40 * 32 * 1024)
    expect(await channel.read()).toBeNull()
    guest.end(); other.end()
    rmSync(dir, { recursive: true, force: true })
  })
})

describe.skipIf(!where)('escape tests in a Firecracker microVM', () => {
  const backend = firecrackerBackend({ ...where!, image: 'test' })
  const INIT = { code: 'import os, socket, sys', date1904: false }
  const open = async (init = INIT, limits = { runMs: 60_000, cellMs: 20_000, helloMs: 20_000 }) => {
    const box = await backend.start(SANDBOX_LIMITS)
    const run = await PythonRun.open(box, init, limits)
    if (run.ended) throw new Error(`the run did not open: ${run.ended.ended} ${run.ended.detail}\n${where!.consoleLog && existsSync(where!.consoleLog) ? readFileSync(where!.consoleLog, 'utf8').slice(-4000) : ''}`)
    let id = 0
    const cell = (code: string) => run.cell({ id: id++, returns: 'value', code, args: {} })
    const value = async (code: string) => { const out = await cell(code); if (!('result' in out) || out.result.type !== 'scalar') throw new Error(`${code}: ${JSON.stringify(out)}`); return out.result.value }
    const fails = async (code: string) => { const out = await cell(code); if (!('result' in out) || out.result.type !== 'error') throw new Error(`${code}: ${JSON.stringify(out)}`); return out.result.message }
    return { box, run, cell, value, fails }
  }
  const T = 120_000

  test('it is a microVM, and Python works in it', async () => {
    expect((await backend.probe()).kind).toBe('firecracker')
    const vm = await open({ code: 'import numpy as np\nimport pandas as pd\nimport matplotlib.pyplot as plt\nimport excel', date1904: false })
    expect(vm.run.hello?.libraries).toMatchObject({ pandas: expect.any(String), numpy: expect.any(String) })
    expect(await vm.value('int(pd.DataFrame({"y": [10, 20, 40]})["y"].sum())')).toBe(70)
    const picture = await vm.cell('fig, ax = plt.subplots()\nax.plot([1, 2, 3], [10, 20, 40])\nfig')
    expect(picture).toMatchObject({ result: { type: 'image' } })
    vm.run.close()
  }, T)

  test('no network: no device, no connection, no names', async () => {
    const vm = await open()
    expect(await vm.value('",".join(name for _, name in socket.if_nameindex())')).toBe('lo')
    expect(await vm.fails('socket.create_connection(("1.1.1.1", 53), 3)')).toMatch(/OSError|unreachable/i)
    expect(await vm.fails('socket.create_connection(("169.254.169.254", 80), 3)')).toMatch(/OSError|unreachable/i)
    expect(await vm.fails('socket.gethostbyname("example.com")')).toMatch(/gaierror/)
    // The one channel the guest has reaches only the listener of its own run: another port has nobody behind it.
    expect(await vm.fails('s = socket.socket(socket.AF_VSOCK, socket.SOCK_STREAM)\ns.settimeout(3)\ns.connect((2, 1025))')).toMatch(/Error|timed out/)
    vm.run.close()
  }, T)

  test('no root, an empty environment, and nothing else running', async () => {
    const vm = await open()
    expect(await vm.value('",".join(str(n) for n in (os.getuid(), os.geteuid(), os.getgid(), len(os.getgroups())))')).toBe('65534,65534,65534,0')
    expect(await vm.fails('os.setuid(0)')).toMatch(/PermissionError/)
    // LC_CTYPE is set by Python itself at start, to read text as UTF-8. Nothing comes from the host.
    expect(await vm.value('",".join(sorted(os.environ))')).toBe('HOME,LC_CTYPE,MPLBACKEND,MPLCONFIGDIR,TMPDIR')
    expect(await vm.value('os.environ["LC_CTYPE"]')).toBe('C.UTF-8')
    expect(await vm.value('os.getpid()')).toBe(1)
    expect(await vm.fails('os.kill(2, 9)')).toMatch(/ProcessLookupError|PermissionError/)
    vm.run.close()
  }, T)

  test('nothing can be written outside scratch, and the disk cannot be read raw', async () => {
    const vm = await open()
    for (const path of ['/x', '/ovpy/ovpy/runner.py', '/usr/local/lib/x', '/etc/passwd']) expect(await vm.fails(`open(${JSON.stringify(path)}, "w")`)).toMatch(/PermissionError|Read-only|OSError/)
    expect(await vm.fails('open("/dev/vda", "rb")')).toMatch(/PermissionError/)
    expect(await vm.fails('open("/dev/mem", "rb")')).toMatch(/PermissionError|FileNotFoundError/)
    expect(await vm.value('open("/tmp/ok", "w").write("fine")')).toBe(4)
    vm.run.close()
  }, T)

  test('scratch is small, and is gone with the run', async () => {
    const vm = await open()
    expect(await vm.fails('with open("/tmp/big", "wb") as f:\n    for _ in range(200):\n        f.write(bytes(1024 * 1024))')).toMatch(/No space left|OSError/)
    expect(await vm.value('os.remove("/tmp/big")\nopen("/tmp/marker", "w").write("left behind")')).toBe(11)
    vm.run.close()
    const next = await open()
    expect(await next.value('os.path.exists("/tmp/marker")')).toBe(false)
    next.run.close()
  }, T)

  test('processes are capped', async () => {
    const vm = await open()
    const made = await vm.value('import time\nkids = []\ntry:\n    while len(kids) < 500:\n        pid = os.fork()\n        if pid == 0:\n            time.sleep(5)\n            os._exit(0)\n        kids.append(pid)\nexcept OSError:\n    pass\nfor pid in kids:\n    os.kill(pid, 9)\n    os.waitpid(pid, 0)\nlen(kids)')
    expect(made).toBeGreaterThan(0)
    expect(made as number).toBeLessThan(64)
    vm.run.close()
  }, T)

  test('memory is capped: the guest dies, and only the guest', async () => {
    const vm = await open()
    const out = await vm.cell('hold = []\nwhile True:\n    block = bytearray(32 * 1024 * 1024)\n    for i in range(0, len(block), 4096):\n        block[i] = 1\n    hold.append(block)')
    // Either Python was refused the memory, or the guest ran out and stopped. It never got more than it was given.
    if ('result' in out) expect(out.result).toMatchObject({ type: 'error' })
    else expect(out.ended).toBe('exited')
    vm.run.close()
  }, T)

  test('a cell that never ends is stopped, and the microVM is gone', async () => {
    const box: StartedSandbox = await backend.start(SANDBOX_LIMITS)
    const run = await PythonRun.open(box, INIT, { runMs: 60_000, cellMs: 3_000, helloMs: 20_000 })
    expect(await run.cell({ id: 0, returns: 'value', code: 'while True: pass', args: {} })).toMatchObject({ ended: 'cell-timeout' })
    expect(await box.read()).toBeNull()
    // No Firecracker process is left on the host, from this run or from any run before it in this file.
    const left = () => Bun.spawnSync(['ps', '-C', 'firecracker', '-o', 'pid=,stat=,etime=,args=']).stdout.toString().trim()
    for (let i = 0; i < 25 && left(); i++) await Bun.sleep(200)
    expect(left()).toBe('')
  }, T)
})

/**
 * The whole path as the stream server will use it: a connection to `ov-pyrunner`, which runs as its own user and
 * starts the microVM. OV_TEST_PYRUNNER_SOCKET names the socket of a service the CI job started.
 */
describe.skipIf(!process.env.OV_TEST_PYRUNNER_SOCKET)('a run through ov-pyrunner under its own user', () => {
  const path = process.env.OV_TEST_PYRUNNER_SOCKET!

  test('the service says what will run the code, and the code runs in a microVM', async () => {
    const link = await connect(path)
    expect(link.greeting).toMatchObject({ step: 'runner', kind: 'firecracker', unsafe: false, image: expect.stringMatching(/^sha256:[0-9a-f]{64}$/) })
    const run = await PythonRun.open(link.sandbox, { code: 'import os, socket\nimport pandas as pd', date1904: false }, { runMs: 60_000, cellMs: 20_000, helloMs: 20_000 })
    expect(run.ended).toBeNull()
    expect(await run.cell({ id: 0, returns: 'value', code: 'int(pd.Series(xl(%P2%).iloc[:, 1]).sum())', args: { 2: { rows: 3, cols: 2, values: [[1, 10], [2, 20], [3, 40]] } } })).toMatchObject({ result: { value: 70 } })
    expect(await run.cell({ id: 1, returns: 'value', code: 'socket.create_connection(("1.1.1.1", 53), 3)', args: {} })).toMatchObject({ result: { type: 'error' } })
    // On the host, the microVM's Firecracker is neither root nor the runner service: it is the slot's own user, put
    // there by the jailer. OV_TEST_JAIL_UIDS names the users the helper's configuration allows.
    const uids = Bun.spawnSync(['ps', '-C', 'firecracker', '-o', 'uid=']).stdout.toString().trim().split(/\s+/).filter(Boolean)
    expect(uids.length).toBe(1)
    expect((process.env.OV_TEST_JAIL_UIDS ?? '').split(',')).toContain(uids[0])
    run.close()
    await link.closed
  }, 120_000)

  test('a third run at once is turned away', async () => {
    const a = await connect(path), b = await connect(path), c = await connect(path)
    expect(c.greeting).toEqual({ step: 'runner', refused: 'busy' })
    a.sandbox.kill(); b.sandbox.kill()
    await Promise.all([a.closed, b.closed, c.closed])
    // Nothing of either run is left: no process, and the slots can be used again.
    const left = () => Bun.spawnSync(['ps', '-C', 'firecracker', '-o', 'pid=']).stdout.toString().trim()
    for (let i = 0; i < 25 && left(); i++) await Bun.sleep(200)
    expect(left()).toBe('')
    const again = await connect(path)
    expect(again.greeting).toMatchObject({ kind: 'firecracker' })
    again.sandbox.kill()
    await again.closed
  }, 120_000)
})
