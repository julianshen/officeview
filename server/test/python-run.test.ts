import { describe, expect, test } from 'bun:test'
import { join } from 'node:path'
import { PythonRun, type Sandbox } from '../src/python/run'

/**
 * The Python side started as a plain child process. This is a test stand-in and no isolation at all: it exists so the
 * driver's limits and its handling of a misbehaving sandbox can be tested without a microVM.
 */
function child(script = join(import.meta.dir, '..', 'python', 'ovpy', 'runner.py'), args: string[] = []): Sandbox & { killed: () => boolean; exited: Promise<number> } {
  const proc = Bun.spawn(['python3', '-I', script, ...args], { stdin: 'pipe', stdout: 'pipe', stderr: 'ignore', env: {} })
  const reader = proc.stdout.getReader()
  let killed = false
  return {
    write(bytes) { proc.stdin.write(bytes); proc.stdin.flush() },
    async read() { const { value, done } = await reader.read(); return done ? null : value },
    kill() { killed = true; proc.kill('SIGKILL') },
    killed: () => killed,
    exited: proc.exited,
  }
}

const INIT = { code: 'import excel', date1904: false }
const step = (id: number, code: string) => ({ id, returns: 'value' as const, code, args: {} })
const FAST = { runMs: 20_000, cellMs: 1_500, helloMs: 10_000 }

describe('a run against the Python side', () => {
  test('cells run in order in one namespace, timed by the server', async () => {
    const box = child(), run = await PythonRun.open(box, INIT)
    expect(run.hello?.protocol).toBe(1)
    const a = await run.cell(step(0, 'x = 6\nx * 7')), b = await run.cell(step(1, 'x + 1'))
    expect(a).toMatchObject({ result: { type: 'scalar', value: 42 } })
    expect(b).toMatchObject({ result: { type: 'scalar', value: 7 } })
    expect('ms' in a && a.ms >= 0).toBe(true)
    expect(run.ended).toBeNull()
    run.close()
    expect(box.killed()).toBe(true)
    expect(await run.cell(step(2, '1'))).toMatchObject({ ended: 'exited' })
  })

  test('a cell that never returns is killed at its limit, and the run is over', async () => {
    const box = child(), run = await PythonRun.open(box, INIT, FAST)
    const started = Date.now()
    expect(await run.cell(step(0, 'while True: pass'))).toMatchObject({ ended: 'cell-timeout' })
    expect(Date.now() - started).toBeLessThan(5_000)
    expect(box.killed()).toBe(true)
    await box.exited
    // Nothing more is sent to it, and it is not killed or reported twice.
    expect(await run.cell(step(1, '1'))).toMatchObject({ ended: 'cell-timeout' })
  })

  test('the whole run has its own limit', async () => {
    const box = child(), run = await PythonRun.open(box, INIT, { runMs: 1_200, cellMs: 10_000, helloMs: 10_000 })
    expect(await run.cell(step(0, 'import time\ntime.sleep(30)'))).toMatchObject({ ended: 'run-timeout' })
    expect(box.killed()).toBe(true)
  })

  test('the run limit holds with no cell waiting', async () => {
    const box = child(), run = await PythonRun.open(box, { code: 'while True: pass', date1904: false }, { runMs: 400, cellMs: 10_000, helloMs: 10_000 })
    expect(run.ended).toBeNull()
    await Bun.sleep(700)
    expect(run.ended).toMatchObject({ ended: 'run-timeout' })
    expect(box.killed()).toBe(true)
    // A run that was closed in time leaves no timer behind to fire later.
    const other = child(), quick = await PythonRun.open(other, INIT, { runMs: 300, cellMs: 10_000, helloMs: 10_000 })
    quick.close()
    await Bun.sleep(500)
    expect(quick.ended).toMatchObject({ ended: 'exited', detail: 'the run was closed' })
  })

  test('start-up code that never returns is caught by the first cell', async () => {
    const box = child(), run = await PythonRun.open(box, { code: 'while True: pass', date1904: false }, FAST)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'cell-timeout' })
  })

  test('a sandbox that dies in a cell ends the run', async () => {
    const box = child(), run = await PythonRun.open(box, INIT)
    expect(await run.cell(step(0, 'import os\nos._exit(9)'))).toMatchObject({ ended: 'exited' })
    expect(box.killed()).toBe(true)
  })
})

describe('a sandbox that misbehaves', () => {
  const script = (body: string) => {
    const proc = Bun.spawn(['python3', '-I', '-c', `import sys, struct, time, json\nout = sys.stdout.buffer\ndef frame(o):\n    b = json.dumps(o).encode()\n    out.write(struct.pack('>I', len(b)) + b); out.flush()\ndef step():\n    n = struct.unpack('>I', sys.stdin.buffer.read(4))[0]\n    return json.loads(sys.stdin.buffer.read(n))\nHELLO = {'step': 'hello', 'protocol': 1, 'python': '3', 'libraries': {}}\n${body}`], { stdin: 'pipe', stdout: 'pipe', stderr: 'ignore', env: {} })
    const reader = proc.stdout.getReader()
    let killed = false
    const box: Sandbox = {
      write(bytes) { proc.stdin.write(bytes); proc.stdin.flush() },
      async read() { const { value, done } = await reader.read(); return done ? null : value },
      kill() { killed = true; proc.kill('SIGKILL') },
    }
    return { box, killed: () => killed }
  }

  test('no greeting', async () => {
    const { box, killed } = script('time.sleep(30)')
    const run = await PythonRun.open(box, INIT, { runMs: 20_000, cellMs: 10_000, helloMs: 500 })
    expect(run.ended).toMatchObject({ ended: 'no-hello' })
    expect(killed()).toBe(true)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'no-hello' })
  })

  test('it exits before it greets', async () => {
    const { box } = script('pass')
    expect((await PythonRun.open(box, INIT)).ended).toMatchObject({ ended: 'no-hello' })
  })

  test('a greeting for another protocol', async () => {
    const { box, killed } = script(`frame({**HELLO, 'protocol': 2})\ntime.sleep(30)`)
    expect((await PythonRun.open(box, INIT)).ended).toMatchObject({ ended: 'protocol' })
    expect(killed()).toBe(true)
  })

  test('an answer for another cell', async () => {
    const { box, killed } = script(`frame(HELLO)\nstep(); step()\nframe({'step': 'result', 'id': 9, 'ms': 1, 'type': 'scalar', 'value': 1})\ntime.sleep(30)`)
    const run = await PythonRun.open(box, INIT)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'protocol' })
    expect(killed()).toBe(true)
  })

  test('two answers for one cell', async () => {
    const { box } = script(`frame(HELLO)\nstep(); step()\nr = json.dumps({'step': 'result', 'id': 0, 'ms': 1, 'type': 'scalar', 'value': 1}).encode()\nout.write((struct.pack('>I', len(r)) + r) * 2); out.flush()\ntime.sleep(30)`)
    const run = await PythonRun.open(box, INIT)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'protocol' })
  })

  test('a frame it was not asked for, sent between cells', async () => {
    const { box } = script(`frame(HELLO)\nstep(); step()\nframe({'step': 'result', 'id': 0, 'ms': 1, 'type': 'scalar', 'value': 1})\ntime.sleep(0.3)\nframe({'step': 'result', 'id': 1, 'ms': 1, 'type': 'scalar', 'value': 2})\nstep()\ntime.sleep(30)`)
    const run = await PythonRun.open(box, INIT)
    expect(await run.cell(step(0, '1'))).toMatchObject({ result: { value: 1 } })
    await Bun.sleep(800)
    // The early frame is not taken as the answer to the next cell, even though its id would match.
    expect(await run.cell(step(1, '1'))).toMatchObject({ ended: 'protocol' })
  })

  test('a frame declared larger than any frame may be', async () => {
    const { box, killed } = script(`frame(HELLO)\nstep(); step()\nout.write(struct.pack('>I', 0x7fffffff)); out.flush()\ntime.sleep(30)`)
    const run = await PythonRun.open(box, INIT)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'protocol' })
    expect(killed()).toBe(true)
  })

  test('an answer that stops half way', async () => {
    const { box } = script(`frame(HELLO)\nstep(); step()\nout.write(struct.pack('>I', 100) + b'{'); out.flush()`)
    const run = await PythonRun.open(box, INIT)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'exited', detail: 'the sandbox stopped in the middle of a frame' })
  })

  test('an answer that trickles in forever', async () => {
    const { box } = script(`frame(HELLO)\nstep(); step()\nout.write(struct.pack('>I', 1000000)); out.flush()\nwhile True:\n    out.write(b' '); out.flush(); time.sleep(0.05)`)
    const run = await PythonRun.open(box, INIT, FAST)
    expect(await run.cell(step(0, '1'))).toMatchObject({ ended: 'cell-timeout' })
  })
})
