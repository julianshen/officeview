/**
 * The Firecracker sandbox kind (sandbox design, "Isolation"). One run is one
 * microVM: its own guest kernel under KVM, one vCPU, a fixed amount of memory,
 * a read-only root disk shared by all runs, and no network device at all.
 *
 * The only way in or out of the guest is one vsock connection, which the
 * guest's first program opens to the Unix socket this file listens on, and
 * which carries the run's frames. `kill` ends the Firecracker process, which
 * ends the guest; the directory that held its socket is removed.
 *
 * Two ways to start it. `jailedFirecrackerBackend` is the one a deployment
 * uses: the root helper `ov-pyjail` puts Firecracker in a chroot, a cgroup,
 * empty namespaces and a user of its own. `firecrackerBackend` starts it
 * directly as the caller's user, for tests of the guest alone.
 *
 * Not yet here: peak memory in `usage`.
 */
import { chmodSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Probe, SandboxBackend, SandboxLimits, StartedSandbox } from './runner'

export interface FirecrackerOptions {
  /** The `firecracker` binary. */
  binary: string
  /** An uncompressed guest kernel. */
  kernel: string
  /** The root disk image built by `server/python/sandbox/build-rootfs.sh`. */
  rootfs: string
  /** The image's digest, for the audit row. */
  image: string
  /** How long a guest may take to boot and connect. */
  bootMs?: number
  /** Where the guest's console goes. Kept for a failed boot, and never shown to a viewer. */
  consoleLog?: string
}

/** The port the guest's first program connects to. It matches `server/python/sandbox/init`. */
const GUEST_PORT = 1024

export function firecrackerConfig(options: FirecrackerOptions, limits: SandboxLimits, vsock: string): Record<string, unknown> {
  const mib = Math.floor(limits.memoryBytes / (1024 * 1024)), scratch = Math.floor(limits.scratchBytes / (1024 * 1024))
  return {
    'boot-source': {
      kernel_image_path: options.kernel,
      // `ro`: the root is mounted read-only. What follows `--` goes to the guest's first program.
      boot_args: `console=ttyS0 reboot=k panic=1 pci=off ro quiet init=/ovpy/init -- ${limits.processes} ${scratch}`,
    },
    drives: [{ drive_id: 'rootfs', path_on_host: options.rootfs, is_root_device: true, is_read_only: true }],
    'machine-config': { vcpu_count: limits.vcpus, mem_size_mib: mib, smt: false },
    vsock: { guest_cid: 3, uds_path: vsock },
    // No `network-interfaces`: the guest has no network device to configure.
  }
}

/** The most bytes of a guest's output held for a reader that has not taken them yet. Two of the largest frames. */
export const GUEST_OUTPUT_MAX_BYTES = 16 * 1024 * 1024

/**
 * The runner's end of a guest's one connection: a Unix socket the guest's Firecracker connects to.
 *
 * What the guest sends is held until it is read, and a guest can send faster than anyone reads: its workbook code
 * can write to the channel directly. So the held bytes have a ceiling, and a guest that passes it is not slowed
 * down but ended, through `overflow`. Its memory limit bounds the guest; this bounds what it can make the host hold.
 */
export function guestChannel(path: string, overflow: () => void, maxBytes = GUEST_OUTPUT_MAX_BYTES) {
  const chunks: Array<Uint8Array | null> = [], waiters: Array<(chunk: Uint8Array | null) => void> = []
  let held = 0, closed = false, over = false
  const give = (chunk: Uint8Array | null) => {
    if (closed) return
    if (chunk === null) closed = true
    const waiter = waiters.shift()
    if (waiter) { waiter(chunk); return }
    if (chunk) {
      held += chunk.length
      if (held > maxBytes) {
        // Everything held is dropped: the run is over, and nothing of it is worth the memory.
        over = true; closed = true; chunks.length = 0; held = 0
        overflow()
        return
      }
    }
    chunks.push(chunk)
  }
  let guest: import('bun').Socket | null = null
  let connected!: () => void
  const connection = new Promise<void>(resolve => { connected = resolve })
  const pending: Uint8Array[] = []
  const flush = () => {
    while (guest && pending.length) {
      const wrote = guest.write(pending[0])
      if (wrote < 0) return
      if (wrote < pending[0].length) { pending[0] = pending[0].subarray(wrote); return }
      pending.shift()
    }
  }
  const listener = Bun.listen<undefined>({
    unix: path,
    socket: {
      open(socket) { if (guest) { socket.end(); return } guest = socket; connected() },
      data(socket, chunk) { if (socket === guest) give(new Uint8Array(chunk)) },
      drain(socket) { if (socket === guest) flush() },
      close(socket) { if (socket === guest) give(null) },
      error(socket) { if (socket === guest) give(null) },
    },
  })
  return {
    connection,
    /** What the runner service bounds: how much one run may send in. */
    write(bytes: Uint8Array) { if (closed || !guest) return; pending.push(bytes); flush() },
    read(): Promise<Uint8Array | null> {
      if (chunks.length) { const chunk = chunks.shift()!; if (chunk) held -= chunk.length; return Promise.resolve(chunk) }
      return closed ? Promise.resolve(null) : new Promise(resolve => waiters.push(resolve))
    },
    /** Stops listening, drops the guest, and ends every read. */
    close() {
      listener.stop(true)
      if (!closed) { closed = true; chunks.length = 0; held = 0 }
      for (const waiter of waiters.splice(0)) waiter(null)
    },
    get overflowed() { return over },
  }
}

export function firecrackerBackend(options: FirecrackerOptions): SandboxBackend {
  return {
    async probe(): Promise<Probe> {
      const out = Bun.spawnSync([options.binary, '--version'], { env: {} })
      if (out.exitCode !== 0) throw new Error('firecracker did not start')
      return { kind: 'firecracker', version: out.stdout.toString().split('\n')[0].trim(), image: options.image, unsafe: false }
    },

    async start(limits: SandboxLimits): Promise<StartedSandbox> {
      const started = Date.now()
      // A short path: a Unix socket's name has little room.
      const dir = mkdtempSync(join(tmpdir(), 'ovfc-'))
      const vsock = join(dir, 'v.sock')
      let dead = false
      const kill = () => {
        if (dead) return
        dead = true
        proc?.kill('SIGKILL')
        channel.close()
        rmSync(dir, { recursive: true, force: true })
      }
      // Firecracker hands a connection the guest opens to port P to the Unix socket `<uds_path>_P`.
      const channel = guestChannel(`${vsock}_${GUEST_PORT}`, () => kill())
      let proc: ReturnType<typeof Bun.spawn> | null = null
      writeFileSync(join(dir, 'vm.json'), JSON.stringify(firecrackerConfig(options, limits, vsock)), { mode: 0o600 })
      proc = Bun.spawn([options.binary, '--no-api', '--config-file', join(dir, 'vm.json')], {
        stdin: 'ignore', stdout: options.consoleLog ? Bun.file(options.consoleLog) : 'ignore', stderr: options.consoleLog ? Bun.file(options.consoleLog) : 'ignore', env: {}, cwd: dir,
      })
      void proc.exited.then(kill)

      let timer: ReturnType<typeof setTimeout> | undefined
      const booted = await Promise.race([
        channel.connection.then(() => true),
        proc.exited.then(() => false),
        new Promise<boolean>(resolve => { timer = setTimeout(() => resolve(false), options.bootMs ?? 8_000) }),
      ])
      clearTimeout(timer)
      if (!booted) { kill(); throw new Error('the microVM did not boot and connect') }

      return {
        write(bytes) { if (!dead) channel.write(bytes) },
        read: channel.read,
        kill,
        async usage() { return { ms: Date.now() - started, peakMemoryBytes: null } },
      }
    },
  }
}

export interface JailOptions {
  /** How the root helper is called: `['sudo', '-n', '/usr/local/libexec/ov-pyjail']`. */
  helper: string[]
  /** How many slots the helper's configuration allows. One run holds one slot. */
  slots: number
  /** Reported by `probe`. */
  version: string
  image: string
  bootMs?: number
}

/**
 * Firecracker inside its jailer. The runner chooses a free slot and asks the helper for three fixed things; it sends
 * no path, limit or option, because the helper takes those only from its root-owned configuration.
 */
export function jailedFirecrackerBackend(options: JailOptions): SandboxBackend {
  const busy = new Set<number>()
  // Never waited for with the service stopped: other runs go on while the helper works.
  const helper = async (verb: string, slot: number) => {
    const proc = Bun.spawn([...options.helper, verb, String(slot)], { env: {}, stdin: 'ignore', stdout: 'pipe', stderr: 'pipe' })
    const [exitCode, stdout, stderr] = await Promise.all([proc.exited, new Response(proc.stdout).text(), new Response(proc.stderr).text()])
    return { exitCode, stdout, stderr }
  }
  /** The slot is free again only once the helper has killed what was in it and removed its chroot. */
  const clearing = new Set<Promise<void>>()
  const release = (slot: number) => {
    const done: Promise<void> = helper('kill', slot).then(() => {}, () => {}).then(() => { busy.delete(slot); clearing.delete(done) })
    clearing.add(done)
    return done
  }

  return {
    async probe(): Promise<Probe> { return { kind: 'firecracker', version: options.version, image: options.image, unsafe: false } },

    async start(_limits: SandboxLimits): Promise<StartedSandbox> {
      const started = Date.now()
      let slot = -1
      for (;;) {
        for (let i = 0; i < options.slots; i++) if (!busy.has(i)) { slot = i; break }
        // A run that just ended may still be clearing its slot: that is waited for, and nothing else is.
        if (slot >= 0 || clearing.size === 0) break
        await Promise.race(clearing)
      }
      if (slot < 0) throw new Error('no free slot')
      busy.add(slot)
      // A slot left behind by a run that died with the runner is cleared before it is used again.
      await helper('kill', slot)
      const prepared = await helper('prepare', slot)
      if (prepared.exitCode !== 0) { busy.delete(slot); throw new Error(`the jail was not prepared: ${prepared.stderr.trim()}`) }
      const dir = prepared.stdout.trim()

      let dead = false
      const kill = () => {
        if (dead) return
        dead = true
        channel.close()
        // The helper kills the slot's cgroup and removes its chroot. The runner cannot signal the jailed process
        // itself: it runs as another user.
        void release(slot)
      }
      const path = join(dir, `v.sock_${GUEST_PORT}`)
      let channel: ReturnType<typeof guestChannel>
      try {
        channel = guestChannel(path, () => kill())
        // The directory passes its group, the slot's user, to the socket. That user may connect; nobody else.
        chmodSync(path, 0o660)
      } catch (error) { void release(slot); throw error }

      // The helper's and the guest console's last words are kept for the operator's log when a start fails. They are
      // read to the end so that a chatty guest never blocks on a full pipe, and they are never sent to a client.
      const proc = Bun.spawn([...options.helper, 'start', String(slot)], { stdin: 'ignore', stdout: 'pipe', stderr: 'pipe', env: {} })
      let tail = ''
      const keep = async (stream: ReadableStream<Uint8Array>) => {
        const decoder = new TextDecoder()
        const reader = stream.getReader()
        for (;;) { const { value, done } = await reader.read(); if (done) break; tail = (tail + decoder.decode(value, { stream: true })).slice(-2000) }
      }
      const drained = Promise.all([keep(proc.stdout), keep(proc.stderr)]).catch(() => {})
      // The helper's process ending says nothing: the jailer moves Firecracker into a new process namespace and
      // exits. The microVM is known alive by its connection, and dead when that closes or a limit passes.

      let timer: ReturnType<typeof setTimeout> | undefined
      const booted = await Promise.race([
        channel.connection.then(() => true),
        new Promise<boolean>(resolve => { timer = setTimeout(() => resolve(false), options.bootMs ?? 8_000) }),
      ])
      clearTimeout(timer)
      if (!booted) {
        kill()
        await Promise.race([drained, Bun.sleep(500)])
        throw new Error(`the jailed microVM did not boot and connect: ${tail.trim().replace(/\s+/g, ' ') || 'no output'}`)
      }

      return {
        write(bytes) { if (!dead) channel.write(bytes) },
        read: channel.read,
        kill,
        async usage() { return { ms: Date.now() - started, peakMemoryBytes: null } },
      }
    },
  }
}
