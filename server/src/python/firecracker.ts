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
 * Not yet here: the jailer (chroot, cgroups and a dropped user around the
 * Firecracker process itself), and peak memory in `usage`.
 */
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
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
      const chunks: Array<Uint8Array | null> = [], waiters: Array<(chunk: Uint8Array | null) => void> = []
      const give = (chunk: Uint8Array | null) => { const waiter = waiters.shift(); if (waiter) waiter(chunk); else chunks.push(chunk) }
      let guest: import('bun').Socket | null = null
      let connected!: () => void
      const connection = new Promise<void>(resolve => { connected = resolve })
      let dead = false
      // What the guest has not taken yet. The runner service bounds how much one run may send in.
      const pending: Uint8Array[] = []
      const flush = () => {
        while (guest && pending.length) {
          const wrote = guest.write(pending[0])
          if (wrote < 0) return
          if (wrote < pending[0].length) { pending[0] = pending[0].subarray(wrote); return }
          pending.shift()
        }
      }

      // Firecracker hands a connection the guest opens to port P to the Unix socket `<uds_path>_P`.
      const listener = Bun.listen({
        unix: `${vsock}_${GUEST_PORT}`,
        socket: {
          open(socket) { if (guest) { socket.end(); return } guest = socket; connected() },
          data(socket, chunk) { if (socket === guest) give(new Uint8Array(chunk)) },
          drain(socket) { if (socket === guest) flush() },
          close(socket) { if (socket === guest) give(null) },
          error(socket) { if (socket === guest) give(null) },
        },
      })
      writeFileSync(join(dir, 'vm.json'), JSON.stringify(firecrackerConfig(options, limits, vsock)), { mode: 0o600 })
      const proc = Bun.spawn([options.binary, '--no-api', '--config-file', join(dir, 'vm.json')], {
        stdin: 'ignore', stdout: options.consoleLog ? Bun.file(options.consoleLog) : 'ignore', stderr: options.consoleLog ? Bun.file(options.consoleLog) : 'ignore', env: {}, cwd: dir,
      })
      const kill = () => {
        if (dead) return
        dead = true
        proc.kill('SIGKILL')
        listener.stop(true)
        give(null)
        rmSync(dir, { recursive: true, force: true })
      }
      void proc.exited.then(kill)

      let timer: ReturnType<typeof setTimeout> | undefined
      const booted = await Promise.race([
        connection.then(() => true),
        proc.exited.then(() => false),
        new Promise<boolean>(resolve => { timer = setTimeout(() => resolve(false), options.bootMs ?? 8_000) }),
      ])
      clearTimeout(timer)
      if (!booted) { kill(); throw new Error('the microVM did not boot and connect') }

      return {
        write(bytes) {
          if (dead || !guest) return
          pending.push(bytes)
          flush()
        },
        read() { return chunks.length ? Promise.resolve(chunks.shift()!) : dead ? Promise.resolve(null) : new Promise(resolve => waiters.push(resolve)) },
        kill,
        async usage() { return { ms: Date.now() - started, peakMemoryBytes: null } },
      }
    },
  }
}
