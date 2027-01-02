/**
 * `ov-pyrunner`, the runner service (sandbox design, "Architecture"). It is
 * a separate program from the stream server, run as its own user with no
 * secrets, and it is the only thing that ever starts a sandbox.
 *
 * It listens on a Unix socket. One connection is one run: the service
 * answers with one frame about itself, then carries bytes between the
 * connection and a fresh sandbox until either side ends, and destroys the
 * sandbox on every way out. It never reads the frames it carries: the
 * stream server decodes them, and treats them as hostile.
 *
 * It holds three sandbox kinds: the Firecracker microVM, used wherever KVM
 * and Firecracker are present; a pod per run under a sandboxed RuntimeClass,
 * with `--kubernetes`; and the plain child process behind
 * `--unsafe-shared-kernel`, which is for development and is no isolation.
 */
import { createHash } from 'node:crypto'
import { accessSync, chmodSync, constants, createReadStream, existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { firecrackerBackend, jailedFirecrackerBackend } from './firecracker'
import { clusterSettings, decideCluster, gatherClusterFacts, inClusterAccess, kubeApi, kubernetesBackend, sweepSandboxPods } from './kubernetes'
import { decideHost, type HostFacts, type Probe, RunGate, type RunnerOptions, SANDBOX_LIMITS, type SandboxBackend, type SandboxLimits, type StartedSandbox } from './runner'

const encoder = new TextEncoder()

/** The service's own first frame on a connection: what will run the code, or why nothing will. */
export type RunnerGreeting = ({ step: 'runner' } & Probe) | { step: 'runner'; refused: 'busy' | 'start-failed' }

export function greetingFrame(greeting: RunnerGreeting): Uint8Array {
  const body = encoder.encode(JSON.stringify(greeting))
  const out = new Uint8Array(4 + body.length)
  new DataView(out.buffer).setUint32(0, body.length)
  out.set(body, 4)
  return out
}

/** The Python side as a plain child process with an empty environment. No isolation: development only. */
export function sharedKernelBackend(python = 'python3', script = join(import.meta.dir, '..', '..', 'python', 'ovpy', 'runner.py')): SandboxBackend {
  return {
    async probe() {
      const out = Bun.spawnSync([python, '-I', '-c', 'import platform; print(platform.python_version())'], { env: {} })
      if (out.exitCode !== 0) throw new Error(`${python} did not start`)
      return { kind: 'shared-kernel', version: out.stdout.toString().trim(), image: 'none', unsafe: true }
    },
    async start(_limits: SandboxLimits): Promise<StartedSandbox> {
      const started = Date.now()
      const proc = Bun.spawn([python, '-I', script], { stdin: 'pipe', stdout: 'pipe', stderr: 'ignore', env: {}, cwd: '/' })
      const reader = proc.stdout.getReader()
      return {
        write(bytes) { proc.stdin.write(bytes); proc.stdin.flush() },
        async read() { const { value, done } = await reader.read(); return done ? null : value },
        kill() { proc.kill('SIGKILL') },
        async usage() { return { ms: Date.now() - started, peakMemoryBytes: null } },
      }
    },
  }
}

/** Reads what `decideHost` needs. A fact that cannot be read stays null, which counts against the host. */
export function gatherHostFacts(env: Record<string, string | undefined> = process.env): HostFacts {
  const serverUid = env.OV_PYRUNNER_SERVER_UID
  let kvm = false
  try { accessSync('/dev/kvm', constants.R_OK | constants.W_OK); kvm = true } catch { /* not usable */ }
  let privileged: boolean | null = null
  try {
    const caps = /^CapEff:\s*([0-9a-f]+)$/m.exec(readFileSync('/proc/self/status', 'utf8'))
    // CAP_SYS_ADMIN is bit 21. A privileged container holds it; an ordinary service user does not.
    if (caps) privileged = (BigInt(`0x${caps[1]}`) & (1n << 21n)) !== 0n
  } catch { /* unreadable */ }
  let dockerSocket: boolean | null = null
  // Reachable means this user can open it: a socket that exists but refuses the runner gives it nothing.
  const usable = (path: string) => { try { accessSync(path, constants.R_OK | constants.W_OK); return true } catch { return false } }
  try { dockerSocket = ['/var/run/docker.sock', '/run/docker.sock'].some(path => existsSync(path) && usable(path)) } catch { /* unreadable */ }
  const version = (command: string[]) => { try { const out = Bun.spawnSync(command, { env: {} }); return out.exitCode === 0 ? out.stdout.toString().trim() : null } catch { return null } }
  const firecracker = version([env.OV_PYRUNNER_FIRECRACKER ?? 'firecracker', '--version'])
  const gvisor = version(['runsc', '--version'])
  return {
    uid: typeof process.getuid === 'function' ? process.getuid() : null,
    serverUid: serverUid !== undefined && /^\d+$/.test(serverUid) ? Number(serverUid) : null,
    envNames: Object.keys(env),
    kvm,
    firecracker: firecracker ? { version: firecracker.split('\n')[0] } : null,
    // How gVisor would be started is the gVisor backend's to say. There is none in this build, so nothing is known.
    gvisor: gvisor ? { version: /release-\d{8}\.\d+/.exec(gvisor)?.[0] ?? gvisor.split('\n')[0], directfs: null, hostNetwork: null, hostMounts: null, cgroupsOff: null } : null,
    privileged,
    dockerSocket,
  }
}

export interface ServeOptions {
  /** The Unix socket path. */
  listen: string
  backend: SandboxBackend
  probe: Probe
  maxRuns?: number
  limits?: SandboxLimits
  /** No connection lives longer than this, whatever either side does. */
  lifetimeMs?: number
  /** The most bytes one run may send into its sandbox. */
  inputMaxBytes?: number
}

interface Run { sandbox: StartedSandbox | null; release: () => void; timer: ReturnType<typeof setTimeout>; received: number; queue: Uint8Array[]; over: boolean; drained: (() => void) | null }

/** Starts the listener. One connection is one run in one fresh sandbox. */
export function serve(options: ServeOptions): { stop(): void; busy(): number } {
  const gate = new RunGate(options.maxRuns ?? 2)
  const limits = options.limits ?? SANDBOX_LIMITS
  const lifetime = options.lifetimeMs ?? 45_000, inputMax = options.inputMaxBytes ?? 16 * 1024 * 1024
  type Conn = import('bun').Socket<{ run: Run | null }>

  const end = (socket: Conn) => {
    const run = socket.data.run
    if (!run || run.over) return
    run.over = true
    run.drained?.()
    clearTimeout(run.timer)
    run.sandbox?.kill()
    run.release()
    socket.end()
  }

  const server = Bun.listen<{ run: Run | null }>({
    unix: options.listen,
    socket: {
      open(socket) {
        socket.data = { run: null }
        const release = gate.enter()
        if (!release) {
          // The refusal is sent, and the close follows a moment later: closed in the same instant as it opened, a
          // connection can reach the client as a reset with the refusal lost.
          socket.write(greetingFrame({ step: 'runner', refused: 'busy' }))
          setTimeout(() => socket.end(), 100)
          return
        }
        const run: Run = { sandbox: null, release, timer: setTimeout(() => end(socket), lifetime), received: 0, queue: [], over: false, drained: null }
        socket.data.run = run
        options.backend.start(limits).then(async sandbox => {
          if (run.over) { sandbox.kill(); return }
          run.sandbox = sandbox
          socket.write(greetingFrame({ step: 'runner', ...options.probe }))
          for (const chunk of run.queue.splice(0)) await sandbox.write(chunk)
          for (;;) {
            const chunk = await sandbox.read()
            if (chunk === null || run.over) break
            // A slow connection holds the sandbox's output back; it is not buffered without limit. The lifetime
            // limit still ends a connection that never drains.
            for (let sent = 0; sent < chunk.length && !run.over;) {
              const wrote = socket.write(chunk.subarray(sent))
              if (wrote < 0) { run.over || end(socket); break }
              sent += wrote
              if (sent < chunk.length) await new Promise<void>(resolve => { run.drained = resolve })
            }
            if (run.over) break
          }
          end(socket)
        }).catch(error => {
          // For the operator's log only. The client learns that the start failed, not why.
          console.error(`ov-pyrunner: a sandbox did not start: ${error instanceof Error ? error.message : error}`)
          if (!run.over) socket.write(greetingFrame({ step: 'runner', refused: 'start-failed' }))
          end(socket)
        })
      },
      data(socket, chunk) {
        const run = socket.data.run
        if (!run || run.over) return
        run.received += chunk.length
        if (run.received > inputMax) { end(socket); return }
        const copy = new Uint8Array(chunk)
        if (run.sandbox) { try { void run.sandbox.write(copy) } catch { end(socket) } } else run.queue.push(copy)
      },
      drain(socket) { const run = socket.data.run, go = run?.drained; if (run && go) { run.drained = null; go() } },
      close(socket) { end(socket) },
      error(socket) { end(socket) },
    },
  })
  // Whoever can connect can run code in a sandbox and spend the machine's time, so the socket is for its owner and
  // its group only. The stream server's user is put in that group; nobody else is.
  chmodSync(options.listen, 0o660)
  return { stop() { server.stop(true) }, busy: () => gate.busy }
}

function sha256(path: string): Promise<string> {
  return new Promise((resolve, reject) => {
    const hash = createHash('sha256')
    createReadStream(path).on('data', chunk => hash.update(chunk)).on('end', () => resolve(hash.digest('hex'))).on('error', reject)
  })
}

/** The process exit code for a host that is refused: "configuration error", so a supervisor does not restart it in a loop. */
export const EXIT_REFUSED = 78

export async function main(argv: string[], env: Record<string, string | undefined> = process.env): Promise<number> {
  const options: RunnerOptions & { withoutJailer: boolean } = { fallbackGvisor: false, unsafeSharedKernel: false, withoutJailer: false }
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--unsafe-shared-kernel') options.unsafeSharedKernel = true
    else if (argv[i] === '--without-jailer') options.withoutJailer = true
    else if (argv[i] === '--kubernetes') options.kubernetes = true
    else if (argv[i] === '--fallback' && argv[i + 1] === 'gvisor') { options.fallbackGvisor = true; i++ }
    else { console.error(`ov-pyrunner: unknown argument ${argv[i]}`); return EXIT_REFUSED }
  }
  // A cluster gives a sandbox or the runner does not start: no flag trades it for something weaker.
  if (options.kubernetes && (options.unsafeSharedKernel || options.fallbackGvisor || options.withoutJailer)) { console.error('ov-pyrunner: --kubernetes takes no other sandbox flag'); return EXIT_REFUSED }
  const listen = env.OV_PYRUNNER_LISTEN
  if (!listen || !listen.startsWith('/')) { console.error('ov-pyrunner: OV_PYRUNNER_LISTEN must be the absolute path of a Unix socket'); return EXIT_REFUSED }
  const maxRuns = env.OV_PYRUNNER_MAX_RUNS === undefined ? 2 : Number(env.OV_PYRUNNER_MAX_RUNS)
  if (!Number.isInteger(maxRuns) || maxRuns < 1 || maxRuns > 64) { console.error('ov-pyrunner: OV_PYRUNNER_MAX_RUNS must be a whole number from 1 to 64'); return EXIT_REFUSED }
  const decision = decideHost(gatherHostFacts(env), options)
  if ('refused' in decision) { console.error(`ov-pyrunner: refusing to start (${decision.refused}): ${decision.detail}`); return EXIT_REFUSED }
  let backend: SandboxBackend
  if (decision.kind === 'firecracker') {
    const rootfs = env.OV_PYRUNNER_ROOTFS, jail = env.OV_PYRUNNER_JAIL
    if (!rootfs || !rootfs.startsWith('/') || !existsSync(rootfs)) { console.error('ov-pyrunner: refusing to start: OV_PYRUNNER_ROOTFS must be the absolute path of an existing file'); return EXIT_REFUSED }
    const image = `sha256:${await sha256(rootfs)}`
    if (jail) {
      // The deployment's way: the root helper puts each microVM in a chroot, a cgroup and a user of its own.
      if (!jail.startsWith('/') || !existsSync(jail)) { console.error('ov-pyrunner: refusing to start: OV_PYRUNNER_JAIL must be the absolute path of the ov-pyjail helper'); return EXIT_REFUSED }
      const version = gatherHostFacts(env).firecracker?.version ?? 'unknown'
      backend = jailedFirecrackerBackend({ helper: ['/usr/bin/sudo', '-n', jail], slots: maxRuns, version, image })
    } else if (options.withoutJailer) {
      const kernel = env.OV_PYRUNNER_KERNEL
      if (!kernel || !kernel.startsWith('/') || !existsSync(kernel)) { console.error('ov-pyrunner: refusing to start: OV_PYRUNNER_KERNEL must be the absolute path of an existing file'); return EXIT_REFUSED }
      console.error('ov-pyrunner: --without-jailer: Firecracker runs as this user with no chroot or cgroup around it. Development only.')
      backend = firecrackerBackend({ binary: env.OV_PYRUNNER_FIRECRACKER ?? 'firecracker', kernel, rootfs, image })
    } else { console.error('ov-pyrunner: refusing to start: OV_PYRUNNER_JAIL must name the ov-pyjail helper, so that Firecracker runs inside its jailer'); return EXIT_REFUSED }
  } else if (decision.kind === 'kubernetes') {
    const settings = clusterSettings(env)
    if ('refused' in settings) { console.error(`ov-pyrunner: refusing to start (${settings.refused}): ${settings.detail}`); return EXIT_REFUSED }
    const access = inClusterAccess(env)
    if (!access) { console.error('ov-pyrunner: refusing to start: --kubernetes needs the runner to be in a pod with a service account'); return EXIT_REFUSED }
    const api = kubeApi(access)
    const facts = await gatherClusterFacts(api, settings)
    const cluster = decideCluster(settings, facts)
    if ('refused' in cluster) { console.error(`ov-pyrunner: refusing to start (${cluster.refused}): ${cluster.detail}`); return EXIT_REFUSED }
    // Pods an earlier runner left behind hold nothing this one needs.
    await sweepSandboxPods(api, settings)
    backend = kubernetesBackend({ api, settings, handler: cluster.handler, version: facts.version })
  } else if (decision.kind === 'shared-kernel') backend = sharedKernelBackend()
  else { console.error(`ov-pyrunner: refusing to start: this host would use ${decision.kind}, and that sandbox kind is not in this build yet`); return EXIT_REFUSED }
  let probe: Probe
  try { probe = await backend.probe() } catch (error) { console.error(`ov-pyrunner: refusing to start: ${error instanceof Error ? error.message : error}`); return EXIT_REFUSED }
  if (probe.unsafe) console.error('ov-pyrunner: UNSAFE: --unsafe-shared-kernel runs workbook code with no isolation. Development only.')
  serve({ listen, backend, probe, maxRuns })
  console.error(`ov-pyrunner: listening on ${listen} (${probe.kind} ${probe.version})`)
  return -1
}

if (import.meta.main) { const code = await main(process.argv.slice(2)); if (code >= 0) process.exit(code) }
