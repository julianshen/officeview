/**
 * The runner service's contract (sandbox design, "The runner interface" and
 * "What the reference runner refuses"). This file starts nothing. It holds
 * the four operations a sandbox kind must offer, the decision of whether a
 * host may run workbook code at all, and the cap on runs at once.
 *
 * The decision is a pure function of facts gathered about the host, so every
 * refusal is tested without needing the host that would cause it. It fails
 * closed: a fact that could not be read counts against the host.
 */
import type { Sandbox } from './run'

export type SandboxKind = 'firecracker' | 'gvisor' | 'kubernetes' | 'shared-kernel'

/** What a sandbox is held to, by its configuration and not by the code inside it. */
export interface SandboxLimits {
  memoryBytes: number
  vcpus: 1
  processes: number
  scratchBytes: number
}
export const SANDBOX_LIMITS: SandboxLimits = { memoryBytes: 512 * 1024 * 1024, vcpus: 1, processes: 64, scratchBytes: 64 * 1024 * 1024 }

export interface Probe {
  kind: SandboxKind
  /** The sandbox engine's version, as it reports it. */
  version: string
  /** The digest of the runner image the sandbox boots. */
  image: string
  /** True only for `shared-kernel`: results carry a notice and the audit row says so. */
  unsafe: boolean
}

export interface Usage { ms: number; peakMemoryBytes: number | null }

/** One started sandbox. It has no network, and it is never used for a second run. */
export interface StartedSandbox extends Sandbox {
  usage(): Promise<Usage>
}

/** One sandbox kind. A host adds another kind by implementing this, without touching the stream server. */
export interface SandboxBackend {
  probe(): Promise<Probe>
  start(limits: SandboxLimits): Promise<StartedSandbox>
}

/** The oldest gVisor the runner accepts: the first release with the 2026 escape chain fixed. */
export const GVISOR_MINIMUM = 'release-20261130.0'

/** The runner's own settings. Any other `OV_` variable in its environment is a server setting that leaked to it. */
export const RUNNER_SETTINGS = ['OV_PYRUNNER_LISTEN', 'OV_PYRUNNER_IMAGE', 'OV_PYRUNNER_MAX_RUNS', 'OV_PYRUNNER_SERVER_UID', 'OV_PYRUNNER_FIRECRACKER', 'OV_PYRUNNER_KERNEL', 'OV_PYRUNNER_ROOTFS', 'OV_PYRUNNER_JAIL', 'OV_PYRUNNER_NAMESPACE', 'OV_PYRUNNER_RUNTIME_CLASS', 'OV_PYRUNNER_POD_IMAGE', 'OV_PYRUNNER_NODE_POOL', 'OV_PYRUNNER_GVISOR_VERSION'] as const

/** What the runner learned about its host at start. `null` means the fact could not be read. */
export interface HostFacts {
  /** The user the runner runs as. */
  uid: number | null
  /** The stream server's user, when it is on the same machine. */
  serverUid: number | null
  /** The names of the variables in the runner's environment. */
  envNames: string[]
  /** `/dev/kvm` can be opened for reading and writing. */
  kvm: boolean
  firecracker: { version: string } | null
  gvisor: { version: string; directfs: boolean | null; hostNetwork: boolean | null; hostMounts: boolean | null; cgroupsOff: boolean | null } | null
  /** The runner is itself in a privileged container. */
  privileged: boolean | null
  /** The Docker socket is reachable from the runner. */
  dockerSocket: boolean | null
}

export interface RunnerOptions {
  /** `--fallback gvisor`: gVisor may be used when KVM is missing. */
  fallbackGvisor: boolean
  /** `--unsafe-shared-kernel`: a plain container, for development only. */
  unsafeSharedKernel: boolean
  /** `--kubernetes`: every run is a pod of the cluster the runner is in. The host's own sandboxes are not used. */
  kubernetes?: boolean
}

export type Refusal =
  | 'runs-as-root' | 'user-unknown' | 'same-user-as-server' | 'server-settings-in-environment'
  | 'privileged-container' | 'docker-socket' | 'no-sandbox' | 'gvisor-not-chosen' | 'gvisor-too-old'
  | 'gvisor-directfs' | 'gvisor-host-network' | 'gvisor-host-mounts' | 'gvisor-guards-off'

export type HostDecision = { kind: SandboxKind; unsafe: boolean } | { refused: Refusal; detail: string }

/** `release-YYYYMMDD.N` as numbers, or null for anything else: a development build has no place here. */
function gvisorRelease(version: string): [number, number] | null {
  const m = /^release-(\d{8})\.(\d{1,4})$/.exec(version)
  return m ? [Number(m[1]), Number(m[2])] : null
}

export function gvisorIsCurrent(version: string): boolean {
  const have = gvisorRelease(version), need = gvisorRelease(GVISOR_MINIMUM)!
  return have !== null && (have[0] > need[0] || (have[0] === need[0] && have[1] >= need[1]))
}

/**
 * Whether this host may run workbook code, and in which sandbox kind. The checks about the runner itself come first
 * and no flag lifts them: they are the second boundary, and it must hold even in development.
 */
export function decideHost(host: HostFacts, options: RunnerOptions): HostDecision {
  const no = (refused: Refusal, detail: string): HostDecision => ({ refused, detail })
  if (host.uid === null) return no('user-unknown', 'the runner could not tell which user it runs as')
  if (host.uid === 0) return no('runs-as-root', 'the runner must not run as root')
  if (host.serverUid !== null && host.serverUid === host.uid) return no('same-user-as-server', 'the runner must not run as the stream server\'s user')
  const leaked = host.envNames.filter(name => name.startsWith('OV_') && !(RUNNER_SETTINGS as readonly string[]).includes(name))
  if (leaked.length) return no('server-settings-in-environment', `the runner's environment holds ${leaked.sort().join(', ')}`)
  if (host.privileged !== false) return no('privileged-container', host.privileged ? 'the runner is in a privileged container' : 'the runner could not tell whether it is privileged')
  if (host.dockerSocket !== false) return no('docker-socket', host.dockerSocket ? 'the Docker socket is reachable from the runner' : 'the runner could not tell whether the Docker socket is reachable')

  // On a cluster the sandbox is the cluster's to give. Whether it gives a real one is `decideCluster`'s question.
  if (options.kubernetes) return { kind: 'kubernetes', unsafe: false }
  if (host.kvm && host.firecracker) return { kind: 'firecracker', unsafe: false }
  if (host.gvisor) {
    // A flag for development never outranks a real sandbox, and never excuses a weakened one.
    if (!options.fallbackGvisor) return options.unsafeSharedKernel ? { kind: 'shared-kernel', unsafe: true } : no('gvisor-not-chosen', 'KVM is not usable, and gVisor is allowed only with --fallback gvisor')
    const g = host.gvisor
    if (!gvisorIsCurrent(g.version)) return no('gvisor-too-old', `gVisor ${g.version} is older than ${GVISOR_MINIMUM}, or is not a release`)
    if (g.directfs !== false) return no('gvisor-directfs', 'gVisor would run with DirectFS on')
    if (g.hostNetwork !== false) return no('gvisor-host-network', 'gVisor would run with host networking')
    if (g.hostMounts !== false) return no('gvisor-host-mounts', 'a host directory would be shared into the sandbox')
    if (g.cgroupsOff !== false) return no('gvisor-guards-off', 'gVisor would run without its device filter or its resource limits')
    return { kind: 'gvisor', unsafe: false }
  }
  if (options.unsafeSharedKernel) return { kind: 'shared-kernel', unsafe: true }
  return no('no-sandbox', host.kvm ? 'KVM is usable but Firecracker was not found' : '/dev/kvm is not usable and no other sandbox is present')
}

/**
 * The cap on runs at once. A run over the cap is turned away at once and not queued: the stream server shows saved
 * results, and a sandbox is never kept waiting with a workbook's data in it.
 */
export class RunGate {
  private running = 0
  constructor(private readonly max = 2) { if (!Number.isInteger(max) || max < 1) throw new RangeError('max runs') }
  /** A release function, or null when the runner is full. The release works once. */
  enter(): (() => void) | null {
    if (this.running >= this.max) return null
    this.running++
    let held = true
    return () => { if (held) { held = false; this.running-- } }
  }
  get busy(): number { return this.running }
}
