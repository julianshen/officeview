import { describe, expect, test } from 'bun:test'
import { decideHost, gvisorIsCurrent, type HostFacts, RunGate, type RunnerOptions } from '../src/python/runner'

const GOOD_GVISOR = { version: 'release-20261130.0', directfs: false, hostNetwork: false, hostMounts: false, cgroupsOff: false }
const host = (over: Partial<HostFacts> = {}): HostFacts => ({ uid: 990, serverUid: 991, envNames: ['PATH', 'OV_PYRUNNER_LISTEN'], kvm: true, firecracker: { version: '1.16.0' }, gvisor: null, privileged: false, dockerSocket: false, ...over })
const PLAIN: RunnerOptions = { fallbackGvisor: false, unsafeSharedKernel: false }
const FALLBACK: RunnerOptions = { fallbackGvisor: true, unsafeSharedKernel: false }
const UNSAFE: RunnerOptions = { fallbackGvisor: false, unsafeSharedKernel: true }
const BOTH: RunnerOptions = { fallbackGvisor: true, unsafeSharedKernel: true }
const refused = (facts: HostFacts, options = PLAIN) => { const d = decideHost(facts, options); return 'refused' in d ? d.refused : `runs:${d.kind}` }

describe('which hosts may run workbook code', () => {
  test('a microVM where KVM and Firecracker are present', () => {
    expect(decideHost(host(), PLAIN)).toEqual({ kind: 'firecracker', unsafe: false })
    // Present gVisor and any flag change nothing: the stronger sandbox is used.
    expect(decideHost(host({ gvisor: GOOD_GVISOR }), BOTH)).toEqual({ kind: 'firecracker', unsafe: false })
  })

  test('the runner itself: no flag lifts these', () => {
    for (const options of [PLAIN, FALLBACK, UNSAFE, BOTH]) {
      expect(refused(host({ uid: 0 }), options)).toBe('runs-as-root')
      expect(refused(host({ uid: null }), options)).toBe('user-unknown')
      expect(refused(host({ uid: 991 }), options)).toBe('same-user-as-server')
      expect(refused(host({ envNames: ['OV_KEYS', 'OV_PYRUNNER_IMAGE', 'OV_AUDIT_DIR'] }), options)).toBe('server-settings-in-environment')
      expect(refused(host({ privileged: true }), options)).toBe('privileged-container')
      expect(refused(host({ privileged: null }), options)).toBe('privileged-container')
      expect(refused(host({ dockerSocket: true }), options)).toBe('docker-socket')
      expect(refused(host({ dockerSocket: null }), options)).toBe('docker-socket')
    }
    const leak = decideHost(host({ envNames: ['OV_KEYS', 'OV_AUDIT_DIR'] }), PLAIN)
    // The message names the variables, never their values: the facts hold no values at all.
    expect(leak).toEqual({ refused: 'server-settings-in-environment', detail: 'the runner\'s environment holds OV_AUDIT_DIR, OV_KEYS' })
    // The server on another machine: there is no user to compare.
    expect(refused(host({ serverUid: null }))).toBe('runs:firecracker')
  })

  test('no KVM: nothing runs unless gVisor was chosen', () => {
    const noKvm = { kvm: false }
    expect(refused(host(noKvm))).toBe('no-sandbox')
    expect(refused(host({ firecracker: null }))).toBe('no-sandbox')
    expect(refused(host({ ...noKvm, gvisor: GOOD_GVISOR }))).toBe('gvisor-not-chosen')
    expect(refused(host({ ...noKvm, gvisor: GOOD_GVISOR }), FALLBACK)).toBe('runs:gvisor')
    expect(refused(host(noKvm), FALLBACK)).toBe('no-sandbox')
  })

  test('gVisor: old, weakened or unreadable is refused', () => {
    const g = (over: object) => host({ kvm: false, gvisor: { ...GOOD_GVISOR, ...over } })
    expect(refused(g({ version: 'release-20261109.0' }), FALLBACK)).toBe('gvisor-too-old')
    expect(refused(g({ version: 'VERSION_MISSING' }), FALLBACK)).toBe('gvisor-too-old')
    expect(refused(g({ directfs: true }), FALLBACK)).toBe('gvisor-directfs')
    expect(refused(g({ directfs: null }), FALLBACK)).toBe('gvisor-directfs')
    expect(refused(g({ hostNetwork: true }), FALLBACK)).toBe('gvisor-host-network')
    expect(refused(g({ hostMounts: true }), FALLBACK)).toBe('gvisor-host-mounts')
    expect(refused(g({ cgroupsOff: true }), FALLBACK)).toBe('gvisor-guards-off')
    // The development flag does not turn a refused gVisor into a plain container.
    expect(refused(g({ directfs: true }), BOTH)).toBe('gvisor-directfs')
    expect(refused(g({ version: 'release-20261019.0' }), BOTH)).toBe('gvisor-too-old')
  })

  test('the development flag is marked unsafe', () => {
    expect(decideHost(host({ kvm: false }), UNSAFE)).toEqual({ kind: 'shared-kernel', unsafe: true })
    expect(decideHost(host({ kvm: false, gvisor: GOOD_GVISOR }), UNSAFE)).toEqual({ kind: 'shared-kernel', unsafe: true })
  })

  test('gVisor releases compare by date, then by number', () => {
    expect(gvisorIsCurrent('release-20261130.0')).toBe(true)
    expect(gvisorIsCurrent('release-20261130.1')).toBe(true)
    expect(gvisorIsCurrent('release-20270104.0')).toBe(true)
    expect(gvisorIsCurrent('release-20261129.9')).toBe(false)
    for (const odd of ['', '20261130.0', 'release-20261130', 'release-20261130.0-dirty', 'release-99999999.0x']) expect(gvisorIsCurrent(odd)).toBe(false)
  })
})

describe('runs at once', () => {
  test('a run over the cap is turned away, and a release works once', () => {
    const gate = new RunGate(2)
    const a = gate.enter(), b = gate.enter()
    expect(a && b).toBeTruthy()
    expect(gate.enter()).toBeNull()
    a!(); a!()
    expect(gate.busy).toBe(1)
    expect(gate.enter()).toBeTruthy()
    expect(gate.enter()).toBeNull()
    expect(() => new RunGate(0)).toThrow()
  })
})
