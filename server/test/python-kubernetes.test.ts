/**
 * The Kubernetes backend of the runner service: which clusters are refused, what a run's pod is, and the backend's
 * conversation with the API server, held here with a stand-in. The sandbox itself is tested on a real cluster, in
 * python-kubernetes-escape.test.ts.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { clusterSettings, decideCluster, deniesAll, gatherClusterFacts, kubeApi, kubernetesBackend, podManifest, sandboxFamily, sweepSandboxPods, type ClusterFacts, type ClusterSettings } from '../src/python/kubernetes'
import { EXIT_REFUSED, main } from '../src/python/pyrunner'
import { PythonRun } from '../src/python/run'
import { decideHost, GVISOR_MINIMUM, SANDBOX_LIMITS } from '../src/python/runner'
import { standIn, type StandIn } from './python-kube-standin'

const IMAGE = `registry.example/officeview/python-sandbox@sha256:${'ab'.repeat(32)}`
const ENV = { OV_PYRUNNER_NAMESPACE: 'sandboxes', OV_PYRUNNER_RUNTIME_CLASS: 'kata', OV_PYRUNNER_POD_IMAGE: IMAGE, OV_PYRUNNER_NODE_POOL: 'officeview.dev/sandbox=python', HOSTNAME: 'officeview-0' }
const SETTINGS = clusterSettings(ENV) as ClusterSettings
const DENY = { podSelector: { matchLabels: { 'officeview.dev/python-sandbox': '1' } }, policyTypes: ['Ingress', 'Egress'] }
const GOOD: ClusterFacts = { handler: 'kata-qemu', policies: [DENY], readsSecrets: false, podsElsewhere: false, podSecurity: 'restricted', pool: [{ tainted: true, runtime: 'containerd://2.1.0' }], version: 'v1.35.0' }
const refusal = (facts: Partial<ClusterFacts>, settings: ClusterSettings = SETTINGS) => { const out = decideCluster(settings, { ...GOOD, ...facts }); return 'refused' in out ? out.refused : out }

describe('the runner\'s cluster settings', () => {
  test('all four are read, and the runner\'s own pod is the owner of what it makes', () => {
    expect(SETTINGS).toEqual({ namespace: 'sandboxes', runtimeClass: 'kata', image: IMAGE, pool: { key: 'officeview.dev/sandbox', value: 'python' }, owner: 'officeview-0' })
  })

  test('nothing is guessed: a missing setting refuses the start', () => {
    const without = (name: string) => { const env: Record<string, string> = { ...ENV }; delete env[name]; return (clusterSettings(env) as { refused: string }).refused }
    expect(without('OV_PYRUNNER_NAMESPACE')).toBe('namespace-missing')
    expect(without('OV_PYRUNNER_RUNTIME_CLASS')).toBe('runtime-class-missing')
    expect(without('OV_PYRUNNER_POD_IMAGE')).toBe('image-not-pinned')
    expect(without('OV_PYRUNNER_NODE_POOL')).toBe('node-pool-missing')
  })

  test('an image named by tag is refused: a tag can be moved', () => {
    for (const image of ['officeview/python-sandbox:latest', 'officeview/python-sandbox', 'officeview/python-sandbox@sha256:abc', `x@sha256:${'AB'.repeat(32)}`]) {
      expect(clusterSettings({ ...ENV, OV_PYRUNNER_POD_IMAGE: image })).toMatchObject({ refused: 'image-not-pinned' })
    }
  })

  test('a name that could change the request it is put in is refused', () => {
    expect(clusterSettings({ ...ENV, OV_PYRUNNER_NAMESPACE: 'a/pods/b' })).toMatchObject({ refused: 'bad-name' })
    expect(clusterSettings({ ...ENV, OV_PYRUNNER_NAMESPACE: 'a?x=1' })).toMatchObject({ refused: 'bad-name' })
    expect(clusterSettings({ ...ENV, OV_PYRUNNER_RUNTIME_CLASS: '../nodes' })).toMatchObject({ refused: 'bad-name' })
    expect(clusterSettings({ ...ENV, OV_PYRUNNER_NODE_POOL: 'pool=a,b=c' })).toMatchObject({ refused: 'bad-name' })
    expect(clusterSettings({ ...ENV, OV_PYRUNNER_NODE_POOL: 'pool' })).toMatchObject({ refused: 'node-pool-missing' })
    // A hostname that is no label value makes no owner label; it does not refuse the start.
    expect(clusterSettings({ ...ENV, HOSTNAME: 'a,b' })).not.toHaveProperty('owner')
  })
})

describe('which clusters may run workbook code', () => {
  test('a Kata RuntimeClass on a cluster that holds the pods in is accepted', () => {
    expect(decideCluster(SETTINGS, GOOD)).toEqual({ handler: 'kata-qemu', family: 'kata' })
  })

  test('a gVisor RuntimeClass is accepted only with a declared, current release', () => {
    expect(refusal({ handler: 'runsc' })).toBe('gvisor-version-unknown')
    expect(refusal({ handler: 'runsc' }, { ...SETTINGS, gvisorVersion: 'release-20250101.0' })).toBe('gvisor-too-old')
    expect(refusal({ handler: 'runsc' }, { ...SETTINGS, gvisorVersion: 'latest' })).toBe('gvisor-too-old')
    expect(refusal({ handler: 'runsc' }, { ...SETTINGS, gvisorVersion: GVISOR_MINIMUM })).toEqual({ handler: 'runsc', family: 'gvisor' })
    expect(refusal({ handler: 'gvisor' }, { ...SETTINGS, gvisorVersion: GVISOR_MINIMUM })).toEqual({ handler: 'gvisor', family: 'gvisor' })
  })

  test('the RuntimeClass is missing, or could not be read', () => {
    expect(refusal({ handler: 'absent' })).toBe('runtime-class-absent')
    expect(refusal({ handler: null })).toBe('runtime-class-unreadable')
  })

  test('an ordinary shared-kernel runtime is refused, and so is a handler nobody here knows', () => {
    for (const handler of ['runc', 'crun', 'nvidia', 'youki', 'kata.evil', 'xkata', 'runsc2', 'KATA', '']) expect(refusal({ handler })).toBe('runtime-class-not-sandboxed')
    expect(sandboxFamily('kata')).toBe('kata')
    expect(sandboxFamily('kata-fc')).toBe('kata')
    expect(sandboxFamily('kata-clh')).toBe('kata')
  })

  test('the runner may read Secrets, or could not tell', () => {
    expect(refusal({ readsSecrets: true })).toBe('runner-reads-secrets')
    expect(refusal({ readsSecrets: null })).toBe('runner-reads-secrets')
  })

  test('the runner may make pods outside its namespace, or could not tell', () => {
    expect(refusal({ podsElsewhere: true })).toBe('runner-rights-too-wide')
    expect(refusal({ podsElsewhere: null })).toBe('runner-rights-too-wide')
  })

  test('the namespace does not hold pods to the restricted standard', () => {
    expect(refusal({ podSecurity: '' })).toBe('namespace-not-restricted')
    expect(refusal({ podSecurity: 'baseline' })).toBe('namespace-not-restricted')
    expect(refusal({ podSecurity: 'privileged' })).toBe('namespace-not-restricted')
    expect(refusal({ podSecurity: null })).toBe('namespace-unreadable')
  })

  test('there is no node pool for sandboxes, or other pods may land on it', () => {
    expect(refusal({ pool: null })).toBe('node-pool-unreadable')
    expect(refusal({ pool: [] })).toBe('node-pool-empty')
    expect(refusal({ pool: [{ tainted: true, runtime: '' }, { tainted: false, runtime: '' }] })).toBe('node-pool-not-tainted')
  })

  test('no policy denies the sandbox pods all traffic', () => {
    expect(refusal({ policies: null })).toBe('network-policy-unreadable')
    expect(refusal({ policies: [] })).toBe('network-policy-missing')
    expect(deniesAll(DENY)).toBe(true)
    expect(deniesAll({ podSelector: {}, policyTypes: ['Ingress', 'Egress'] })).toBe(true)
    expect(deniesAll({ ...DENY, policyTypes: ['Ingress'] })).toBe(false)
    expect(deniesAll({ ...DENY, policyTypes: ['Egress'] })).toBe(false)
    expect(deniesAll({ ...DENY, egress: [{ to: [{ ipBlock: { cidr: '10.0.0.0/8' } }] }] })).toBe(false)
    expect(deniesAll({ ...DENY, ingress: [{}] })).toBe(false)
    expect(deniesAll({ podSelector: { matchLabels: { app: 'other' } }, policyTypes: ['Ingress', 'Egress'] })).toBe(false)
    expect(deniesAll({ podSelector: { matchLabels: { 'officeview.dev/python-sandbox': '1', tier: 'x' } }, policyTypes: ['Ingress', 'Egress'] })).toBe(false)
    expect(deniesAll({ podSelector: { matchExpressions: [{ key: 'x', operator: 'Exists' }] }, policyTypes: ['Ingress', 'Egress'] })).toBe(false)
    expect(deniesAll({})).toBe(false)
  })

  test('the checks about the runner itself still come first on a cluster', () => {
    const host = { uid: 1000, serverUid: null, envNames: Object.keys(ENV), kvm: false, firecracker: null, gvisor: null, privileged: false, dockerSocket: false }
    const options = { fallbackGvisor: false, unsafeSharedKernel: false, kubernetes: true }
    expect(decideHost(host, options)).toEqual({ kind: 'kubernetes', unsafe: false })
    expect(decideHost({ ...host, uid: 0 }, options)).toMatchObject({ refused: 'runs-as-root' })
    expect(decideHost({ ...host, privileged: true }, options)).toMatchObject({ refused: 'privileged-container' })
    expect(decideHost({ ...host, envNames: [...host.envNames, 'OV_SIGNING_KEYS'] }, options)).toMatchObject({ refused: 'server-settings-in-environment' })
    // KVM on the runner's own node changes nothing: on a cluster, runs are pods.
    expect(decideHost({ ...host, kvm: true, firecracker: { version: 'v1' } }, options)).toEqual({ kind: 'kubernetes', unsafe: false })
  })
})

describe('the pod of a run', () => {
  const pod = podManifest(SETTINGS, SANDBOX_LIMITS) as any, spec = pod.spec, box = spec.containers[0]

  test('it runs under the sandboxed RuntimeClass, on the sandbox pool, once', () => {
    expect(pod.metadata).toEqual({ generateName: 'ovpy-', namespace: 'sandboxes', labels: { 'officeview.dev/python-sandbox': '1', 'officeview.dev/python-runner': 'officeview-0' } })
    expect(spec.runtimeClassName).toBe('kata')
    expect(spec.restartPolicy).toBe('Never')
    expect(spec.nodeSelector).toEqual({ 'officeview.dev/sandbox': 'python' })
    expect(spec.tolerations).toEqual([{ key: 'officeview.dev/sandbox', operator: 'Equal', value: 'python', effect: 'NoSchedule' }])
    expect(spec.activeDeadlineSeconds).toBeGreaterThan(45)
    expect(spec.activeDeadlineSeconds).toBeLessThanOrEqual(300)
    expect(spec.containers.length).toBe(1)
    expect(spec.initContainers).toBeUndefined()
  })

  test('it is told nothing about the cluster: no token, no service names, no resolver, nothing of the host', () => {
    expect(spec.automountServiceAccountToken).toBe(false)
    expect(spec.enableServiceLinks).toBe(false)
    expect(spec.dnsPolicy).toBe('None')
    expect(spec.hostNetwork).toBe(false)
    expect(spec.hostPID).toBe(false)
    expect(spec.hostIPC).toBe(false)
    expect(box.env).toBeUndefined()
    expect(box.envFrom).toBeUndefined()
    expect(box.ports).toBeUndefined()
    // The only volume is scratch: memory-backed, small, and gone with the pod.
    expect(spec.volumes).toEqual([{ name: 'scratch', emptyDir: { medium: 'Memory', sizeLimit: '64Mi' } }])
    expect(box.volumeMounts).toEqual([{ name: 'scratch', mountPath: '/tmp' }])
  })

  test('it is nobody, on a read-only root, with no capability and no way to gain one', () => {
    expect(spec.securityContext).toMatchObject({ runAsNonRoot: true, runAsUser: 65534, runAsGroup: 65534, seccompProfile: { type: 'RuntimeDefault' } })
    expect(box.securityContext).toEqual({ privileged: false, allowPrivilegeEscalation: false, readOnlyRootFilesystem: true, capabilities: { drop: ['ALL'] } })
  })

  test('it has the limits of every sandbox, and the pinned image', () => {
    expect(box.image).toBe(IMAGE)
    expect(box.resources.limits).toEqual({ cpu: '1', memory: '512Mi', 'ephemeral-storage': '64Mi' })
    expect(box.resources.requests).toEqual(box.resources.limits)
    expect(box.command).toEqual(['/ovpy/pod-init', '64'])
    expect(box).toMatchObject({ stdin: true, stdinOnce: true, tty: false })
  })
})

describe('the backend, against a stand-in for the API server', () => {
  const stands: StandIn[] = []
  afterEach(() => { for (const s of stands.splice(0)) s.stop() })
  const cluster = () => { const s = standIn(); stands.push(s); return { s, api: kubeApi({ server: s.url, token: () => 'test-token' }) } }
  const backendOf = (s: StandIn, api = kubeApi({ server: s.url, token: () => 'test-token' }), more = {}) => kubernetesBackend({ api, settings: SETTINGS, handler: 'kata-qemu', version: 'v1.35.0', pollMs: 5, ...more })
  const INIT = { code: 'import excel', date1904: false }
  const cell = (id: number, code: string) => ({ id, returns: 'value' as const, code, args: {} })
  /** The message a start failed with; '' when it did not fail. */
  const failure = (start: Promise<unknown>) => start.then(() => '', error => String(error instanceof Error ? error.message : error) || 'failed')
  const gone = async (s: StandIn) => { for (let i = 0; i < 100 && s.pods.size; i++) await Bun.sleep(10); return s.pods.size === 0 }

  test('the facts of a good cluster are gathered, and it is accepted', async () => {
    const { s, api } = cluster()
    const facts = await gatherClusterFacts(api, SETTINGS)
    expect(facts).toEqual(GOOD)
    expect(decideCluster(SETTINGS, facts)).toEqual({ handler: 'kata-qemu', family: 'kata' })
    // It asked about Secrets and about pods elsewhere, as itself.
    expect(s.calls.filter(call => call.includes('selfsubjectaccessreviews')).length).toBe(4)
  })

  test('each thing wrong with a cluster is seen', async () => {
    const { s, api } = cluster()
    const decide = async () => { const out = decideCluster(SETTINGS, await gatherClusterFacts(api, SETTINGS)); return 'refused' in out ? out.refused : 'accepted' }
    s.cluster.allowed = attrs => attrs.resource === 'secrets' && attrs.verb === 'list'
    expect(await decide()).toBe('runner-reads-secrets')
    s.cluster.allowed = attrs => attrs.resource === 'pods' && attrs.namespace === 'kube-system'
    expect(await decide()).toBe('runner-rights-too-wide')
    s.cluster.allowed = () => false
    s.cluster.podSecurity = ''
    expect(await decide()).toBe('namespace-not-restricted')
    s.cluster.podSecurity = 'restricted'
    s.cluster.handler = 'runc'
    expect(await decide()).toBe('runtime-class-not-sandboxed')
    s.cluster.handler = null
    expect(await decide()).toBe('runtime-class-absent')
    s.cluster.handler = 'kata-qemu'
    s.cluster.nodes = [{ spec: {}, status: {} }]
    expect(await decide()).toBe('node-pool-not-tainted')
    s.cluster.nodes = []
    expect(await decide()).toBe('node-pool-empty')
  })

  test('a cluster that cannot be reached is refused, not trusted', async () => {
    const api = kubeApi({ server: 'http://127.0.0.1:9', token: () => 'x' })
    const facts = await gatherClusterFacts(api, SETTINGS)
    expect(facts).toEqual({ handler: null, policies: null, readsSecrets: null, podsElsewhere: null, podSecurity: null, pool: null, version: null })
    expect(decideCluster(SETTINGS, facts)).toMatchObject({ refused: 'runner-reads-secrets' })
    const wrong = kubeApi({ server: cluster().s.url, token: () => 'not-the-token' })
    expect(decideCluster(SETTINGS, await gatherClusterFacts(wrong, SETTINGS))).toHaveProperty('refused')
  })

  test('one run is one pod: made, waited for, attached, started, and deleted at the end', async () => {
    const { s } = cluster(), backend = backendOf(s)
    expect(await backend.probe()).toEqual({ kind: 'kubernetes', version: 'kata-qemu on Kubernetes v1.35.0', image: `sha256:${'ab'.repeat(32)}`, unsafe: false })
    const box = await backend.start(SANDBOX_LIMITS)
    expect(s.made.size).toBe(1)
    const [name] = s.made.keys()
    expect(s.made.get(name)).toEqual(podManifest(SETTINGS, SANDBOX_LIMITS))
    const run = await PythonRun.open(box, INIT)
    expect(run.ended).toBeNull()
    // The pod said nothing until the runner was attached and sent the start byte.
    expect(s.firstBytes.get(name)).toBe(1)
    expect(await run.cell(cell(0, 'x = 41\nx + 1'))).toMatchObject({ result: { value: 42 } })
    expect((await box.usage()).ms).toBeGreaterThanOrEqual(0)
    run.close()
    expect(await gone(s)).toBe(true)
    expect(s.calls).toContain(`DELETE /api/v1/namespaces/sandboxes/pods/${name}?gracePeriodSeconds=0`)
    expect(await box.read()).toBeNull()
  })

  test('two runs are two pods, and share nothing', async () => {
    const { s } = cluster(), backend = backendOf(s)
    const a = await PythonRun.open(await backend.start(SANDBOX_LIMITS), INIT), b = await PythonRun.open(await backend.start(SANDBOX_LIMITS), INIT)
    expect(s.pods.size).toBe(2)
    expect(await a.cell(cell(0, 'x = 1\nx'))).toMatchObject({ result: { value: 1 } })
    expect(await b.cell(cell(0, 'x'))).toMatchObject({ result: { type: 'error' } })
    a.close(); b.close()
    expect(await gone(s)).toBe(true)
  })

  // Reading a range needs the pinned libraries, so this one runs where OV_TEST_PYTHON names a Python that has them.
  test.skipIf(!process.env.OV_TEST_PYTHON)('a frame of megabytes crosses whole, in both directions', async () => {
    const { s } = cluster(), backend = backendOf(s)
    const run = await PythonRun.open(await backend.start(SANDBOX_LIMITS), INIT)
    const values = Array.from({ length: 400 }, (_, r) => Array.from({ length: 50 }, (_, c) => `cell ${r} ${c} ${'x'.repeat(40)}`))
    expect(JSON.stringify(values).length).toBeGreaterThan(1024 * 1024)
    const out = await run.cell({ id: 0, returns: 'value', code: 'frame = xl(%P1%)\nint(frame.size) + len(frame.iloc[-1, -1])', args: { 1: { rows: 400, cols: 50, values } } })
    expect(out).toMatchObject({ result: { type: 'scalar', value: 400 * 50 + 'cell 399 49 '.length + 40 } })
    const back = await run.cell(cell(1, '[["y" * 100] * 20 for _ in range(300)]'))
    expect(JSON.stringify(back).length).toBeGreaterThan(600_000)
    expect(back).not.toMatchObject({ result: { type: 'error' } })
    run.close()
    expect(await gone(s)).toBe(true)
  })

  test('a pod whose process ends is over for the run', async () => {
    const { s } = cluster(), backend = backendOf(s)
    const box = await backend.start(SANDBOX_LIMITS)
    const run = await PythonRun.open(box, INIT)
    expect(await run.cell(cell(0, 'import os\nos._exit(3)'))).toMatchObject({ ended: 'exited' })
    expect(await box.read()).toBeNull()
    box.kill()
    expect(await gone(s)).toBe(true)
  })

  test('a pod that writes more than is read is ended, and what it wrote is dropped', async () => {
    const { s } = cluster(), backend = backendOf(s, undefined, { maxBufferedBytes: 64 * 1024 })
    const box = await backend.start(SANDBOX_LIMITS)
    const run = await PythonRun.open(box, INIT)
    // The cell writes past the protocol, straight to the channel, and nobody reads.
    void run.cell(cell(0, 'import os\nwhile True:\n    os.write(1, bytes(65536))')).catch(() => {})
    await Bun.sleep(600)
    box.kill()
    expect(await box.read()).toBeNull()
    expect(await gone(s)).toBe(true)
  })

  test('a pod that never runs is deleted, and the start fails', async () => {
    const { s } = cluster()
    s.cluster.pendingLooks = 1e9
    let clock = 0
    const backend = backendOf(s, undefined, { startMs: 1000, now: () => (clock += 400), sleep: async () => {} })
    expect(await failure(backend.start(SANDBOX_LIMITS))).toContain('not running in time')
    expect(s.made.size).toBe(1)
    expect(s.pods.size).toBe(0)
  })

  test('an API server that speaks another attach protocol is not spoken to', async () => {
    const { s } = cluster()
    s.cluster.protocol = 'v4.channel.k8s.io'
    expect(await failure(backendOf(s).start(SANDBOX_LIMITS))).not.toBe('')
    expect(s.pods.size).toBe(0)
  })

  test('a cluster that makes no pod fails the start', async () => {
    const api = kubeApi({ server: cluster().s.url, token: () => 'wrong' })
    expect(await failure(kubernetesBackend({ api, settings: SETTINGS, handler: 'kata', version: null }).start(SANDBOX_LIMITS))).toContain('made no pod (401)')
  })

  test('a runner that starts again clears its own leftovers, and nobody else\'s', async () => {
    const { s, api } = cluster()
    const mine = backendOf(s), theirs = kubernetesBackend({ api, settings: { ...SETTINGS, owner: 'officeview-1' }, handler: 'kata-qemu', version: null, pollMs: 5 })
    await mine.start(SANDBOX_LIMITS)
    await theirs.start(SANDBOX_LIMITS)
    expect(s.pods.size).toBe(2)
    await sweepSandboxPods(api, SETTINGS)
    expect(s.pods.size).toBe(1)
    const [left] = s.pods.keys()
    expect(s.made.get(left).metadata.labels['officeview.dev/python-runner']).toBe('officeview-1')
    // With no owner there is nothing it can call its own, so it deletes nothing.
    const { owner: _, ...anonymous } = SETTINGS
    await sweepSandboxPods(api, anonymous)
    expect(s.pods.size).toBe(1)
  })
})

describe('ov-pyrunner --kubernetes', () => {
  const quiet = async (argv: string[], env: Record<string, string>) => { const error = console.error, said: string[] = []; console.error = (...a: unknown[]) => { said.push(a.join(' ')) }; try { return { code: await main(argv, env), said: said.join('\n') } } finally { console.error = error } }
  const BASE = { OV_PYRUNNER_LISTEN: '/tmp/ovpy-never/runner.sock' }

  test('no flag trades the cluster\'s sandbox for a weaker one', async () => {
    for (const more of [['--unsafe-shared-kernel'], ['--fallback', 'gvisor'], ['--without-jailer']]) {
      const out = await quiet(['--kubernetes', ...more], { ...BASE, ...ENV })
      expect(out.code).toBe(EXIT_REFUSED)
      expect(out.said).toContain('--kubernetes takes no other sandbox flag')
    }
  })
})
