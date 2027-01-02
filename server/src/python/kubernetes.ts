/**
 * The Kubernetes backend of the runner service (sandbox design, "The Kubernetes backend"). On a cluster the runner
 * starts no sandbox itself: it asks the cluster for one pod per run, under a sandboxed RuntimeClass (Kata Containers
 * for a microVM, or gVisor), and speaks to it over the pod's attached standard input and output through the
 * Kubernetes API. The pod has no network of its own to speak over, no service account token, a read-only root, and
 * is deleted when the run ends. A pod is never used twice.
 *
 * Whether a cluster may run workbook code at all is decided here, as a pure function of facts gathered about it, so
 * every refusal is tested without the cluster that would cause it. It fails closed: a fact that could not be read
 * counts against the cluster.
 */
import { readFileSync } from 'node:fs'
import { gvisorIsCurrent, GVISOR_MINIMUM, type Probe, type SandboxBackend, type SandboxLimits, type StartedSandbox } from './runner'

/** The label every sandbox pod carries: the deny-all NetworkPolicy selects on it, and leftovers are found by it. */
export const SANDBOX_LABEL = 'officeview.dev/python-sandbox'
export const OWNER_LABEL = 'officeview.dev/python-runner'
/** The one container of a sandbox pod. */
export const SANDBOX_CONTAINER = 'run'
/** The first byte the runner sends once it is attached. The pod waits for it, so nothing it says is said unheard. */
export const START_BYTE = 0x01

export interface ClusterSettings {
  /** The namespace sandbox pods are made in. The runner's rights end at its edge. */
  namespace: string
  /** The RuntimeClass of every sandbox pod. */
  runtimeClass: string
  /** The sandbox image, pinned by digest. */
  image: string
  /** The node pool sandbox pods go to: a label the nodes carry, and the taint of the same name that keeps all else off. */
  pool: { key: string; value: string }
  /** For a gVisor RuntimeClass: the runsc release the nodes run, as the operator declares it. A cluster cannot be asked. */
  gvisorVersion?: string
  /** The runner that made a pod, as a label on it: a runner that starts again clears its own leftovers and nobody else's. */
  owner?: string
}

export type SettingsRefusal = 'namespace-missing' | 'runtime-class-missing' | 'image-not-pinned' | 'node-pool-missing' | 'bad-name'

const NAME = /^[a-z0-9]([-a-z0-9.]{0,61}[a-z0-9])?$/
const LABEL = /^([a-z0-9]([-a-z0-9.]*[a-z0-9])?\/)?[A-Za-z0-9]([-A-Za-z0-9_.]{0,61}[A-Za-z0-9])?$/
const VALUE = /^[A-Za-z0-9]([-A-Za-z0-9_.]{0,61}[A-Za-z0-9])?$/
const PINNED = /^[a-z0-9][a-z0-9._\/:-]{0,200}@sha256:[0-9a-f]{64}$/

/** The runner's cluster settings, from its environment. Nothing is guessed: a setting that is missing refuses the start. */
export function clusterSettings(env: Record<string, string | undefined>): ClusterSettings | { refused: SettingsRefusal; detail: string } {
  const no = (refused: SettingsRefusal, detail: string) => ({ refused, detail })
  const namespace = env.OV_PYRUNNER_NAMESPACE, runtimeClass = env.OV_PYRUNNER_RUNTIME_CLASS, image = env.OV_PYRUNNER_POD_IMAGE, pool = env.OV_PYRUNNER_NODE_POOL
  if (!namespace) return no('namespace-missing', 'OV_PYRUNNER_NAMESPACE must name the namespace for sandbox pods')
  if (!NAME.test(namespace)) return no('bad-name', 'OV_PYRUNNER_NAMESPACE is not a namespace name')
  if (!runtimeClass) return no('runtime-class-missing', 'OV_PYRUNNER_RUNTIME_CLASS must name a sandboxed RuntimeClass')
  if (!NAME.test(runtimeClass)) return no('bad-name', 'OV_PYRUNNER_RUNTIME_CLASS is not a RuntimeClass name')
  if (!image || !PINNED.test(image)) return no('image-not-pinned', 'OV_PYRUNNER_POD_IMAGE must name the sandbox image by digest (name@sha256:...)')
  const at = pool?.indexOf('=') ?? -1
  if (!pool || at < 1) return no('node-pool-missing', 'OV_PYRUNNER_NODE_POOL must be label=value: the label and taint of the nodes kept for sandbox pods')
  const key = pool.slice(0, at), value = pool.slice(at + 1)
  if (!LABEL.test(key) || !VALUE.test(value)) return no('bad-name', 'OV_PYRUNNER_NODE_POOL is not a label and a value')
  const gvisorVersion = env.OV_PYRUNNER_GVISOR_VERSION
  // A pod's hostname is its name, and stays the same when the runner's container starts again.
  const owner = env.HOSTNAME && VALUE.test(env.HOSTNAME) ? env.HOSTNAME : undefined
  return { namespace, runtimeClass, image, pool: { key, value }, ...(gvisorVersion ? { gvisorVersion } : {}), ...(owner ? { owner } : {}) }
}

/** A NetworkPolicy, as far as the decision reads it. */
export interface PolicyFact {
  podSelector?: { matchLabels?: Record<string, string>; matchExpressions?: unknown[] }
  policyTypes?: string[]
  ingress?: unknown[]
  egress?: unknown[]
}

/** What the runner learned about its cluster at start. `null` means the fact could not be read. */
export interface ClusterFacts {
  /** The handler of the chosen RuntimeClass; `'absent'` when the cluster has no such class. */
  handler: string | 'absent' | null
  /** The NetworkPolicies of the sandbox namespace. */
  policies: PolicyFact[] | null
  /** The runner's own account may read Secrets in the sandbox namespace. */
  readsSecrets: boolean | null
  /** The runner's own account may make pods outside the sandbox namespace. */
  podsElsewhere: boolean | null
  /** The `pod-security.kubernetes.io/enforce` label of the sandbox namespace; `''` when it has none. */
  podSecurity: string | null
  /** The nodes of the sandbox pool, each with whether it carries the pool's taint. */
  pool: Array<{ tainted: boolean; runtime: string }> | null
  /** The API server's version, for the probe. */
  version: string | null
}

export type ClusterRefusal =
  | 'namespace-unreadable' | 'namespace-not-restricted'
  | 'node-pool-unreadable' | 'node-pool-empty' | 'node-pool-not-tainted'
  | 'runtime-class-absent' | 'runtime-class-unreadable' | 'runtime-class-not-sandboxed'
  | 'gvisor-version-unknown' | 'gvisor-too-old'
  | 'network-policy-unreadable' | 'network-policy-missing'
  | 'runner-reads-secrets' | 'runner-rights-too-wide'

export type SandboxFamily = 'kata' | 'gvisor'
export type ClusterDecision = { handler: string; family: SandboxFamily } | { refused: ClusterRefusal; detail: string }

/**
 * Which handlers are a sandbox. Kata Containers' handlers are `kata` or `kata-<hypervisor>`; gVisor's is `runsc`
 * (`gvisor` on GKE Sandbox). Every other handler is refused, the ordinary shared-kernel runtimes and any name this
 * code does not know alike: a cluster is not trusted on the strength of a name nobody checked.
 */
export function sandboxFamily(handler: string): SandboxFamily | null {
  if (/^kata(-[a-z0-9][a-z0-9-]{0,40})?$/.test(handler)) return 'kata'
  if (handler === 'runsc' || handler === 'gvisor') return 'gvisor'
  return null
}

/** True when `policy` selects the sandbox pods and lets nothing in or out. */
export function deniesAll(policy: PolicyFact): boolean {
  const selector = policy.podSelector ?? {}
  if (selector.matchExpressions?.length) return false
  const labels = Object.entries(selector.matchLabels ?? {})
  // An empty selector is every pod of the namespace. A selector on anything else may miss a sandbox pod.
  if (!labels.every(([key, value]) => key === SANDBOX_LABEL && value === '1')) return false
  const types = policy.policyTypes ?? []
  return types.includes('Ingress') && types.includes('Egress') && !(policy.ingress?.length) && !(policy.egress?.length)
}

/** Whether this cluster may run workbook code. */
export function decideCluster(settings: ClusterSettings, facts: ClusterFacts): ClusterDecision {
  const no = (refused: ClusterRefusal, detail: string): ClusterDecision => ({ refused, detail })
  // The runner's own rights come first: they are the second boundary, and no setting lifts them.
  if (facts.readsSecrets !== false) return no('runner-reads-secrets', facts.readsSecrets ? 'the runner\'s account may read Secrets in the sandbox namespace' : 'the runner could not tell whether its account may read Secrets')
  if (facts.podsElsewhere !== false) return no('runner-rights-too-wide', facts.podsElsewhere ? 'the runner\'s account may make pods outside the sandbox namespace' : 'the runner could not tell how far its rights reach')
  // The runner may make pods, so what a pod may ask for is held by the namespace, not by the runner's good conduct.
  if (facts.podSecurity === null) return no('namespace-unreadable', `the namespace ${settings.namespace} could not be read`)
  if (facts.podSecurity !== 'restricted') return no('namespace-not-restricted', `the namespace ${settings.namespace} must carry pod-security.kubernetes.io/enforce=restricted`)
  if (facts.handler === null) return no('runtime-class-unreadable', `the RuntimeClass ${settings.runtimeClass} could not be read`)
  if (facts.handler === 'absent') return no('runtime-class-absent', `the cluster has no RuntimeClass ${settings.runtimeClass}`)
  const family = sandboxFamily(facts.handler)
  if (!family) return no('runtime-class-not-sandboxed', `the RuntimeClass ${settings.runtimeClass} runs pods with ${facts.handler}, which is not a sandbox this runner knows`)
  if (family === 'gvisor') {
    if (!settings.gvisorVersion) return no('gvisor-version-unknown', 'OV_PYRUNNER_GVISOR_VERSION must say which runsc release the sandbox nodes run')
    if (!gvisorIsCurrent(settings.gvisorVersion)) return no('gvisor-too-old', `gVisor ${settings.gvisorVersion} is older than ${GVISOR_MINIMUM}, or is not a release`)
  }
  // Workbook code gets nodes of its own: a way out of a sandbox ends on a node that holds nothing else.
  if (facts.pool === null) return no('node-pool-unreadable', 'the nodes of the sandbox pool could not be read')
  if (facts.pool.length === 0) return no('node-pool-empty', `no node carries ${settings.pool.key}=${settings.pool.value}`)
  if (!facts.pool.every(node => node.tainted)) return no('node-pool-not-tainted', `a node of the sandbox pool lacks the taint ${settings.pool.key}=${settings.pool.value}:NoSchedule, so other pods may land on it`)
  if (facts.policies === null) return no('network-policy-unreadable', 'the NetworkPolicies of the sandbox namespace could not be read')
  if (!facts.policies.some(deniesAll)) return no('network-policy-missing', 'no NetworkPolicy in the sandbox namespace denies the sandbox pods all traffic in and out')
  return { handler: facts.handler, family }
}

/** How long a pod may live, whatever becomes of the runner that made it: the cluster ends it then. */
export const POD_DEADLINE_SECONDS = 180

/** The pod of one run. Everything here is held by the cluster's configuration, not by the code inside the pod. */
export function podManifest(settings: ClusterSettings, limits: SandboxLimits): Record<string, unknown> {
  const mib = (bytes: number) => `${Math.ceil(bytes / (1024 * 1024))}Mi`
  const resources = { cpu: String(limits.vcpus), memory: mib(limits.memoryBytes), 'ephemeral-storage': mib(limits.scratchBytes) }
  return {
    apiVersion: 'v1', kind: 'Pod',
    metadata: { generateName: 'ovpy-', namespace: settings.namespace, labels: { [SANDBOX_LABEL]: '1', ...(settings.owner ? { [OWNER_LABEL]: settings.owner } : {}) } },
    spec: {
      runtimeClassName: settings.runtimeClass,
      restartPolicy: 'Never',
      activeDeadlineSeconds: POD_DEADLINE_SECONDS,
      terminationGracePeriodSeconds: 0,
      // No token, no service names, no resolver: the pod is told nothing about the cluster it is in.
      automountServiceAccountToken: false,
      enableServiceLinks: false,
      dnsPolicy: 'None',
      dnsConfig: { nameservers: ['127.0.0.1'] },
      hostNetwork: false, hostPID: false, hostIPC: false,
      nodeSelector: { [settings.pool.key]: settings.pool.value },
      tolerations: [{ key: settings.pool.key, operator: 'Equal', value: settings.pool.value, effect: 'NoSchedule' }],
      securityContext: { runAsNonRoot: true, runAsUser: 65534, runAsGroup: 65534, fsGroup: 65534, seccompProfile: { type: 'RuntimeDefault' } },
      containers: [{
        name: SANDBOX_CONTAINER,
        image: settings.image,
        imagePullPolicy: 'IfNotPresent',
        command: ['/ovpy/pod-init', String(limits.processes)],
        stdin: true, stdinOnce: true, tty: false,
        resources: { limits: resources, requests: resources },
        securityContext: { privileged: false, allowPrivilegeEscalation: false, readOnlyRootFilesystem: true, capabilities: { drop: ['ALL'] } },
        volumeMounts: [{ name: 'scratch', mountPath: '/tmp' }],
      }],
      volumes: [{ name: 'scratch', emptyDir: { medium: 'Memory', sizeLimit: mib(limits.scratchBytes) } }],
    },
  }
}

/** The byte channel of an attached pod: `read` gives the next bytes of its standard output, or null once it is over. */
export interface AttachedPod {
  write(bytes: Uint8Array): void
  read(): Promise<Uint8Array | null>
  close(): void
}

/** The few calls the backend makes. A test stands in for the cluster by implementing this. */
export interface KubeApi {
  request(method: 'GET' | 'POST' | 'DELETE', path: string, body?: unknown): Promise<{ status: number; body: any }>
  /** Attaches to a running pod's one container, standard input and output only. */
  attach(namespace: string, pod: string, container: string, maxBufferedBytes: number): Promise<AttachedPod>
}

export interface KubeAccess {
  /** The API server, as `https://host:port`. */
  server: string
  /** Read again for every call: a projected token is replaced while the runner runs. */
  token: () => string
  /** The cluster's certificate authority, PEM. */
  ca?: string
}

/** The runner's own access, from inside a pod. */
export function inClusterAccess(env: Record<string, string | undefined>, dir = '/var/run/secrets/kubernetes.io/serviceaccount'): KubeAccess | null {
  const host = env.KUBERNETES_SERVICE_HOST, port = env.KUBERNETES_SERVICE_PORT
  if (!host || !port) return null
  let ca: string
  try { ca = readFileSync(`${dir}/ca.crt`, 'utf8'); readFileSync(`${dir}/token`, 'utf8') } catch { return null }
  return { server: `https://${host.includes(':') ? `[${host}]` : host}:${port}`, token: () => readFileSync(`${dir}/token`, 'utf8').trim(), ca }
}

const STDIN = 0, STDOUT = 1, STATUS = 3, CLOSE = 255
/** Standard input is sent in pieces of this size: a frame of the run protocol can be megabytes, a message to the API server should not be. */
const PIECE = 32 * 1024

/** The Kubernetes API over HTTPS and, for attach, the `v5.channel.k8s.io` WebSocket protocol. */
export function kubeApi(access: KubeAccess): KubeApi {
  const tls = access.ca ? { ca: access.ca } : undefined
  return {
    async request(method, path, body) {
      const response = await fetch(`${access.server}${path}`, {
        method,
        headers: { authorization: `Bearer ${access.token()}`, accept: 'application/json', ...(body === undefined ? {} : { 'content-type': 'application/json' }) },
        ...(body === undefined ? {} : { body: JSON.stringify(body) }),
        ...(tls ? { tls } : {}),
      } as RequestInit)
      const text = await response.text()
      let parsed: unknown = null
      try { parsed = text ? JSON.parse(text) : null } catch { parsed = null }
      return { status: response.status, body: parsed }
    },
    attach(namespace, pod, container, maxBufferedBytes) {
      const url = `${access.server.replace(/^http/, 'ws')}/api/v1/namespaces/${namespace}/pods/${pod}/attach?container=${container}&stdin=true&stdout=true&stderr=false&tty=false`
      return new Promise<AttachedPod>((resolve, reject) => {
        const socket = new WebSocket(url, { headers: { authorization: `Bearer ${access.token()}` }, protocols: ['v5.channel.k8s.io'], ...(tls ? { tls } : {}) } as never)
        socket.binaryType = 'arraybuffer'
        const chunks: Uint8Array[] = []
        let buffered = 0, over = false, opened = false, waiting: ((chunk: Uint8Array | null) => void) | null = null
        const end = () => {
          if (over) return
          over = true
          try { socket.close() } catch { /* already closed */ }
          // What was read before the end is still handed over; then the channel is closed.
          if (waiting && chunks.length === 0) { const w = waiting; waiting = null; w(null) }
        }
        socket.onopen = () => {
          if (socket.protocol !== 'v5.channel.k8s.io') { end(); reject(new Error(`the API server speaks ${socket.protocol || 'no attach protocol this runner knows'}`)); return }
          opened = true
          resolve({
            write(bytes) {
              if (over) return
              for (let at = 0; at < bytes.length; at += PIECE) {
                const piece = bytes.subarray(at, at + PIECE), message = new Uint8Array(piece.length + 1)
                message[0] = STDIN
                message.set(piece, 1)
                socket.send(message)
              }
            },
            read() {
              const chunk = chunks.shift()
              if (chunk) { buffered -= chunk.length; return Promise.resolve(chunk) }
              if (over) return Promise.resolve(null)
              return new Promise<Uint8Array | null>((take) => { waiting = take })
            },
            close() { if (!over) { try { socket.send(new Uint8Array([CLOSE, STDIN])) } catch { /* closing anyway */ } } chunks.length = 0; buffered = 0; end() },
          })
        }
        socket.onmessage = (event) => {
          if (over || !(event.data instanceof ArrayBuffer)) return
          const message = new Uint8Array(event.data)
          if (message.length === 0) return
          // The status channel speaks once, when the container's process has ended.
          if (message[0] === STATUS) { end(); return }
          if (message[0] !== STDOUT || message.length === 1) return
          const chunk = message.subarray(1)
          if (waiting) { const w = waiting; waiting = null; w(chunk); return }
          // A pod that writes more than is read is not given the runner's memory: it is ended, and what it wrote is dropped.
          if (buffered + chunk.length > maxBufferedBytes) { chunks.length = 0; buffered = 0; end(); return }
          chunks.push(chunk)
          buffered += chunk.length
        }
        socket.onclose = () => { end(); if (!opened) reject(new Error('the attach was refused')) }
        socket.onerror = () => { end(); if (!opened) reject(new Error('the attach failed')) }
      })
    },
  }
}

/** Gathers what `decideCluster` reads. Every call that fails leaves its fact `null`. */
export async function gatherClusterFacts(api: KubeApi, settings: ClusterSettings): Promise<ClusterFacts> {
  const ask = async <T>(work: () => Promise<T>): Promise<T | null> => { try { return await work() } catch { return null } }
  const may = (verb: string, resource: string, namespace: string) => ask(async () => {
    const out = await api.request('POST', '/apis/authorization.k8s.io/v1/selfsubjectaccessreviews', { apiVersion: 'authorization.k8s.io/v1', kind: 'SelfSubjectAccessReview', spec: { resourceAttributes: { verb, resource, namespace } } })
    if (out.status !== 201 && out.status !== 200) return null
    return typeof out.body?.status?.allowed === 'boolean' ? out.body.status.allowed as boolean : null
  })
  const [podSecurity, pool, handler, policies, secretsGet, secretsList, podsDefault, podsSystem, version] = await Promise.all([
    ask(async () => {
      const out = await api.request('GET', `/api/v1/namespaces/${settings.namespace}`)
      if (out.status !== 200 || typeof out.body?.metadata !== 'object') return null
      const label = out.body.metadata?.labels?.['pod-security.kubernetes.io/enforce']
      return typeof label === 'string' ? label : ''
    }),
    ask(async () => {
      const out = await api.request('GET', `/api/v1/nodes?labelSelector=${encodeURIComponent(`${settings.pool.key}=${settings.pool.value}`)}`)
      if (out.status !== 200 || !Array.isArray(out.body?.items)) return null
      return (out.body.items as any[]).map(node => ({
        tainted: Array.isArray(node?.spec?.taints) && node.spec.taints.some((t: any) => t?.key === settings.pool.key && t?.value === settings.pool.value && (t?.effect === 'NoSchedule' || t?.effect === 'NoExecute')),
        runtime: typeof node?.status?.nodeInfo?.containerRuntimeVersion === 'string' ? node.status.nodeInfo.containerRuntimeVersion as string : '',
      }))
    }),
    ask(async () => {
      const out = await api.request('GET', `/apis/node.k8s.io/v1/runtimeclasses/${settings.runtimeClass}`)
      if (out.status === 404) return 'absent' as const
      return out.status === 200 && typeof out.body?.handler === 'string' ? out.body.handler as string : null
    }),
    ask(async () => {
      const out = await api.request('GET', `/apis/networking.k8s.io/v1/namespaces/${settings.namespace}/networkpolicies`)
      if (out.status !== 200 || !Array.isArray(out.body?.items)) return null
      return (out.body.items as Array<{ spec?: PolicyFact }>).map(item => item.spec ?? {})
    }),
    may('get', 'secrets', settings.namespace), may('list', 'secrets', settings.namespace),
    // Two namespaces every cluster has. A runner whose rights end at its own namespace can make a pod in neither.
    settings.namespace === 'default' ? Promise.resolve(false) : may('create', 'pods', 'default'),
    may('create', 'pods', 'kube-system'),
    ask(async () => { const out = await api.request('GET', '/version'); return out.status === 200 && typeof out.body?.gitVersion === 'string' ? out.body.gitVersion as string : null }),
  ])
  const any = (...facts: Array<boolean | null>) => facts.some(fact => fact === true) ? true : facts.some(fact => fact === null) ? null : false
  return { podSecurity, pool, handler, policies, readsSecrets: any(secretsGet, secretsList), podsElsewhere: any(podsDefault, podsSystem), version }
}

export interface KubernetesBackendOptions {
  api: KubeApi
  settings: ClusterSettings
  /** The decision `decideCluster` made for this cluster. */
  handler: string
  /** The API server's version, for the probe. */
  version: string | null
  /** From the pod's creation to its container running. */
  startMs?: number
  /** Between two looks at a pod that is not running yet. */
  pollMs?: number
  /** What a pod may have written that nobody has read yet. */
  maxBufferedBytes?: number
  sleep?: (ms: number) => Promise<void>
  now?: () => number
}

/** One pod per run, attached through the API, deleted at the end. */
export function kubernetesBackend(options: KubernetesBackendOptions): SandboxBackend {
  const { api, settings } = options
  const startMs = options.startMs ?? 60_000, pollMs = options.pollMs ?? 250, maxBuffered = options.maxBufferedBytes ?? 16 * 1024 * 1024
  const sleep = options.sleep ?? ((ms: number) => new Promise<void>(done => setTimeout(done, ms))), now = options.now ?? Date.now
  const pods = `/api/v1/namespaces/${settings.namespace}/pods`
  const remove = async (name: string) => { try { await api.request('DELETE', `${pods}/${name}?gracePeriodSeconds=0`) } catch { /* the pod's own deadline ends it */ } }
  return {
    async probe(): Promise<Probe> {
      return { kind: 'kubernetes', version: `${options.handler}${options.version ? ` on Kubernetes ${options.version}` : ''}`.slice(0, 200), image: settings.image.slice(settings.image.indexOf('@') + 1), unsafe: false }
    },
    async start(limits: SandboxLimits): Promise<StartedSandbox> {
      const started = now()
      const made = await api.request('POST', pods, podManifest(settings, limits))
      const name = made.body?.metadata?.name
      if (made.status !== 201 || typeof name !== 'string' || !/^ovpy-[a-z0-9]{1,20}$/.test(name)) throw new Error(`the cluster made no pod (${made.status})`)
      let channel: AttachedPod
      try {
        for (;;) {
          const seen = await api.request('GET', `${pods}/${name}`)
          const phase = seen.status === 200 ? seen.body?.status?.phase : undefined
          if (phase === 'Running') break
          if (seen.status !== 200 || phase === 'Failed' || phase === 'Succeeded') throw new Error(`the pod did not start (${seen.status === 200 ? phase : seen.status})`)
          if (now() - started > startMs) throw new Error('the pod was not running in time')
          await sleep(pollMs)
        }
        channel = await api.attach(settings.namespace, name, SANDBOX_CONTAINER, maxBuffered)
        // The pod's first program waits for this byte, so its greeting is written to a reader that is there.
        channel.write(new Uint8Array([START_BYTE]))
      } catch (error) { await remove(name); throw error }
      let killed = false
      return {
        write(bytes) { channel.write(bytes) },
        read() { return channel.read() },
        kill() { if (killed) return; killed = true; channel.close(); void remove(name) },
        async usage() { return { ms: now() - started, peakMemoryBytes: null } },
      }
    },
  }
}

/** Deletes the sandbox pods this runner left behind before it started again. Best effort: each pod's own deadline ends it anyway. */
export async function sweepSandboxPods(api: KubeApi, settings: ClusterSettings): Promise<void> {
  if (!settings.owner) return
  const selector = encodeURIComponent(`${SANDBOX_LABEL}=1,${OWNER_LABEL}=${settings.owner}`)
  try { await api.request('DELETE', `/api/v1/namespaces/${settings.namespace}/pods?labelSelector=${selector}&gracePeriodSeconds=0`) } catch { /* nothing to do about it here */ }
}
