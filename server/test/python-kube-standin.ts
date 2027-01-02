/**
 * A stand-in for the Kubernetes API server, holding only what the runner's Kubernetes backend speaks to: pods of one
 * namespace, the facts the cluster decision reads, and attach over the `v5.channel.k8s.io` WebSocket protocol. A
 * "pod" here is a local Python process, which is no sandbox at all: the stand-in tests the backend's side of the
 * conversation, and the escape tests on a real cluster test the sandbox.
 */
import { join } from 'node:path'

export interface StandIn {
  url: string
  /** Every request the backend made, as `METHOD path`. */
  calls: string[]
  /** The manifests of the pods that were made, by name. */
  made: Map<string, any>
  /** The pods that exist now. */
  pods: Map<string, { phase: string; proc: ReturnType<typeof Bun.spawn> | null; looks: number }>
  /** What the cluster says about itself. A test changes these to stand for another cluster. */
  cluster: { handler: string | null; podSecurity: string | null; policies: any[]; nodes: any[]; allowed: (attrs: any) => boolean; pendingLooks: number; protocol: string }
  /** What was written to a pod's standard input before the start byte's process took over. */
  firstBytes: Map<string, number>
  stop(): void
}

const ATTACH_PROTOCOL = 'v5.channel.k8s.io'
const python = process.env.OV_TEST_PYTHON ?? 'python3'
const script = join(import.meta.dir, '..', 'python', 'ovpy', 'runner.py')

export function standIn(token = 'test-token'): StandIn {
  let serial = 0
  const state: StandIn = {
    url: '', calls: [], made: new Map(), pods: new Map(), firstBytes: new Map(),
    cluster: {
      handler: 'kata-qemu', podSecurity: 'restricted',
      policies: [{ spec: { podSelector: { matchLabels: { 'officeview.dev/python-sandbox': '1' } }, policyTypes: ['Ingress', 'Egress'] } }],
      nodes: [{ spec: { taints: [{ key: 'officeview.dev/sandbox', value: 'python', effect: 'NoSchedule' }] }, status: { nodeInfo: { containerRuntimeVersion: 'containerd://2.1.0' } } }],
      allowed: () => false, pendingLooks: 1, protocol: 'v5.channel.k8s.io',
    },
    stop() { for (const pod of state.pods.values()) pod.proc?.kill('SIGKILL'); server.stop(true) },
  }
  const json = (status: number, body: unknown) => new Response(JSON.stringify(body), { status, headers: { 'content-type': 'application/json' } })
  const remove = (name: string) => { state.pods.get(name)?.proc?.kill('SIGKILL'); return state.pods.delete(name) }
  const server = Bun.serve<{ pod: string }, never>({
    port: 0, hostname: '127.0.0.1',
    async fetch(request, srv) {
      const url = new URL(request.url), path = url.pathname
      state.calls.push(`${request.method} ${path}${url.search}`)
      if (request.headers.get('authorization') !== `Bearer ${token}`) return json(401, { kind: 'Status', code: 401 })
      const c = state.cluster
      if (path === '/version') return json(200, { gitVersion: 'v1.35.0' })
      if (path === '/apis/authorization.k8s.io/v1/selfsubjectaccessreviews') {
        const body = await request.json() as any
        return json(201, { status: { allowed: c.allowed(body.spec.resourceAttributes) } })
      }
      if (path.startsWith('/apis/node.k8s.io/v1/runtimeclasses/')) return c.handler === null ? json(404, { code: 404 }) : json(200, { handler: c.handler })
      if (path === '/api/v1/namespaces/sandboxes') return c.podSecurity === null ? json(403, { code: 403 }) : json(200, { metadata: { name: 'sandboxes', labels: c.podSecurity ? { 'pod-security.kubernetes.io/enforce': c.podSecurity } : {} } })
      if (path === '/api/v1/nodes') return json(200, { items: c.nodes })
      if (path === '/apis/networking.k8s.io/v1/namespaces/sandboxes/networkpolicies') return json(200, { items: c.policies })
      const pods = '/api/v1/namespaces/sandboxes/pods'
      if (path === pods && request.method === 'POST') {
        const manifest = await request.json() as any
        const name = `${manifest.metadata.generateName}${(serial++).toString(36).padStart(5, 'a')}`
        state.made.set(name, manifest)
        state.pods.set(name, { phase: 'Pending', proc: null, looks: 0 })
        return json(201, { metadata: { name } })
      }
      if (path === pods && request.method === 'DELETE') {
        const want = Object.fromEntries((url.searchParams.get('labelSelector') ?? '').split(',').map(pair => pair.split('=')))
        for (const name of [...state.pods.keys()]) if (Object.entries(want).every(([k, v]) => state.made.get(name)?.metadata?.labels?.[k] === v)) remove(name)
        return json(200, {})
      }
      const one = /^\/api\/v1\/namespaces\/sandboxes\/pods\/([a-z0-9-]+)(\/attach)?$/.exec(path)
      if (!one) return json(404, { code: 404 })
      const pod = state.pods.get(one[1])
      if (!pod) return json(404, { code: 404 })
      if (one[2]) {
        if (pod.phase !== 'Running') return json(400, { code: 400 })
        const offered = (request.headers.get('sec-websocket-protocol') ?? '').split(',').map(p => p.trim())
        // A list of protocol names, compared whole: the name is not looked for inside a longer text.
        if (!offered.some(name => name === ATTACH_PROTOCOL)) return json(400, { code: 400 })
        return srv.upgrade(request, { data: { pod: one[1] }, headers: { 'sec-websocket-protocol': c.protocol } }) ? undefined as never : json(400, { code: 400 })
      }
      if (request.method === 'DELETE') { remove(one[1]); return json(200, {}) }
      if (pod.phase === 'Pending' && ++pod.looks > c.pendingLooks) pod.phase = 'Running'
      return json(200, { metadata: { name: one[1] }, status: { phase: pod.phase } })
    },
    websocket: {
      message(ws, message) {
        const pod = state.pods.get(ws.data.pod)
        if (!pod || typeof message === 'string') return
        const bytes = new Uint8Array(message)
        if (bytes[0] === 255) { pod.proc?.kill('SIGKILL'); return }
        if (bytes[0] !== 0) return
        let input = bytes.subarray(1)
        if (!pod.proc) {
          // The pod's first program: nothing is said until the start byte arrives.
          state.firstBytes.set(ws.data.pod, input[0])
          if (input[0] !== 1) { ws.close(); return }
          input = input.subarray(1)
          const proc = Bun.spawn([python, '-I', script], { stdin: 'pipe', stdout: 'pipe', stderr: 'ignore', env: {}, cwd: '/' })
          pod.proc = proc
          void (async () => {
            const reader = (proc.stdout as ReadableStream<Uint8Array>).getReader()
            for (;;) {
              const { value, done } = await reader.read()
              if (done) break
              const out = new Uint8Array(value.length + 1)
              out[0] = 1
              out.set(value, 1)
              ws.send(out)
            }
            // The status channel, as the API server sends it when the container's process has ended.
            const status = new TextEncoder().encode(JSON.stringify({ status: 'Success' })), last = new Uint8Array(status.length + 1)
            last[0] = 3
            last.set(status, 1)
            try { ws.send(last); ws.close() } catch { /* already closed */ }
          })()
        }
        const stdin = pod.proc.stdin as import('bun').FileSink
        if (input.length) { stdin.write(input); stdin.flush() }
      },
      close(ws) { state.pods.get(ws.data.pod)?.proc?.kill('SIGKILL') },
    },
  })
  state.url = `http://127.0.0.1:${server.port}`
  return state
}
