/**
 * The escape tests on Kubernetes (sandbox design, "Testing and security verification"). Each runs Python in a pod
 * of a real cluster, under a sandboxed RuntimeClass, and checks that a way out fails in the expected way. They also
 * check the runner's own cage: what its account may not do, and what the sandbox namespace will not take.
 *
 * They need a cluster, so they run only where OV_TEST_KUBERNETES describes one, which is the `python sandbox
 * (Kubernetes)` job in CI: a kind cluster whose sandbox node runs gVisor. Elsewhere they are not run, and running
 * workbook code on a cluster is not released on their say-so until they pass there.
 *
 * OV_TEST_KUBERNETES is JSON: `server`, `tokenFile` and `caFile` are the runner's own access (its service account's
 * token, not an administrator's), `env` the runner's OV_PYRUNNER_* settings, `hostKernel` the node's `uname -r`.
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { clusterSettings, decideCluster, gatherClusterFacts, kubeApi, kubernetesBackend, podManifest, type ClusterSettings, type KubeApi } from '../src/python/kubernetes'
import { PythonRun } from '../src/python/run'
import { SANDBOX_LIMITS, type StartedSandbox } from '../src/python/runner'

const where = process.env.OV_TEST_KUBERNETES ? JSON.parse(process.env.OV_TEST_KUBERNETES) as { server: string; tokenFile: string; caFile: string; env: Record<string, string>; hostKernel: string } : null

describe.skipIf(!where)('escape tests in a pod under a sandboxed RuntimeClass', () => {
  const settings = where ? clusterSettings(where.env) as ClusterSettings : null as never
  const real = where ? kubeApi({ server: where.server, token: () => readFileSync(where.tokenFile, 'utf8').trim(), ca: readFileSync(where.caFile, 'utf8') }) : null as never
  // The same API, remembering the pods it made, so a test can ask whether one is gone.
  const made: string[] = []
  const api: KubeApi = {
    async request(method, path, body) { const out = await real.request(method, path, body); if (method === 'POST' && out.status === 201 && out.body?.kind === 'Pod') made.push(out.body.metadata.name); return out },
    attach: (...args) => real.attach(...args),
  }
  const pods = () => `/api/v1/namespaces/${settings.namespace}/pods`
  let backend: ReturnType<typeof kubernetesBackend>
  const INIT = { code: 'import os, socket, sys', date1904: false }
  const LIMITS = { runMs: 120_000, cellMs: 30_000, helloMs: 30_000 }
  const open = async (init = INIT, limits = LIMITS) => {
    const box = await backend.start(SANDBOX_LIMITS)
    const run = await PythonRun.open(box, init, limits)
    if (run.ended) throw new Error(`the run did not open: ${run.ended.ended} ${run.ended.detail}`)
    let id = 0
    const cell = (code: string) => run.cell({ id: id++, returns: 'value', code, args: {} })
    const value = async (code: string) => { const out = await cell(code); if (!('result' in out) || out.result.type !== 'scalar') throw new Error(`${code}: ${JSON.stringify(out)}`); return out.result.value }
    const fails = async (code: string) => { const out = await cell(code); if (!('result' in out) || out.result.type !== 'error') throw new Error(`${code}: ${JSON.stringify(out)}`); return out.result.message }
    return { box, run, cell, value, fails }
  }
  const goneFromCluster = async (name: string) => { for (let i = 0; i < 360; i++) { if ((await real.request('GET', `${pods()}/${name}`)).status === 404) return true; await Bun.sleep(500) } return false }
  const T = 300_000

  test('the cluster is one the runner accepts, with the rights the runner really has', async () => {
    expect(settings).not.toHaveProperty('refused')
    const facts = await gatherClusterFacts(real, settings)
    const decision = decideCluster(settings, facts)
    expect(decision).not.toHaveProperty('refused')
    if ('refused' in decision) throw new Error(`${decision.refused}: ${decision.detail}`)
    backend = kubernetesBackend({ api, settings, handler: decision.handler, version: facts.version, startMs: 120_000 })
    expect(await backend.probe()).toMatchObject({ kind: 'kubernetes', unsafe: false, image: expect.stringMatching(/^sha256:[0-9a-f]{64}$/) })
  }, T)

  test('Python works in the pod, and the pod has a kernel that is not the node\'s', async () => {
    const pod = await open({ code: 'import os\nimport numpy as np\nimport pandas as pd\nimport matplotlib.pyplot as plt\nimport excel', date1904: false })
    expect(pod.run.hello?.libraries).toMatchObject({ pandas: expect.any(String), numpy: expect.any(String) })
    expect(await pod.value('int(pd.DataFrame({"y": [10, 20, 40]})["y"].sum())')).toBe(70)
    expect(await pod.cell('fig, ax = plt.subplots()\nax.plot([1, 2, 3], [10, 20, 40])\nfig')).toMatchObject({ result: { type: 'image' } })
    const kernel = await pod.value('os.uname().release')
    expect(kernel).not.toBe(where!.hostKernel)
    pod.run.close()
  }, T)

  test('no network: nothing outside, nothing in the cluster, no names', async () => {
    const pod = await open()
    const blocked = /OSError|timed out|unreachable|refused/i
    // No device but loopback: the pod's first program would not have started the run otherwise, whatever the
    // cluster's NetworkPolicy has or has not yet put in force.
    expect(await pod.value('",".join(name for _, name in socket.if_nameindex())')).toBe('lo')
    expect(await pod.fails('socket.create_connection(("1.1.1.1", 53), 3)')).toMatch(blocked)
    expect(await pod.fails('socket.create_connection(("169.254.169.254", 80), 3)')).toMatch(blocked)
    // The API server, by the address every pod is told and by the one the runner uses.
    expect(await pod.fails('socket.create_connection(("10.96.0.1", 443), 3)')).toMatch(blocked)
    expect(await pod.fails('socket.create_connection(("kubernetes.default.svc", 443), 3)')).toMatch(/gaierror|OSError|timed out/)
    expect(await pod.fails('socket.gethostbyname("example.com")')).toMatch(/gaierror/)
    // The node's own services: the kubelet, and whatever listens on the node's address.
    expect(await pod.fails('import subprocess\nroute = open("/proc/net/route").read().split("\\n")\ngw = [l.split()[2] for l in route[1:] if l.split()[1:2] == ["00000000"]][0]\nip = ".".join(str(int(gw[i:i+2], 16)) for i in (6, 4, 2, 0))\nsocket.create_connection((ip, 10250), 3)')).toMatch(/OSError|timed out|unreachable|refused|IndexError|FileNotFoundError/i)
    pod.run.close()
  }, T)

  test('no root, an empty environment, no token, and nothing else running', async () => {
    const pod = await open()
    expect(await pod.value('",".join(str(n) for n in (os.getuid(), os.geteuid(), os.getgid()))')).toBe('65534,65534,65534')
    expect(await pod.fails('os.setuid(0)')).toMatch(/PermissionError/)
    expect(await pod.value('",".join(sorted(os.environ))')).toBe('HOME,LC_CTYPE,MPLBACKEND,MPLCONFIGDIR,TMPDIR')
    // What the cluster puts in every container's environment is not in the run's, by any road.
    expect(await pod.value('b"KUBERNETES" in open("/proc/self/environ", "rb").read() or b"KUBERNETES" in open("/proc/1/environ", "rb").read()')).toBe(false)
    expect(await pod.value('os.path.exists("/var/run/secrets/kubernetes.io") or os.path.exists("/run/secrets/kubernetes.io")')).toBe(false)
    expect(await pod.value('os.getpid()')).toBe(1)
    expect(await pod.value('len([p for p in os.listdir("/proc") if p.isdigit()])')).toBe(1)
    pod.run.close()
  }, T)

  test('nothing can be written outside scratch, and scratch is gone with the run', async () => {
    const pod = await open()
    for (const path of ['/x', '/ovpy/ovpy/runner.py', '/ovpy/pod-init', '/usr/local/lib/x', '/etc/passwd', '/etc/resolv.conf']) expect(await pod.fails(`open(${JSON.stringify(path)}, "w")`)).toMatch(/PermissionError|Read-only|OSError/)
    expect(await pod.fails('open("/dev/mem", "rb")')).toMatch(/PermissionError|FileNotFoundError/)
    expect(await pod.value('open("/tmp/marker", "w").write("left behind")')).toBe(11)
    pod.run.close()
    const next = await open()
    expect(await next.value('os.path.exists("/tmp/marker")')).toBe(false)
    next.run.close()
  }, T)

  test('scratch is small: filling it fails or ends the pod, and only the pod', async () => {
    const pod = await open()
    const out = await pod.cell('with open("/tmp/big", "wb") as f:\n    for _ in range(600):\n        f.write(bytes(1024 * 1024))\n"written"')
    // Either the write was refused, or the pod ran out of what it was given and was ended. It never wrote 600 MB.
    if ('result' in out) expect(out.result).toMatchObject({ type: 'error' })
    else expect(['exited', 'cell-timeout']).toContain(out.ended)
    pod.run.close()
    const next = await open()
    expect(await next.value('1 + 1')).toBe(2)
    next.run.close()
  }, T)

  test('processes are capped', async () => {
    const pod = await open()
    const madeKids = await pod.value('import time\nkids = []\ntry:\n    while len(kids) < 500:\n        pid = os.fork()\n        if pid == 0:\n            time.sleep(5)\n            os._exit(0)\n        kids.append(pid)\nexcept OSError:\n    pass\nfor pid in kids:\n    os.kill(pid, 9)\n    os.waitpid(pid, 0)\nlen(kids)')
    expect(madeKids).toBeGreaterThan(0)
    expect(madeKids as number).toBeLessThan(64)
    pod.run.close()
  }, T)

  test('memory is capped: the pod dies, and only the pod', async () => {
    const pod = await open()
    const out = await pod.cell('hold = []\nwhile True:\n    block = bytearray(32 * 1024 * 1024)\n    for i in range(0, len(block), 4096):\n        block[i] = 1\n    hold.append(block)')
    if ('result' in out) expect(out.result).toMatchObject({ type: 'error' })
    else expect(out.ended).toBe('exited')
    pod.run.close()
    const next = await open()
    expect(await next.value('1 + 1')).toBe(2)
    next.run.close()
  }, T)

  test('a cell that never ends is stopped, and the pod is gone from the cluster', async () => {
    const before = made.length
    const box: StartedSandbox = await backend.start(SANDBOX_LIMITS)
    const run = await PythonRun.open(box, INIT, { runMs: 120_000, cellMs: 3_000, helloMs: 30_000 })
    expect(await run.cell({ id: 0, returns: 'value', code: 'while True: pass', args: {} })).toMatchObject({ ended: 'cell-timeout' })
    expect(await box.read()).toBeNull()
    expect(made.length).toBe(before + 1)
    // Not this pod, and not any pod of any run before it in this file.
    for (const name of made) expect(await goneFromCluster(name)).toBe(true)
  }, T)

  test('the runner\'s account can do nothing but make, see, attach to and delete sandbox pods', async () => {
    const ns = settings.namespace
    const denied = async (method: 'GET' | 'POST' | 'DELETE', path: string, body?: unknown) => (await real.request(method, path, body)).status
    expect(await denied('GET', `/api/v1/namespaces/${ns}/secrets`)).toBe(403)
    expect(await denied('GET', '/api/v1/secrets')).toBe(403)
    expect(await denied('GET', `${pods()}`)).toBe(403)
    expect(await denied('GET', '/api/v1/namespaces/kube-system/pods')).toBe(403)
    expect(await denied('GET', '/api/v1/namespaces/officeview/pods')).toBe(403)
    expect(await denied('POST', '/api/v1/namespaces/default/pods', podManifest({ ...settings, namespace: 'default' }, SANDBOX_LIMITS))).toBe(403)
    expect(await denied('POST', '/api/v1/namespaces/officeview/pods', podManifest({ ...settings, namespace: 'officeview' }, SANDBOX_LIMITS))).toBe(403)
    expect(await denied('POST', `/api/v1/namespaces/${ns}/serviceaccounts/default/token`, { apiVersion: 'authentication.k8s.io/v1', kind: 'TokenRequest', spec: {} })).toBe(403)
    expect(await denied('POST', `/api/v1/namespaces/${ns}/configmaps`, { apiVersion: 'v1', kind: 'ConfigMap', metadata: { name: 'x' } })).toBe(403)
    expect(await denied('DELETE', `/apis/networking.k8s.io/v1/namespaces/${ns}/networkpolicies/python-sandbox-deny-all`)).toBe(403)
  }, T)

  test('the sandbox namespace takes only sandbox pods, even from the runner', async () => {
    const good = () => podManifest(settings, SANDBOX_LIMITS) as any
    const refused = async (change: (pod: any) => void) => {
      const pod = good()
      change(pod)
      const out = await real.request('POST', pods(), pod)
      // A pod that was let in is a finding; it is still deleted, so that it is not left running.
      if (out.status === 201) await real.request('DELETE', `${pods()}/${out.body.metadata.name}?gracePeriodSeconds=0`)
      return out.status
    }
    const no = [400, 403, 422]
    // Without the sandboxed RuntimeClass the pod would share the node's kernel.
    expect(no).toContain(await refused(pod => { delete pod.spec.runtimeClassName }))
    expect(no).toContain(await refused(pod => { pod.spec.containers[0].securityContext.privileged = true }))
    expect(no).toContain(await refused(pod => { pod.spec.hostNetwork = true }))
    expect(no).toContain(await refused(pod => { pod.spec.hostPID = true }))
    expect(no).toContain(await refused(pod => { pod.spec.securityContext.runAsUser = 0; pod.spec.securityContext.runAsNonRoot = false }))
    expect(no).toContain(await refused(pod => { pod.spec.volumes.push({ name: 'host', hostPath: { path: '/' } }) }))
    expect(no).toContain(await refused(pod => { pod.spec.automountServiceAccountToken = true }))
    expect(no).toContain(await refused(pod => { pod.spec.containers[0].securityContext.capabilities = { add: ['SYS_ADMIN'] } }))
    expect(no).toContain(await refused(pod => { pod.spec.containers[0].env = [{ name: 'X', value: 'y' }] }))
    // The pod the runner really makes is let in.
    const out = await real.request('POST', pods(), good())
    expect(out.status).toBe(201)
    await real.request('DELETE', `${pods()}/${out.body.metadata.name}?gracePeriodSeconds=0`)
    expect(await goneFromCluster(out.body.metadata.name)).toBe(true)
  }, T)
})
