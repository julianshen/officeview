/**
 * Demo stream server (Stage 1c). WS-only: `ws://host:port/stream?doc=<name>`.
 *
 *   bun run stream:demo                       # --demo, corpus/, ephemeral key
 *   OV_STREAM_KEY=<base64 32 B> OV_AUDIT_DB=/var/lib/ov/audit.db bun --preload ./scripts/stream-s0/napi-preload.ts \
 *     server/src/main.ts --doc-dir ./docs-to-serve --origin https://app.example
 */
import { PythonRuns } from './python/runs'
import { AuditTable } from './audit'
import { AuditStore } from './audit-store'
import { callbackHooks } from './callback-hooks'
import { ConfigError, loadConfig } from './config'
import { demoHooks } from './demo-hooks'
import { deriveKeys } from './keys'
import { errorText, log, setLogFormat } from './log'
import type { Authorize, ResolveDocument } from './hooks'
import { loadHooksModule } from './module-hooks'
import { startOpsServer, type OpsSnapshot } from './ops'
import { createMediaServices, MEDIA_ENABLED_DEFAULT } from './media/services'
import { BUNDLED } from './paths'
import { Pool } from './pool'
import { SERVER_VERSION } from './version'
import { createStreamServer } from './ws'

/** `given`: the host's own hooks (the library's `createStreamServer`), in place of the ones the settings name. */
export async function startServer(argv: readonly string[], env: Record<string, string | undefined> = process.env, given?: { authorize: Authorize; resolveDocument: ResolveDocument }) {
  const config = loadConfig(env, argv)
  // Two answers to "who may view" is a mistake, and guessing which one was meant could admit the wrong viewers.
  if (given && (config.hooks.kind !== 'directory' || config.demo)) throw new ConfigError('bad-hooks', 'hooks were passed in code: unset OV_AUTH_URL and OV_HOOKS, and do not pass --demo')
  setLogFormat(config.logFormat)
  if (config.ephemeral) log('warn', 'stream', 'EPHEMERAL KEY — sessions die with this process')
  const origins = config.originAllowlist.length ? config.originAllowlist : config.demo ? ['http://localhost:5173'] : []
  if (!origins.length) throw new Error('no allowed origin: pass --origin or OV_STREAM_ORIGINS')
  // The host's hooks, before anything is opened: a module that cannot be loaded stops the start.
  const hooks = given ? given : config.hooks.kind === 'callback' ? callbackHooks(config.hooks) : config.hooks.kind === 'module' ? await loadHooksModule(config.hooks.path) : demoHooks(config)
  const keys = await deriveKeys(config.keyring.keys.get(config.keyring.current)!, config.keyring.current)
  const store = AuditStore.open(config.auditDb), audit = new AuditTable({ store })
  // §9.3 retention: expire at startup, then hourly.
  const expire = () => audit.expire(Math.floor(Date.now() / 1000))
  expire()
  const expiry = setInterval(() => { try { expire() } catch (e) { log('error', 'audit', 'expiry failed', { error: errorText(e) }) } }, 3600_000); expiry.unref()
  // Piece 5: the ffmpeg startup probe and the process's one media temp dir, admission class and encode cache. Fails
  // closed (no `info`: media unavailable). Off (D18's off path) it probes nothing and touches no disk, and the pool
  // gets no media config, so its workers never probe.
  const media = await createMediaServices({ env: config.media, enabled: MEDIA_ENABLED_DEFAULT })
  const pool = new Pool({ ...(config.limits.workers !== undefined ? { workers: config.limits.workers } : {}), ...(media.info ? { media: { info: media.info, dir: media.temp.dir } } : {}), ...(config.officeMath ? { officeMath: true } : {}), ...(config.region ? { region: config.region } : {}) })
  // Python cells: off unless `OV_PYTHON` says otherwise (and then `OV_PYTHON_RUNNER` is set, or the config refused).
  const python = config.python.mode !== 'off' && config.python.runner ? new PythonRuns({ mode: config.python.mode, runner: config.python.runner, ...(config.region ? { region: config.region } : {}) }) : undefined
  if (python) console.error(`[python] Python cells are run (${config.python.mode}) through the runner service at ${config.python.runner}`)
  const stream = createStreamServer({ keys, originAllowlist: origins, pool, audit, ...(python ? { python } : {}), animation: config.animation, media: { enabled: MEDIA_ENABLED_DEFAULT, ...(media.info ? { info: media.info } : {}), services: media }, serverInfo: { version: SERVER_VERSION, ...(config.image ? { image: config.image } : {}) }, trustedProxies: config.trustedProxies, ...(config.limits.maxSockets !== undefined ? { maxSockets: config.limits.maxSockets } : {}), ...(config.limits.renderCacheBytes !== undefined ? { renderCacheBytes: config.limits.renderCacheBytes } : {}), ...(config.limits.documentCacheBytes !== undefined ? { documentCacheBytes: config.limits.documentCacheBytes } : {}), ...hooks })
  const server = Bun.serve({ port: config.port, fetch: stream.fetch as never, websocket: stream.websocket as never })
  const snapshot = (): OpsSnapshot => {
    const s = stream.stats()
    return {
      version: SERVER_VERSION, draining: s.draining, sockets: s.sockets, sessions: s.sessions, documents: s.docs,
      renderCache: s.cache,
      pool: { workers: s.pool.workers.filter((w) => !w.closed && w.loaded).length, running: s.pool.running, queued: s.pool.queued, reservedBytes: s.pool.reserved, recycled: s.pool.recycled, retired: s.pool.retired },
      sessionsOpened: s.counters.sessionsOpened, closes: s.counters.closes, upgradesRefused: s.counters.upgradesRefused,
    }
  }
  /** Why no new session can be served now, or undefined. The audit store is probed for a write, since a session
   * whose row cannot be written is refused anyway. */
  const notReady = (): string | undefined => {
    if (stream.draining) return 'draining'
    // Loaded, not only started: a worker whose load stalls holds its slot and can render nothing. A worker that
    // died is started again here, since a server that is not ready gets no job that would do it.
    const workers = pool.stats().workers
    if (workers.some((w) => w.closed)) pool.revive()
    if (!workers.some((w) => !w.closed && w.loaded)) return 'no-render-worker'
    try { store.probeWritable() } catch { return 'audit-store-not-writable' }
    return undefined
  }
  const ops = config.metricsPort !== undefined ? startOpsServer({ port: config.metricsPort, snapshot, notReady }) : undefined
  let stopped: Promise<void> | undefined
  return {
    server, stream, pool, origins, media, ops, snapshot, notReady,
    /** SIGTERM: readiness fails and new sockets are refused at once; open sessions go on for the drain window
     * (`OV_DRAIN_SECONDS`), then are closed with 1012, and the server stops. */
    async shutdown(windowMs: number = config.drainSeconds * 1000): Promise<void> {
      await stream.drain(windowMs)
      await this.stop()
    },
    /** Stops serving at once; the returned promise settles once the pool's workers have closed and then the media
     * queues, cache and temp dir are gone (media closes after the workers, which may still hold staged media files). */
    stop(): Promise<void> {
      return stopped ??= (async () => {
        server.stop(true)
        ops?.stop(true)
        const workersClosed = pool.dispose()
        clearInterval(expiry)
        await workersClosed
        store.close()
        await media.close()
      })()
    },
  }
}

/** The `serve` command: starts the server, and stops it on SIGTERM or SIGINT after the drain. */
export async function serve(argv: readonly string[]): Promise<void> {
  // A start that fails says so in the log's own format: a collector reading JSON lines gets one, not a stack trace.
  const s = await startServer(argv).catch((e: unknown) => {
    if (process.env.OV_LOG_FORMAT !== 'json') throw e
    setLogFormat('json')
    log('error', 'stream', 'failed to start', { error: errorText(e) })
    process.exit(1)
  })
  log('info', 'stream', `ws://localhost:${s.server.port}/stream?doc=<file> · origins ${s.origins.join(', ')}`, { port: s.server.port })
  if (s.ops) log('info', 'ops', `http://localhost:${s.ops.port}/healthz /readyz /metrics`, { port: s.ops.port })
  // A platform stops the process with SIGTERM (Ctrl-C sends SIGINT): drain, then stop. A second signal stops now.
  let signalled = false
  for (const signal of ['SIGTERM', 'SIGINT'] as const) {
    process.on(signal, () => {
      if (signalled) process.exit(1)
      signalled = true
      log('info', 'stream', `${signal}: draining`, { signal })
      s.shutdown().then(() => process.exit(0), (e) => { log('error', 'stream', 'shutdown failed', { error: errorText(e) }); process.exit(1) })
    })
  }
}

// From a checkout this file is run directly. In the package it is part of the bundle, whose command is `cli.ts`.
if (import.meta.main && !BUNDLED) await serve(process.argv.slice(2))
