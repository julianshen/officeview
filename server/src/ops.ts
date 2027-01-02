/**
 * The operations port (`OV_METRICS_PORT`): health, readiness and metrics for the platform that runs the server.
 * It is a second listener, so the public port stays one WebSocket route, and it is never meant to be routed to
 * readers. Unset, nothing listens.
 *
 *   GET /healthz   200 while the process answers
 *   GET /readyz    200 when new sessions can be served; 503 with the first reason otherwise
 *   GET /metrics   Prometheus text (`metricsText`)
 */
export interface OpsSnapshot {
  version: string
  draining: boolean
  sockets: number
  sessions: number
  documents: number
  renderCache: { entries: number; bytes: number }
  pool: { workers: number; running: number; queued: number; reservedBytes: number; recycled: number; retired: number }
  sessionsOpened: number
  /** Server-initiated closes by name (`auth-failed`, `rate-limited`, …, `superseded`, `service-restart`). */
  closes: Readonly<Record<string, number>>
  /** Upgrades answered without a socket, by HTTP status. */
  upgradesRefused: Readonly<Record<string, number>>
}

export interface OpsOptions {
  port: number
  snapshot: () => OpsSnapshot
  /** undefined when ready, else why not (one short word or phrase). */
  notReady: () => string | undefined
}

const label = (v: string) => v.replace(/\\/g, '\\\\').replace(/"/g, '\\"').replace(/\n/g, '\\n')

/** The snapshot as Prometheus text exposition (version 0.0.4). */
export function metricsText(s: OpsSnapshot): string {
  const out: string[] = []
  const metric = (name: string, type: 'gauge' | 'counter', help: string, samples: Array<[labels: string, value: number]>) => {
    out.push(`# HELP ${name} ${help}`, `# TYPE ${name} ${type}`)
    for (const [labels, value] of samples) out.push(`${name}${labels} ${value}`)
  }
  const one = (value: number): Array<[string, number]> => [['', value]]
  const by = (key: string, counts: Readonly<Record<string, number>>): Array<[string, number]> => Object.keys(counts).sort().map((k) => [`{${key}="${label(k)}"}`, counts[k]!])
  metric('officeview_build_info', 'gauge', 'The server version, as a label.', [[`{version="${label(s.version)}"}`, 1]])
  metric('officeview_draining', 'gauge', '1 while the server refuses new sockets before it stops.', one(s.draining ? 1 : 0))
  metric('officeview_sockets', 'gauge', 'Open WebSocket connections.', one(s.sockets))
  metric('officeview_sessions', 'gauge', 'Live sessions, those inside their resume grace included.', one(s.sessions))
  metric('officeview_documents', 'gauge', 'Documents held open for sessions.', one(s.documents))
  metric('officeview_render_cache_entries', 'gauge', 'Rendered pages and tiles in the render cache.', one(s.renderCache.entries))
  metric('officeview_render_cache_bytes', 'gauge', 'Bytes held by the render cache.', one(s.renderCache.bytes))
  metric('officeview_workers', 'gauge', 'Render workers that are running.', one(s.pool.workers))
  metric('officeview_render_jobs_running', 'gauge', 'Render jobs running now.', one(s.pool.running))
  metric('officeview_render_jobs_queued', 'gauge', 'Render jobs waiting for a worker.', one(s.pool.queued))
  metric('officeview_render_reserved_bytes', 'gauge', 'Memory reserved by running render jobs.', one(s.pool.reservedBytes))
  metric('officeview_worker_recycles_total', 'counter', 'Workers replaced after their page budget.', one(s.pool.recycled))
  metric('officeview_worker_retirements_total', 'counter', 'Workers retired after a job passed its deadline or failed.', one(s.pool.retired))
  metric('officeview_sessions_opened_total', 'counter', 'Sessions opened since start.', one(s.sessionsOpened))
  metric('officeview_closes_total', 'counter', 'Sockets the server closed, by reason.', by('reason', s.closes))
  metric('officeview_upgrades_refused_total', 'counter', 'Connection attempts answered without a socket, by HTTP status.', by('status', s.upgradesRefused))
  return `${out.join('\n')}\n`
}

export function startOpsServer(o: OpsOptions) {
  const text = (body: string, status = 200) => new Response(body, { status, headers: { 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store' } })
  return Bun.serve({
    port: o.port,
    fetch(req) {
      if (req.method !== 'GET' && req.method !== 'HEAD') return text('Method Not Allowed\n', 405)
      const path = new URL(req.url).pathname
      if (path === '/healthz') return text('ok\n')
      if (path === '/readyz') {
        let why: string | undefined
        try { why = o.notReady() } catch { why = 'check-failed' }
        return why === undefined ? text('ready\n') : text(`not ready: ${why}\n`, 503)
      }
      if (path === '/metrics') {
        try { return new Response(metricsText(o.snapshot()), { headers: { 'content-type': 'text/plain; version=0.0.4; charset=utf-8', 'cache-control': 'no-store' } }) } catch { return text('metrics unavailable\n', 500) }
      }
      return text('Not Found\n', 404)
    },
  })
}
