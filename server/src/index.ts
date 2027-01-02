/**
 * `@officeview/stream-server`: the stream server as a library, for a host that runs it inside its own Bun service
 * and answers "who may view" and "which document" in code.
 *
 *   import { createStreamServer } from '@officeview/stream-server'
 *
 *   const server = await createStreamServer({
 *     authorize: async (req) => ({ viewerId: await whoIs(req.token), policy: {} }),
 *     resolveDocument: async (req) => ({ bytes: await load(req.url.searchParams.get('doc')), name: 'report.docx' }),
 *   })
 *   process.on('SIGTERM', () => void server.shutdown().then(() => process.exit(0)))
 *
 * Everything else is the same settings the `officeview-server` command reads (`OV_STREAM_KEY`, `OV_AUDIT_DB`,
 * `OV_STREAM_ORIGINS`, …), from `env` (default: the process's). Bun only.
 */
import { startServer } from './main'
import type { Authorize, ResolveDocument } from './hooks'

export interface StreamServerSetup {
  /** Who the viewer is and what they may do; throwing, or a policy that is not valid, refuses the session. */
  authorize: Authorize
  /** The document for a session, or `null` when there is none. */
  resolveDocument: ResolveDocument
  /** The settings (default `process.env`). `OV_AUTH_URL` and `OV_HOOKS` must be unset: the hooks are these. */
  env?: Record<string, string | undefined>
  /** Command arguments, as `officeview-server serve` takes them (`--port`, `--origin`). Default none. */
  args?: readonly string[]
}

/** A running stream server. */
export interface StreamServer {
  /** The port it listens on (`--port`, `PORT`, default 8787; with `--port 0`, the one the system gave). */
  readonly port: number
  /** The port of `/healthz`, `/readyz` and `/metrics`, when `OV_METRICS_PORT` is set. */
  readonly metricsPort: number | undefined
  /** Why no new session can be served now (`draining`, `no-render-worker`, `audit-store-not-writable`), or
   * undefined when one can. What `/readyz` answers from. */
  notReady(): string | undefined
  /** Refuses new viewers at once, lets open sessions go on for `windowMs` (default `OV_DRAIN_SECONDS`), closes the
   * rest with 1012 (the viewer opens a new session by itself), and stops. For SIGTERM. */
  shutdown(windowMs?: number): Promise<void>
  /** Stops now; settles once the render workers have closed. */
  stop(): Promise<void>
}

/** Starts the stream server with the host's own hooks. */
export async function createStreamServer(setup: StreamServerSetup): Promise<StreamServer> {
  const s = await startServer(setup.args ?? [], setup.env ?? process.env, { authorize: setup.authorize, resolveDocument: setup.resolveDocument })
  return {
    port: s.server.port ?? 0, metricsPort: s.ops?.port,
    notReady: () => s.notReady(),
    shutdown: (windowMs) => s.shutdown(windowMs),
    stop: () => s.stop(),
  }
}

export type { AuthDecision, AuthRequest, Authorize, ResolveDocument, EffectivePolicy } from './hooks'
export { ConfigError } from './config'
export { HooksModuleError } from './module-hooks'
export { runCheck, checkText, type CheckItem, type CheckReport, type CheckStatus } from './check'
export { SERVER_VERSION } from './version'
