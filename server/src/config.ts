/** Server configuration (spec §9.1 `config.ts`): keys and flags, fail-closed. */
import { loadKeyring, type Keyring } from './keyring'
import { REGION_TAGS, resolveRegion } from '../../src/xlsx/region'
import { parseCidrs, type Cidr } from './client-ip'

export class ConfigError extends Error {
  constructor(readonly code: 'missing-key' | 'bad-key' | 'bad-arg' | 'missing-audit' | 'bad-hooks', message: string) {
    super(message)
    this.name = 'ConfigError'
  }
}

export interface ServerConfig {
  port: number
  demo: boolean
  docDir: string
  originAllowlist: string[]
  keyring: Keyring
  /** Durable audit store path (`OV_AUDIT_DB`); `':memory:'` under `--demo`. */
  auditDb: string
  /** True when `--demo` generated the key: sessions die with the process. */
  ephemeral: boolean
  /**
   * Piece 4 (spec §7, owner decision 1): `strictMarks` (`--strict-marks` or `OV_STRICT_MARKS=1`) plays every moving
   * step `composited`, so the visible mark never leaves its page anchor. Off by default (the mark moves with a mover).
   */
  animation: { strictMarks: boolean }
  /**
   * Piece 5 (spec §4.2): `OV_MEDIA` (`on` | `off`, default `on`), `OV_FFMPEG` (default `ffmpeg` on PATH) and
   * `OV_FFPROBE` (default the `ffprobe` next to the resolved ffmpeg). Passed to `probeFfmpeg` at startup; a failed
   * probe or `off` means `can.media: false`.
   */
  media: { OV_MEDIA: 'on' | 'off'; OV_FFMPEG?: string; OV_FFPROBE?: string }
  /** Equations drawn as math, in Word, PowerPoint and Excel pages (`OV_OFFICE_MATH`, 0 or 1, default 0): passed to the pool, and part of every document's layout fingerprint. */
  officeMath: boolean
  /** The regional settings sheets are read with (`OV_REGION`, a BCP 47 tag of a supported region; default United States, left unset). */
  region?: string
  /**
   * Where `authorize` and `resolveDocument` come from. `directory` (no setting): the hooks of `demo-hooks.ts`, which
   * serve `--doc-dir` by bare file name. `callback`: `OV_AUTH_URL` with `OV_AUTH_SECRET` (at least 16 characters),
   * `OV_DOC_HOSTS` (comma-separated `host` or `host:port`, at least one) and `OV_DOC_MAX_MB` (default 256); see
   * `callback-hooks.ts`. `module`: `OV_HOOKS=<absolute path>`; see `module-hooks.ts`. Setting both `OV_AUTH_URL` and
   * `OV_HOOKS`, or either under `--demo`, is an error.
   */
  hooks: HooksConfig
  /** `OV_TRUSTED_PROXIES`: comma-separated addresses or CIDR ranges whose `X-Forwarded-For` is believed
   * (`client-ip.ts`). Empty (unset): the socket address is the reader's address. */
  trustedProxies: Cidr[]
  /**
   * Process limits, each a positive integer; left out, the defaults in code apply. `OV_WORKERS` (1 to 64; default half
   * the cores, at most 8), `OV_MAX_SOCKETS` (1 to 65535; default 256), `OV_RENDER_CACHE_MB` (default 512) and
   * `OV_DOCUMENT_CACHE_MB` (default 1024), both 16 to 1048576.
   */
  limits: { workers?: number; maxSockets?: number; renderCacheBytes?: number; documentCacheBytes?: number }
}

export type HooksConfig =
  | { kind: 'directory' }
  | { kind: 'callback'; url: string; secret: string; docHosts: string[]; docMaxBytes: number }
  | { kind: 'module'; path: string }

const MIB = 1024 * 1024

/** `env[name]` as an integer in `[min, max]`, or undefined when unset; anything else refuses. */
function intSetting(env: Record<string, string | undefined>, name: string, min: number, max: number): number | undefined {
  const raw = env[name]
  if (raw === undefined || raw === '') return undefined
  const n = Number(raw)
  if (!/^\d+$/.test(raw) || !Number.isSafeInteger(n) || n < min || n > max) throw new ConfigError('bad-arg', `${name} must be a whole number from ${min} to ${max}`)
  return n
}

const list = (raw: string | undefined) => (raw ?? '').split(',').map((s) => s.trim()).filter(Boolean)

function loadHooks(env: Record<string, string | undefined>, demo: boolean): HooksConfig {
  const url = env.OV_AUTH_URL, path = env.OV_HOOKS
  if (!url && !path) {
    for (const name of ['OV_AUTH_SECRET', 'OV_DOC_HOSTS', 'OV_DOC_MAX_MB']) if (env[name]) throw new ConfigError('bad-hooks', `${name} is set without OV_AUTH_URL`)
    return { kind: 'directory' }
  }
  if (demo) throw new ConfigError('bad-hooks', '--demo serves its own hooks: unset OV_AUTH_URL and OV_HOOKS')
  if (url && path) throw new ConfigError('bad-hooks', 'set OV_AUTH_URL or OV_HOOKS, not both')
  if (path) {
    if (!path.startsWith('/')) throw new ConfigError('bad-hooks', 'OV_HOOKS must be an absolute path')
    return { kind: 'module', path }
  }
  let parsed: URL
  try { parsed = new URL(url!) } catch { throw new ConfigError('bad-hooks', 'OV_AUTH_URL is not a URL') }
  if ((parsed.protocol !== 'https:' && parsed.protocol !== 'http:') || parsed.username || parsed.password) throw new ConfigError('bad-hooks', 'OV_AUTH_URL must be an http or https URL without credentials')
  const secret = env.OV_AUTH_SECRET ?? ''
  if (secret.length < 16) throw new ConfigError('bad-hooks', 'OV_AUTH_SECRET must be at least 16 characters')
  const docHosts = list(env.OV_DOC_HOSTS).map((h) => h.toLowerCase())
  if (!docHosts.length) throw new ConfigError('bad-hooks', 'OV_DOC_HOSTS must name at least one host documents are fetched from')
  for (const h of docHosts) {
    let host = ''
    try { host = new URL(`http://${h}`).host } catch { /* refused below */ }
    if (host !== h) throw new ConfigError('bad-hooks', `OV_DOC_HOSTS: ${h} is not a host or host:port`)
  }
  const docMaxBytes = (intSetting(env, 'OV_DOC_MAX_MB', 1, 4096) ?? 256) * MIB
  return { kind: 'callback', url: parsed.href, secret, docHosts, docMaxBytes }
}

/**
 * TEST-ONLY server options (the parity harness, piece 4 Task 14). Set only by the code that builds the server; never
 * read from the config file, the environment or an `AuthDecision` (an `authorize` hook cannot turn Layer-1 off).
 * `forensicOff`: show assets ship without Layer-1 (audited `unmarked`, reason `forensic-off`).
 */
export interface TestOnlyOptions { forensicOff?: boolean }

function flag(argv: readonly string[], name: string): string | undefined {
  const i = argv.indexOf(name)
  if (i === -1) return undefined
  const v = argv[i + 1]
  if (v === undefined || v.startsWith('--')) throw new ConfigError('bad-arg', `${name} needs a value`)
  return v
}

export function loadConfig(env: Record<string, string | undefined>, argv: readonly string[]): ServerConfig {
  const demo = argv.includes('--demo')
  const portArg = flag(argv, '--port') ?? env.PORT ?? '8787'
  const port = Number(portArg)
  if (!Number.isInteger(port) || port < 0 || port > 65535) throw new ConfigError('bad-arg', `bad port ${portArg}`)
  const origins = [...(flag(argv, '--origin')?.split(',') ?? []), ...(env.OV_STREAM_ORIGINS?.split(',') ?? [])].map((s) => s.trim()).filter(Boolean)
  const docDir = flag(argv, '--doc-dir') ?? env.OV_STREAM_DOC_DIR ?? ''
  const { keyring, ephemeral } = loadKeyring(env, demo)
  const auditDb = demo ? ':memory:' : env.OV_AUDIT_DB ?? ''
  if (!auditDb) throw new ConfigError('missing-audit', 'OV_AUDIT_DB=<path> is required outside --demo')
  const strict = env.OV_STRICT_MARKS
  if (strict !== undefined && strict !== '0' && strict !== '1') throw new ConfigError('bad-arg', 'OV_STRICT_MARKS must be 0 or 1')
  const animation = { strictMarks: argv.includes('--strict-marks') || strict === '1' }
  const mediaMode = env.OV_MEDIA ?? 'on'
  if (mediaMode !== 'on' && mediaMode !== 'off') throw new ConfigError('bad-arg', 'OV_MEDIA must be on or off')
  const media: ServerConfig['media'] = { OV_MEDIA: mediaMode }
  if (env.OV_FFMPEG) media.OV_FFMPEG = env.OV_FFMPEG
  if (env.OV_FFPROBE) media.OV_FFPROBE = env.OV_FFPROBE
  const math = env.OV_OFFICE_MATH
  if (math !== undefined && math !== '0' && math !== '1') throw new ConfigError('bad-arg', 'OV_OFFICE_MATH must be 0 or 1')
  const regionTag = env.OV_REGION, region = regionTag ? resolveRegion(regionTag) : undefined
  if (regionTag && !region) throw new ConfigError('bad-arg', `OV_REGION must be one of ${REGION_TAGS.join(', ')}`)
  const hooks = loadHooks(env, demo)
  let trustedProxies: Cidr[]
  try { trustedProxies = parseCidrs(list(env.OV_TRUSTED_PROXIES)) } catch (e) { throw new ConfigError('bad-arg', `OV_TRUSTED_PROXIES: ${(e as Error).message}`) }
  const workers = intSetting(env, 'OV_WORKERS', 1, 64), maxSockets = intSetting(env, 'OV_MAX_SOCKETS', 1, 65535)
  const renderMb = intSetting(env, 'OV_RENDER_CACHE_MB', 16, 1048576), documentMb = intSetting(env, 'OV_DOCUMENT_CACHE_MB', 16, 1048576)
  const limits: ServerConfig['limits'] = { ...(workers !== undefined ? { workers } : {}), ...(maxSockets !== undefined ? { maxSockets } : {}), ...(renderMb !== undefined ? { renderCacheBytes: renderMb * MIB } : {}), ...(documentMb !== undefined ? { documentCacheBytes: documentMb * MIB } : {}) }
  return { port, demo, docDir, originAllowlist: origins, keyring, auditDb, ephemeral, animation, media, officeMath: math === '1', ...(region && region !== 'en-US' ? { region } : {}), hooks, trustedProxies, limits }
}
