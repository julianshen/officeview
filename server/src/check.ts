/**
 * The `check` command: everything a start would need, looked at without serving anyone. For a CI step, or an init
 * container before the server's own.
 *
 * It reads the same settings as `serve`, then looks at what they point to: the hooks, the canvas backend, the font
 * pack, the Chinese, Japanese and Korean fonts of the host, ffmpeg and the audit store. A problem that would stop
 * the server, or refuse every session, fails the check. One that only takes a feature away (no ffmpeg: no audio) is
 * a warning. It prints no key, secret or token.
 */
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { AuditStore } from './audit-store'
import { drawsCjk, serverBackend } from './backend'
import { serverTag } from './cjk-fonts'
import { loadConfig, type ServerConfig } from './config'
import { loadPack, PACK_DIR } from './fonts'
import { errorText } from './log'
import { probeFfmpeg } from './media/ffmpeg'
import { loadHooksModule } from './module-hooks'
import { BUNDLED, canvasPackageJson } from './paths'
import { layoutFingerprint } from './render'
import { SERVER_VERSION } from './version'

export type CheckStatus = 'ok' | 'warn' | 'fail'
export interface CheckItem { name: string; status: CheckStatus; detail: string }
export interface CheckReport {
  ok: boolean
  items: CheckItem[]
  /** What the layout fingerprint is made of: two servers that differ in any of these draw a page differently, and
   * a page served by one cannot be traced by the other. */
  fingerprint?: { officeview: string; canvas: string; fontPack: string; language: string; region: string; officeMath: boolean; value: string }
}

const versionAt = (path: string): string => (JSON.parse(readFileSync(path, 'utf8')) as { version: string }).version

export async function runCheck(argv: readonly string[], env: Record<string, string | undefined> = process.env): Promise<CheckReport> {
  const items: CheckItem[] = []
  const add = (name: string, status: CheckStatus, detail: string) => { items.push({ name, status, detail }) }
  const report = (fingerprint?: CheckReport['fingerprint']): CheckReport => ({ ok: !items.some((i) => i.status === 'fail'), items, ...(fingerprint ? { fingerprint } : {}) })

  let config: ServerConfig
  try { config = loadConfig(env, argv) } catch (e) {
    add('settings', 'fail', errorText(e))
    return report()
  }
  add('settings', 'ok', `port ${config.port}, ${config.demo ? 'demo' : 'production'} mode, key generation ${config.keyring.current}${config.ephemeral ? ' (a key made for this run only)' : ''}`)

  const origins = config.originAllowlist
  if (origins.length) add('origins', 'ok', origins.join(', '))
  else if (config.demo) add('origins', 'ok', 'http://localhost:5173 (the demo default)')
  else add('origins', 'fail', 'no allowed origin: pass --origin or set OV_STREAM_ORIGINS')

  if (config.hooks.kind === 'callback') add('hooks', 'ok', `HTTP callback to ${new URL(config.hooks.url).origin}, documents from ${config.hooks.docHosts.join(', ')}`)
  else if (config.hooks.kind === 'module') {
    try { await loadHooksModule(config.hooks.path); add('hooks', 'ok', `module ${config.hooks.path}`) } catch (e) { add('hooks', 'fail', errorText(e)) }
  } else if (config.demo) add('hooks', 'ok', 'the demo hooks')
  else add('hooks', 'warn', 'neither OV_AUTH_URL nor OV_HOOKS is set: every viewer is admitted to every file in the document directory')

  if (!config.demo && !config.trustedProxies.length) add('client address', 'warn', 'OV_TRUSTED_PROXIES is not set: behind a proxy or gateway every viewer is recorded, and limited, under its address')
  else add('client address', 'ok', config.trustedProxies.length ? `forwarded addresses are believed from ${config.trustedProxies.length} range(s)` : 'the socket address')

  let fingerprint: CheckReport['fingerprint']
  try {
    const pack = loadPack()
    const missing = pack.faces.filter((f) => !existsSync(join(PACK_DIR, f.file)))
    if (missing.length) add('font pack', 'fail', `${missing.length} of ${pack.faces.length} font files are missing from ${PACK_DIR}`)
    else add('font pack', 'ok', `version ${pack.version}, ${pack.faces.length} faces`)
    const backend = serverBackend(pack)
    backend.createCanvas(8, 8).getContext('2d')
    const canvas = versionAt(canvasPackageJson())
    add('canvas', 'ok', `@napi-rs/canvas ${canvas}`)
    const without = (['直', 'あ', '한'] as const).filter((ch) => !drawsCjk(backend, ch))
    if (without.length) add('Chinese, Japanese and Korean fonts', 'warn', 'this host has no font for some of these scripts: such text is drawn as empty boxes (install Noto CJK)')
    else add('Chinese, Japanese and Korean fonts', 'ok', 'present')
    const options = { officeMath: config.officeMath, ...(config.region ? { region: config.region } : {}) }
    fingerprint = {
      officeview: SERVER_VERSION, canvas, fontPack: String(pack.version), language: serverTag(env), region: config.region ?? 'en-US', officeMath: config.officeMath,
      value: layoutFingerprint('visible-only', options),
    }
  } catch (e) { add('canvas', 'fail', errorText(e)) }

  const probe = await probeFfmpeg(config.media)
  if (probe.ok) add('ffmpeg', 'ok', `${probe.info.ffmpeg} (${probe.info.version})`)
  else if (probe.reason === 'off') add('ffmpeg', 'ok', 'media is off (OV_MEDIA=off)')
  else add('ffmpeg', 'warn', `not usable (${probe.reason}): slideshows play without audio`)

  try {
    const store = AuditStore.open(config.auditDb)
    try { store.probeWritable() } finally { store.close() }
    add('audit store', 'ok', config.auditDb === ':memory:' ? 'in memory (demo)' : config.auditDb)
  } catch (e) { add('audit store', 'fail', `${config.auditDb}: ${errorText(e)}`) }

  add('package', 'ok', `officeview-server ${SERVER_VERSION}${BUNDLED ? '' : ' (from a checkout)'}${config.image ? `, image ${config.image}` : ''}`)
  return report(fingerprint)
}

const LABEL: Record<CheckStatus, string> = { ok: 'ok  ', warn: 'warn', fail: 'FAIL' }

/** The report as lines for a person. */
export function checkText(r: CheckReport): string {
  const lines = r.items.map((i) => `${LABEL[i.status]}  ${i.name}: ${i.detail}`)
  const f = r.fingerprint
  if (f) lines.push('', 'layout fingerprint', `  officeview ${f.officeview}, canvas ${f.canvas}, font pack ${f.fontPack}, language ${f.language}, region ${f.region}, equations as math ${f.officeMath ? 'on' : 'off'}`, `  ${f.value}`)
  lines.push('', r.ok ? 'check passed' : 'check failed')
  return lines.join('\n')
}
