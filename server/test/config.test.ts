import { describe, expect, it } from 'bun:test'
import { ConfigError, loadConfig } from '../src/config'
import { deriveKeys, docRefOf } from '../src/keys'

const key = (n: number) => btoa(String.fromCharCode(...new Uint8Array(n).fill(7)))

describe('config', () => {
  it('refuses to start outside --demo without a key', () => {
    expect(() => loadConfig({}, [])).toThrow(ConfigError)
    try { loadConfig({}, []) } catch (e) { expect((e as ConfigError).code).toBe('missing-key') }
  })
  it('rejects a key that is not 32 bytes', () => {
    try { loadConfig({ OV_STREAM_KEY: key(16) }, []); throw new Error('no throw') } catch (e) { expect((e as ConfigError).code).toBe('bad-key') }
  })
  it('demo without a key generates an ephemeral 32-byte key', () => {
    const c = loadConfig({}, ['--demo', '--origin', 'http://a,http://b', '--doc-dir', 'corpus'])
    expect(c.keyring.keys.get(1)!.length).toBe(32)
    expect(c.ephemeral).toBe(true)
    expect(c.originAllowlist).toEqual(['http://a', 'http://b'])
    expect(c.docDir).toBe('corpus')
  })
  it('refuses to start outside --demo without OV_AUDIT_DB; demo keeps an in-memory store', () => {
    try { loadConfig({ OV_STREAM_KEY: key(32) }, []); throw new Error('no throw') } catch (e) { expect((e as ConfigError).code).toBe('missing-audit') }
    expect(loadConfig({ OV_STREAM_KEY: key(32), OV_AUDIT_DB: '/var/ov/audit.db' }, []).auditDb).toBe('/var/ov/audit.db')
    expect(loadConfig({ OV_AUDIT_DB: '/var/ov/audit.db' }, ['--demo']).auditDb).toBe(':memory:')
  })
  it('animation.strictMarks: off by default; --strict-marks or OV_STRICT_MARKS=1 turns it on; another value refuses', () => {
    expect(loadConfig({}, ['--demo']).animation).toEqual({ strictMarks: false })
    expect(loadConfig({}, ['--demo', '--strict-marks']).animation).toEqual({ strictMarks: true })
    expect(loadConfig({ OV_STRICT_MARKS: '1' }, ['--demo']).animation).toEqual({ strictMarks: true })
    try { loadConfig({ OV_STRICT_MARKS: 'yes' }, ['--demo']); throw new Error('no throw') } catch (e) { expect((e as ConfigError).code).toBe('bad-arg') }
  })
  it('Python cells: off by default; a mode needs a runner socket, and no other way to run is accepted', () => {
    expect(loadConfig({}, ['--demo']).python).toEqual({ mode: 'off' })
    expect(loadConfig({ OV_PYTHON_RUNNER: '/run/ovpy/runner.sock' }, ['--demo']).python).toEqual({ mode: 'off', runner: '/run/ovpy/runner.sock' })
    expect(loadConfig({ OV_PYTHON: 'missing', OV_PYTHON_RUNNER: '/run/ovpy/runner.sock' }, ['--demo']).python).toEqual({ mode: 'missing', runner: '/run/ovpy/runner.sock' })
    expect(loadConfig({ OV_PYTHON: 'always', OV_PYTHON_RUNNER: '/run/ovpy/runner.sock' }, ['--demo']).python.mode).toBe('always')
    for (const env of [{ OV_PYTHON: 'on' }, { OV_PYTHON: 'missing' }, { OV_PYTHON: 'always', OV_PYTHON_RUNNER: '' }, { OV_PYTHON: 'always', OV_PYTHON_RUNNER: 'runner.sock' }, { OV_PYTHON: 'always', OV_PYTHON_RUNNER: 'https://runner.internal' }, { OV_PYTHON_RUNNER: 'http://runner' }])
      try { loadConfig(env, ['--demo']); throw new Error('no throw') } catch (e) { expect((e as ConfigError).code).toBe('bad-arg') }
  })

  it('media: OV_MEDIA on by default, off accepted, another value refuses; OV_FFMPEG/OV_FFPROBE pass through', () => {
    expect(loadConfig({}, ['--demo']).media).toEqual({ OV_MEDIA: 'on' })
    expect(loadConfig({ OV_MEDIA: 'off', OV_FFMPEG: '/opt/ff/ffmpeg', OV_FFPROBE: '/opt/ff/ffprobe' }, ['--demo']).media)
      .toEqual({ OV_MEDIA: 'off', OV_FFMPEG: '/opt/ff/ffmpeg', OV_FFPROBE: '/opt/ff/ffprobe' })
    try { loadConfig({ OV_MEDIA: 'yes' }, ['--demo']); throw new Error('no throw') } catch (e) { expect((e as ConfigError).code).toBe('bad-arg') }
  })
  it('a supplied key is used and not ephemeral', () => {
    const c = loadConfig({ OV_STREAM_KEY: key(32), OV_AUDIT_DB: ':memory:' }, [])
    expect(c.ephemeral).toBe(false)
    expect(c.keyring.keys.get(1)![0]).toBe(7)
  })
})

describe('docRef', () => {
  it('is 24 hex chars, stable per bytes, keyed by the master', async () => {
    const a = await deriveKeys(new Uint8Array(32).fill(1))
    const b = await deriveKeys(new Uint8Array(32).fill(2))
    const bytes = new TextEncoder().encode('document')
    const r1 = await docRefOf(a.kDoc, bytes)
    expect(r1).toMatch(/^[0-9a-f]{24}$/)
    expect(await docRefOf(a.kDoc, bytes)).toBe(r1)
    expect(await docRefOf(b.kDoc, bytes)).not.toBe(r1)
    expect(await docRefOf(a.kDoc, new TextEncoder().encode('other'))).not.toBe(r1)
  })
})

describe('deployment settings', () => {
  const base = { OV_STREAM_KEY: key(32), OV_AUDIT_DB: ':memory:' }
  const code = (env: Record<string, string>, argv: string[] = []) => { try { loadConfig({ ...base, ...env }, argv); return 'ok' } catch (e) { return (e as ConfigError).code } }

  it('hooks: the directory hooks by default; a callback needs its secret and document hosts', () => {
    expect(loadConfig(base, []).hooks).toEqual({ kind: 'directory' })
    const cb = { OV_AUTH_URL: 'https://app.example/ov/authorize', OV_AUTH_SECRET: 's'.repeat(16), OV_DOC_HOSTS: 'Files.Example.com, minio.storage.svc:9000' }
    expect(loadConfig({ ...base, ...cb }, []).hooks).toEqual({ kind: 'callback', url: 'https://app.example/ov/authorize', secret: 's'.repeat(16), docHosts: ['files.example.com', 'minio.storage.svc:9000'], docMaxBytes: 128 * 1024 * 1024 })
    expect(loadConfig({ ...base, ...cb, OV_DOC_MAX_MB: '8' }, []).hooks).toMatchObject({ docMaxBytes: 8 * 1024 * 1024 })
    expect(code({ ...cb, OV_AUTH_SECRET: 'short' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_DOC_HOSTS: '' })).toBe('bad-hooks')
    // An entry is a host, a host and port (443 and 80 included), or an origin that fixes the scheme.
    expect(loadConfig({ ...base, ...cb, OV_DOC_HOSTS: 'HTTPS://Files.Example.com, files.example.com:443, a.example:80, [::1]:9000' }, []).hooks).toMatchObject({ docHosts: ['https://files.example.com', 'files.example.com:443', 'a.example:80', '[::1]:9000'] })
    for (const bad of ['https://files.example.com/path', 'https://u:p@files.example.com', 'ftp://files.example.com', 'files.example.com:0', 'files.example.com:65536', '::1', 'a b']) expect(code({ ...cb, OV_DOC_HOSTS: bad })).toBe('bad-hooks')
    // The secret travels in a header: no spaces, line breaks or other bytes a header refuses.
    for (const bad of ['s'.repeat(16) + '\n', ' '.repeat(16), 's'.repeat(15) + 'é', 's'.repeat(8) + ' ' + 's'.repeat(8)]) expect(code({ ...cb, OV_AUTH_SECRET: bad })).toBe('bad-hooks')
    // A document is charged 8 times its size, so the largest one is an eighth of the document cache.
    expect(loadConfig({ ...base, ...cb, OV_DOCUMENT_CACHE_MB: '64' }, []).hooks).toMatchObject({ docMaxBytes: 8 * 1024 * 1024 })
    expect(loadConfig({ ...base, ...cb, OV_DOCUMENT_CACHE_MB: '4096', OV_DOC_MAX_MB: '512' }, []).hooks).toMatchObject({ docMaxBytes: 512 * 1024 * 1024 })
    expect(code({ ...cb, OV_DOC_MAX_MB: '129' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_DOCUMENT_CACHE_MB: '64', OV_DOC_MAX_MB: '9' })).toBe('bad-hooks')
    // Set but empty is refused: it must never fall back to the directory hooks, which admit everyone.
    expect(code({ OV_AUTH_URL: '' })).toBe('bad-hooks')
    expect(code({ OV_HOOKS: ' ' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_AUTH_URL: '' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_DOC_HOSTS: 'files.example.com/path' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_AUTH_URL: 'ftp://app.example/x' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_AUTH_URL: 'https://u:p@app.example/x' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_AUTH_URL: 'not a url' })).toBe('bad-hooks')
    expect(code({ ...cb, OV_DOC_MAX_MB: '0' })).toBe('bad-arg')
    expect(code({ OV_AUTH_SECRET: 's'.repeat(16) })).toBe('bad-hooks')
    expect(code({ OV_DOC_HOSTS: 'files.example.com' })).toBe('bad-hooks')
  })
  it('hooks: a module by absolute path; never both, and never under --demo', () => {
    expect(loadConfig({ ...base, OV_HOOKS: '/etc/officeview/hooks.ts' }, []).hooks).toEqual({ kind: 'module', path: '/etc/officeview/hooks.ts' })
    expect(code({ OV_HOOKS: 'hooks.ts' })).toBe('bad-hooks')
    expect(code({ OV_HOOKS: '/h.ts', OV_AUTH_URL: 'https://app.example/x', OV_AUTH_SECRET: 's'.repeat(16), OV_DOC_HOSTS: 'f.example' })).toBe('bad-hooks')
    expect(code({ OV_HOOKS: '/h.ts' }, ['--demo'])).toBe('bad-hooks')
    expect(code({ OV_HOOKS: '/h.ts', OV_DOC_HOSTS: 'f.example' })).toBe('bad-hooks')
  })
  it('trusted proxies: none by default; a bad range refuses', () => {
    expect(loadConfig(base, []).trustedProxies).toEqual([])
    expect(loadConfig({ ...base, OV_TRUSTED_PROXIES: '10.0.0.0/8, fd00::/8' }, []).trustedProxies).toHaveLength(2)
    expect(code({ OV_TRUSTED_PROXIES: '10.0.0.0/40' })).toBe('bad-arg')
    expect(code({ OV_TRUSTED_PROXIES: 'gateway.internal' })).toBe('bad-arg')
  })
  it('limits: unset keeps the defaults in code; each is a whole number in its range', () => {
    expect(loadConfig(base, []).limits).toEqual({})
    expect(loadConfig({ ...base, OV_WORKERS: '2', OV_MAX_SOCKETS: '1000', OV_RENDER_CACHE_MB: '64', OV_DOCUMENT_CACHE_MB: '128' }, []).limits)
      .toEqual({ workers: 2, maxSockets: 1000, renderCacheBytes: 64 * 1024 * 1024, documentCacheBytes: 128 * 1024 * 1024 })
    for (const bad of <Array<Record<string, string>>>[{ OV_WORKERS: '0' }, { OV_WORKERS: '65' }, { OV_WORKERS: '2.5' }, { OV_WORKERS: 'four' }, { OV_MAX_SOCKETS: '-1' }, { OV_MAX_SOCKETS: '65536' }, { OV_RENDER_CACHE_MB: '15' }, { OV_DOCUMENT_CACHE_MB: '1e3' }]) expect(code(bad)).toBe('bad-arg')
  })
})
