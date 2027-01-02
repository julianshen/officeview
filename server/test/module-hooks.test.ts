import { afterAll, describe, expect, it } from 'bun:test'
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { HooksModuleError, loadHooksModule } from '../src/module-hooks'

const dir = mkdtempSync(join(tmpdir(), 'ov-hooks-'))
afterAll(() => rmSync(dir, { recursive: true, force: true }))
const file = (name: string, source: string) => { const p = join(dir, name); writeFileSync(p, source); return p }

describe('mounted hooks module (OV_HOOKS)', () => {
  it('loads a TypeScript file that exports both hooks', async () => {
    const p = file('good.ts', `export const authorize = async (req: { token?: string }) => (req.token === 'ok' ? { viewerId: 'v', policy: {} } : null)\nexport async function resolveDocument() { return { bytes: new Uint8Array([1, 2, 3]), name: 'a.docx' } }\n`)
    const hooks = await loadHooksModule(p)
    const req = { headers: new Headers(), ip: '1.1.1.1', url: new URL('ws://x/stream') }
    expect(await hooks.authorize({ ...req, token: 'ok' })).toEqual({ viewerId: 'v', policy: {} })
    expect(await hooks.authorize(req)).toBeNull()
    expect((await hooks.resolveDocument(req, { policy: {} }))?.name).toBe('a.docx')
  })
  it('refuses a relative path, a missing file, a file that does not parse and a missing export', async () => {
    const fails = async (p: string, re: RegExp) => {
      let err: unknown
      try { await loadHooksModule(p) } catch (e) { err = e }
      expect(err).toBeInstanceOf(HooksModuleError)
      expect((err as Error).message).toMatch(re)
    }
    await fails('hooks.ts', /absolute path/)
    await fails(join(dir, 'missing.ts'), /could not be loaded/)
    await fails(file('broken.ts', 'export const authorize = ('), /could not be loaded/)
    await fails(file('half.ts', 'export const authorize = async () => null\n'), /must export the functions authorize and resolveDocument/)
    await fails(file('wrong.ts', 'export const authorize = async () => null\nexport const resolveDocument = 1\n'), /must export/)
  })
})
