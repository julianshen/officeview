/**
 * `authorize` / `resolveDocument` from a mounted module (`OV_HOOKS=<path>`): a TypeScript or JavaScript file that
 * exports the two hooks by name (`hooks.ts` has their types). Bun runs it as it is. A file that cannot be loaded, or
 * that lacks either export, stops the server at start.
 */
import { isAbsolute } from 'node:path'
import { pathToFileURL } from 'node:url'
import type { Authorize, ResolveDocument } from './hooks'

export class HooksModuleError extends Error {
  constructor(message: string) { super(message); this.name = 'HooksModuleError' }
}

export async function loadHooksModule(path: string): Promise<{ authorize: Authorize; resolveDocument: ResolveDocument }> {
  if (!isAbsolute(path)) throw new HooksModuleError(`OV_HOOKS must be an absolute path, got ${path}`)
  let mod: Record<string, unknown>
  try { mod = await import(pathToFileURL(path).href) as Record<string, unknown> } catch (e) {
    throw new HooksModuleError(`OV_HOOKS: ${path} could not be loaded: ${e instanceof Error ? e.message : String(e)}`)
  }
  const { authorize, resolveDocument } = mod
  if (typeof authorize !== 'function' || typeof resolveDocument !== 'function') throw new HooksModuleError(`OV_HOOKS: ${path} must export the functions authorize and resolveDocument`)
  return { authorize: authorize as Authorize, resolveDocument: resolveDocument as ResolveDocument }
}
