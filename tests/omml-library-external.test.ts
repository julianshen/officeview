// @vitest-environment node
/** `@officeview/omml` is a runtime dependency of the published library, never bundled into its `dist`. */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import config from '../vite.config'

type External = string | RegExp | Array<string | RegExp> | ((id: string, parent: string | undefined, resolved: boolean) => boolean | null | undefined | void)

function isExternal(external: External | undefined, id: string): boolean {
  if (!external) return false
  if (typeof external === 'function') return !!external(id, undefined, false)
  const list = Array.isArray(external) ? external : [external]
  return list.some(entry => typeof entry === 'string' ? entry === id : entry.test(id))
}

describe('the library build', () => {
  const external = (config as { build: { rollupOptions: { external?: External } } }).build.rollupOptions.external

  it('keeps @officeview/omml and its subpaths out of the bundle', () => {
    expect(isExternal(external, '@officeview/omml')).toBe(true)
    expect(isExternal(external, '@officeview/omml/stix-two-math')).toBe(true)
  })

  it('still keeps React out, and bundles officeview\'s own modules and other dependencies', () => {
    expect(isExternal(external, 'react')).toBe(true)
    expect(isExternal(external, 'react/jsx-runtime')).toBe(true)
    expect(isExternal(external, '@officeview/omml-extra')).toBe(false)
    expect(isExternal(external, 'jszip')).toBe(false)
  })

  it('lists @officeview/omml as a runtime dependency, so a consumer installs it', () => {
    const pkg = JSON.parse(readFileSync(join(process.cwd(), 'package.json'), 'utf8')) as { dependencies?: Record<string, string> }
    expect(pkg.dependencies?.['@officeview/omml']).toBeDefined()
  })
})
