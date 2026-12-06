// @vitest-environment node
/**
 * `@officeview/omml` is bundled into the published library's `dist` (owner ruling, PR #143): the package is private and
 * unpublished, so a consumer's install must never need it. It is a build-time (dev) dependency only, and its code must
 * stay out of the eager entry graph (the lazy math-font chunk carries it).
 */
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import config from '../vite.config'
import { EAGER_FORBIDDEN, forbiddenEager } from './helpers/eager-graph'

type External = string | RegExp | Array<string | RegExp> | ((id: string, parent: string | undefined, resolved: boolean) => boolean | null | undefined | void)

function isExternal(external: External | undefined, id: string): boolean {
  if (!external) return false
  if (typeof external === 'function') return !!external(id, undefined, false)
  const list = Array.isArray(external) ? external : [external]
  return list.some(entry => typeof entry === 'string' ? entry === id : entry.test(id))
}

describe('the library build', () => {
  const external = (config as { build: { rollupOptions: { external?: External } } }).build.rollupOptions.external

  it('bundles @officeview/omml and its subpaths', () => {
    expect(isExternal(external, '@officeview/omml')).toBe(false)
    expect(isExternal(external, '@officeview/omml/stix-two-math')).toBe(false)
  })

  it('still keeps React out, and bundles other dependencies', () => {
    expect(isExternal(external, 'react')).toBe(true)
    expect(isExternal(external, 'react/jsx-runtime')).toBe(true)
    expect(isExternal(external, 'jszip')).toBe(false)
  })

  it('lists @officeview/omml only as a dev dependency, so a consumer never installs it', () => {
    const pkg = JSON.parse(readFileSync(join(process.cwd(), 'package.json'), 'utf8')) as { dependencies?: Record<string, string>; devDependencies?: Record<string, string>; peerDependencies?: Record<string, string> }
    expect(pkg.dependencies?.['@officeview/omml']).toBeUndefined()
    expect(pkg.peerDependencies?.['@officeview/omml']).toBeUndefined()
    expect(pkg.devDependencies?.['@officeview/omml']).toBe('workspace:*')
  })

  it('keeps the math package and the Word math modules out of the eager entry graph', () => {
    const hit = (id: string) => forbiddenEager({ 'index.js': { modules: [id], imports: [], dynamicImports: [] } }, EAGER_FORBIDDEN).length > 0
    for (const id of [
      '/r/packages/omml/src/index.ts',
      '/r/packages/omml/src/stix.ts',
      '/r/packages/omml/fonts/STIXTwoMath-Regular.otf?url',
      '/r/node_modules/@officeview/omml/src/index.ts',
      '/r/src/docx/math-font.ts',
      '/r/src/docx/omml.ts',
      'C:\\r\\packages\\omml\\src\\draw.ts',
    ]) expect(hit(id), id).toBe(true)
    // The eager Word parser keeps stage 0's linear text, and the shared layout only types the math boxes.
    for (const id of ['/r/src/docx/math-text.ts', '/r/src/docx/layout.ts', '/r/src/docx/parse.ts']) expect(hit(id), id).toBe(false)
  })
})
