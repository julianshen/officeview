import { createHash } from 'node:crypto'
import { mkdtempSync, readFileSync, readdirSync, rmSync, statSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, relative } from 'node:path'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { buildPackage } from '../scripts/build-package'

let tempDir: string
let outDir: string
let manifest: Record<string, unknown>

function filesUnder(dir: string): string[] {
  return readdirSync(dir).flatMap(name => {
    const path = join(dir, name)
    return statSync(path).isDirectory() ? filesUnder(path) : [path]
  })
}

const isFile = (path: string): boolean => {
  try {
    return statSync(path).isFile()
  } catch {
    return false
  }
}

const EXPORTS = {
  '.': { types: './dist/index.d.ts', import: './dist/index.js' },
  './stix-two-math': { types: './dist/stix.d.ts', import: './dist/stix.js' },
  './package.json': './package.json',
}

describe('the publish directory', () => {
  beforeAll(async () => {
    tempDir = mkdtempSync(join(tmpdir(), 'omml-pack-'))
    outDir = join(tempDir, 'pack')
    await buildPackage(outDir)
    manifest = JSON.parse(readFileSync(join(outDir, 'package.json'), 'utf8')) as Record<string, unknown>
  }, 180_000)

  afterAll(() => {
    if (tempDir) rmSync(tempDir, { recursive: true, force: true })
  })

  it('the publish manifest is public, dependency-free and points at dist', () => {
    expect(manifest.private).toBeUndefined()
    expect(manifest.dependencies).toBeUndefined()
    expect(manifest.devDependencies).toBeUndefined()
    expect(manifest.scripts).toBeUndefined()
    expect(manifest.version).toBe('0.1.0')
    expect(manifest.license).toBe('(MIT AND OFL-1.1)')
    expect(manifest.exports).toEqual(EXPORTS)
  })

  it('every exported file exists', () => {
    const paths: string[] = []
    for (const target of Object.values(manifest.exports as Record<string, unknown>)) {
      if (typeof target === 'string') paths.push(target)
      else paths.push(...Object.values(target as Record<string, string>))
    }
    expect(paths.length).toBe(5)
    expect(paths.filter(path => !isFile(join(outDir, path)))).toEqual([])
  })

  it('the package holds exactly the published files', () => {
    const files = filesUnder(outDir).map(path => relative(outDir, path).split('\\').join('/')).sort()
    expect(files.filter(f => /^(src|tests|scripts|node_modules)\//.test(f) || f.endsWith('.map'))).toEqual([])
    for (const expected of ['fonts/OFL.txt', 'fonts/PROVENANCE.json', 'fonts/STIXTwoMath-Regular.otf', 'LICENSE', 'README.md', 'package.json', 'dist/index.js', 'dist/index.d.ts', 'dist/stix.js', 'dist/stix.d.ts']) {
      expect(files).toContain(expected)
    }
    expect(files.filter(f => !/^(dist\/|fonts\/|LICENSE$|README\.md$|package\.json$)/.test(f))).toEqual([])
    expect(files.filter(f => f.endsWith('env.d.ts'))).toEqual([])
  })

  it('the font is byte-identical and its provenance hash matches', () => {
    const provenance = JSON.parse(readFileSync(join(outDir, 'fonts/PROVENANCE.json'), 'utf8')) as { sha256: string }
    const font = readFileSync(join(outDir, 'fonts/STIXTwoMath-Regular.otf'))
    expect(provenance.sha256).toBe('3a5f3f26f40d5698b3c62dd085d48d6663696a3f80825aab8b553d5097518e8c')
    expect(createHash('sha256').update(font).digest('hex')).toBe(provenance.sha256)
  })

  it('emitted JS imports only relative .js files', () => {
    const jsFiles = filesUnder(join(outDir, 'dist')).filter(f => f.endsWith('.js'))
    expect(jsFiles.length).toBeGreaterThan(0)
    const offenders: string[] = []
    let specifiers = 0
    for (const file of jsFiles) {
      const text = readFileSync(file, 'utf8')
      for (const m of text.matchAll(/\bfrom\s*['"]([^'"]+)['"]|\bimport\s*\(\s*['"]([^'"]+)['"]|^\s*import\s*['"]([^'"]+)['"]/gm)) {
        const spec = m[1] ?? m[2] ?? m[3]
        specifiers++
        if (!spec.startsWith('.') || !spec.endsWith('.js')) offenders.push(`${relative(outDir, file)}: ${spec}`)
      }
    }
    expect(specifiers).toBeGreaterThan(0)
    expect(offenders).toEqual([])
  })

  it('the declarations need no host globals', () => {
    const dts = filesUnder(join(outDir, 'dist')).filter(f => f.endsWith('.d.ts'))
    const offenders = dts.filter(f => /\bImportMeta\b|import\.meta|reference\s+(path|types)=/.test(readFileSync(f, 'utf8')))
    expect(offenders.map(f => relative(outDir, f))).toEqual([])
  })
})
