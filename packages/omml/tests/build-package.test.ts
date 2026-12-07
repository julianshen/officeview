import { spawnSync } from 'node:child_process'
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import * as build from '../scripts/build-package'
import { buildPackage } from '../scripts/build-package'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')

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
    // The published version is the workspace version, whatever a release bumps it to.
    const source = JSON.parse(readFileSync(join(packageDir, 'package.json'), 'utf8')) as { version: unknown }
    expect(typeof source.version).toBe('string')
    expect(source.version).toMatch(/^\d+\.\d+\.\d+$/)
    expect(manifest.version).toBe(source.version)
    expect(manifest.license).toBe('(MIT AND OFL-1.1)')
    expect(manifest.exports).toEqual(EXPORTS)
    // Top-level fallbacks for TypeScript consumers on moduleResolution node10, which ignores exports.
    expect(manifest.main).toBe('./dist/index.js')
    expect(manifest.types).toBe('./dist/index.d.ts')
    expect(manifest.typesVersions).toEqual({ '*': { 'stix-two-math': ['./dist/stix.d.ts'] } })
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
    // The build's ownership marker is the one file outside those roots; the manifest's files list keeps it out of the tarball.
    expect(files.filter(f => !/^(dist\/|fonts\/|LICENSE$|README\.md$|package\.json$)/.test(f) && f !== build.BUILD_MARKER)).toEqual([])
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

describe('the build refuses to delete what is not its own', () => {
  it('refuses the repo root, the package folder and their ancestors, and deletes nothing', async () => {
    // Fails here, before buildPackage ever sees a dangerous directory, while the guard does not exist.
    expect(typeof (build as Record<string, unknown>).assertSafeOutDir).toBe('function')
    for (const dangerous of [repoRoot, packageDir, dirname(repoRoot), resolve('/')]) {
      expect(() => build.assertSafeOutDir(dangerous)).toThrow(/refus/i)
    }
    await expect(buildPackage(repoRoot)).rejects.toThrow(/refus/i)
    await expect(buildPackage(packageDir)).rejects.toThrow(/refus/i)
    expect(existsSync(join(repoRoot, '.git'))).toBe(true)
    expect(existsSync(join(packageDir, 'src', 'index.ts'))).toBe(true)
  })

  it('refuses a non-empty directory that is not an earlier build, and leaves it alone', async () => {
    const temp = mkdtempSync(join(tmpdir(), 'omml-foreign-'))
    try {
      const foreign = join(temp, 'stuff')
      mkdirSync(foreign)
      writeFileSync(join(foreign, 'keep.txt'), 'mine')
      await expect(buildPackage(foreign)).rejects.toThrow(/refus/i)
      expect(readFileSync(join(foreign, 'keep.txt'), 'utf8')).toBe('mine')

      // A look-alike manifest with a src/ folder is a source tree, not a build.
      const lookalike = join(temp, 'lookalike')
      mkdirSync(join(lookalike, 'src'), { recursive: true })
      writeFileSync(join(lookalike, 'package.json'), JSON.stringify({ name: '@officeview/omml' }))
      await expect(buildPackage(lookalike)).rejects.toThrow(/refus/i)
      expect(existsSync(join(lookalike, 'src'))).toBe(true)

      const file = join(temp, 'a-file')
      writeFileSync(file, 'x')
      await expect(buildPackage(file)).rejects.toThrow(/refus/i)
      expect(readFileSync(file, 'utf8')).toBe('x')
    } finally {
      rmSync(temp, { recursive: true, force: true })
    }
  })

  it('refuses an unmarked directory holding an @officeview/omml manifest (an unpacked tarball), and leaves it alone', async () => {
    const temp = mkdtempSync(join(tmpdir(), 'omml-unpacked-'))
    try {
      const unpacked = join(temp, 'package')
      mkdirSync(join(unpacked, 'dist'), { recursive: true })
      const manifestText = JSON.stringify({ name: '@officeview/omml', version: '0.1.0' })
      writeFileSync(join(unpacked, 'package.json'), manifestText)
      writeFileSync(join(unpacked, 'dist', 'index.js'), 'export {}\n')
      writeFileSync(join(unpacked, 'notes.txt'), 'my notes')
      await expect(buildPackage(unpacked)).rejects.toThrow(/refus/i)
      expect(readFileSync(join(unpacked, 'notes.txt'), 'utf8')).toBe('my notes')
      expect(readFileSync(join(unpacked, 'package.json'), 'utf8')).toBe(manifestText)

      // A marker file with the wrong content is not the build's.
      writeFileSync(join(unpacked, build.BUILD_MARKER), 'something else\n')
      await expect(buildPackage(unpacked)).rejects.toThrow(/refus/i)
      expect(readFileSync(join(unpacked, 'notes.txt'), 'utf8')).toBe('my notes')
    } finally {
      rmSync(temp, { recursive: true, force: true })
    }
  })

  it('marks every build, keeps the marker out of the reported files and out of the manifest files list', async () => {
    expect(typeof build.BUILD_MARKER).toBe('string')
    expect(typeof build.BUILD_MARKER_CONTENT).toBe('string')
    const temp = mkdtempSync(join(tmpdir(), 'omml-marker-'))
    try {
      const { files, bytes } = await buildPackage(join(temp, 'pack'))
      expect(readFileSync(join(temp, 'pack', build.BUILD_MARKER), 'utf8')).toBe(build.BUILD_MARKER_CONTENT)
      const built = JSON.parse(readFileSync(join(temp, 'pack', 'package.json'), 'utf8')) as { files: string[] }
      expect(built.files.some(entry => build.BUILD_MARKER.startsWith(entry))).toBe(false)
      expect(files).not.toContain(build.BUILD_MARKER)
      expect(bytes).toBe(files.reduce((sum, f) => sum + statSync(join(temp, 'pack', f)).size, 0))
    } finally {
      rmSync(temp, { recursive: true, force: true })
    }
  }, 180_000)

  it('rebuilds over an earlier build and into an empty directory', async () => {
    const temp = mkdtempSync(join(tmpdir(), 'omml-rebuild-'))
    try {
      const out = join(temp, 'pack')
      mkdirSync(out)
      await buildPackage(out)
      writeFileSync(join(out, 'stale.txt'), 'old')
      const { files } = await buildPackage(out)
      expect(files).not.toContain('stale.txt')
      expect(files).toContain('dist/index.js')
    } finally {
      rmSync(temp, { recursive: true, force: true })
    }
  }, 180_000)
})

describe('a TypeScript consumer resolves both entry points', () => {
  let temp: string
  let pack: string

  beforeAll(async () => {
    temp = mkdtempSync(join(tmpdir(), 'omml-consumer-'))
    pack = join(temp, 'pack')
    await buildPackage(pack)
  }, 180_000)

  afterAll(() => {
    if (temp) rmSync(temp, { recursive: true, force: true })
  })

  // The repo's own TypeScript against the built directory, linked in as node_modules/@officeview/omml (no install).
  function typecheck(name: string, options: string[], packageType: 'module' | 'commonjs'): string {
    const consumer = join(temp, name)
    mkdirSync(join(consumer, 'node_modules', '@officeview'), { recursive: true })
    symlinkSync(pack, join(consumer, 'node_modules', '@officeview', 'omml'), 'dir')
    writeFileSync(join(consumer, 'package.json'), JSON.stringify({ name, private: true, type: packageType }))
    writeFileSync(join(consumer, 'consumer.ts'), [
      "import { draw, layout, loadFont, parse, type MathBox } from '@officeview/omml'",
      "import { stixTwoMathUrl, type FontUrl } from '@officeview/omml/stix-two-math'",
      'export const used = [draw, layout, loadFont, parse] as const',
      'export const url: FontUrl = stixTwoMathUrl()',
      'export type Box = MathBox',
      '',
    ].join('\n'))
    const tsc = createRequire(join(repoRoot, 'package.json')).resolve('typescript/bin/tsc')
    const result = spawnSync(process.execPath, [tsc, '--noEmit', '--strict', '--target', 'es2020', ...options, join(consumer, 'consumer.ts')], { cwd: consumer, encoding: 'utf8' })
    return `${result.status}\n${result.stdout}${result.stderr}`.trim()
  }

  it('under moduleResolution node10', () => {
    expect(typecheck('node10', ['--module', 'commonjs', '--moduleResolution', 'node10'], 'commonjs')).toBe('0')
  }, 60_000)

  it('under moduleResolution bundler', () => {
    expect(typecheck('bundler', ['--module', 'esnext', '--moduleResolution', 'bundler'], 'module')).toBe('0')
  }, 60_000)

  it('under moduleResolution nodenext', () => {
    expect(typecheck('nodenext', ['--module', 'nodenext', '--moduleResolution', 'nodenext'], 'module')).toBe('0')
  }, 60_000)
})

describe('the README', () => {
  it('names every reason loadFont refuses a font for', () => {
    const readme = readFileSync(join(packageDir, 'README.md'), 'utf8')
    const section = readme.slice(readme.indexOf('## Using another math font'), readme.indexOf('## Licence'))
    expect(section.length).toBeGreaterThan(0)
    const union = /reason:\s*([^\n]+)/.exec(readFileSync(join(packageDir, 'src/font/font.ts'), 'utf8').slice(readFileSync(join(packageDir, 'src/font/font.ts'), 'utf8').indexOf('export type FontRefusal')))
    const reasons = [...(union?.[1] ?? '').matchAll(/'([a-z-]+)'/g)].map(m => m[1])
    expect(reasons).toContain('cff-cid')
    expect(reasons.filter(reason => !section.includes(`\`${reason}\``))).toEqual([])
  })
})
