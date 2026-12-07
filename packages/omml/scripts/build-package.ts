/**
 * Builds the publishable @officeview/omml into one directory: tsc output in dist/, the bundled font with its licence
 * and provenance, the README, the repo's MIT LICENSE and a generated manifest. The workspace package.json stays
 * private; only this directory is ever packed.
 *
 *   bun packages/omml/scripts/build-package.ts [outDir]   (default: packages/omml/pack)
 */
import { spawnSync } from 'node:child_process'
import { copyFileSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')
const FONT_FILES = ['STIXTwoMath-Regular.otf', 'OFL.txt', 'PROVENANCE.json']

function filesUnder(dir: string): string[] {
  return readdirSync(dir).flatMap(name => {
    const path = join(dir, name)
    return statSync(path).isDirectory() ? filesUnder(path) : [path]
  })
}

function readJson(path: string): Record<string, unknown> {
  return JSON.parse(readFileSync(path, 'utf8')) as Record<string, unknown>
}

function manifest(): Record<string, unknown> {
  const workspace = readJson(join(packageDir, 'package.json'))
  const root = readJson(join(repoRoot, 'package.json'))
  return {
    name: workspace.name,
    version: workspace.version,
    description: 'Office Math (OMML) parser, TeX-quality layout and canvas renderer, with no dependencies; runs in browsers, workers and Node.',
    keywords: ['omml', 'office-math', 'equations', 'canvas', 'math', 'docx', 'pptx', 'xlsx'],
    license: '(MIT AND OFL-1.1)',
    repository: { type: 'git', url: 'git+https://github.com/julianshen/officeview.git', directory: 'packages/omml' },
    homepage: root.homepage,
    bugs: root.bugs,
    type: 'module',
    sideEffects: false,
    engines: { node: '>=18' },
    exports: {
      '.': { types: './dist/index.d.ts', import: './dist/index.js' },
      './stix-two-math': { types: './dist/stix.d.ts', import: './dist/stix.js' },
      './package.json': './package.json',
    },
    files: ['dist', 'fonts', 'README.md', 'LICENSE'],
  }
}

export async function buildPackage(outDir: string): Promise<{ files: string[]; bytes: number; fontBytes: number }> {
  const out = resolve(outDir)
  rmSync(out, { recursive: true, force: true })
  mkdirSync(out, { recursive: true })

  // The repo's own TypeScript, run by whichever runtime runs this script (Node under vitest, Bun from the CLI).
  const tsc = createRequire(join(repoRoot, 'package.json')).resolve('typescript/bin/tsc')
  const result = spawnSync(process.execPath, [tsc, '-p', join(packageDir, 'tsconfig.build.json'), '--outDir', join(out, 'dist')], { encoding: 'utf8' })
  if (result.status !== 0) throw new Error(`tsc failed (${result.status ?? result.signal}):\n${result.stdout}${result.stderr}${result.error?.message ?? ''}`)

  mkdirSync(join(out, 'fonts'))
  for (const name of FONT_FILES) copyFileSync(join(packageDir, 'fonts', name), join(out, 'fonts', name))
  copyFileSync(join(packageDir, 'README.md'), join(out, 'README.md'))
  copyFileSync(join(repoRoot, 'LICENSE'), join(out, 'LICENSE'))
  writeFileSync(join(out, 'package.json'), `${JSON.stringify(manifest(), null, 2)}\n`)

  const files = filesUnder(out).map(path => relative(out, path).split('\\').join('/')).sort()
  const bytes = files.reduce((sum, f) => sum + statSync(join(out, f)).size, 0)
  const fontBytes = statSync(join(out, 'fonts', 'STIXTwoMath-Regular.otf')).size
  return { files, bytes, fontBytes }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const outDir = process.argv[2] ?? join(packageDir, 'pack')
  const { files, bytes, fontBytes } = await buildPackage(outDir)
  console.log(`built ${relative(process.cwd(), resolve(outDir)) || '.'}: ${files.length} files, ${bytes} bytes (font ${fontBytes} bytes, code and docs ${bytes - fontBytes} bytes)`)
}
