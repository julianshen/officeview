/**
 * Builds the publishable @officeview/omml into one directory: tsc output in dist/, the bundled font with its licence
 * and provenance, the README, the repo's MIT LICENSE and a generated manifest. The workspace package.json stays
 * private; only this directory is ever packed.
 *
 *   bun packages/omml/scripts/build-package.ts [outDir]   (default: packages/omml/pack)
 */
import { spawnSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')
const FONT_FILES = ['STIXTwoMath-Regular.otf', 'OFL.txt', 'PROVENANCE.json']

/**
 * Written first into every build directory, so a later build deletes only directories this script made. Not in the
 * manifest's files list, so npm never packs it.
 */
export const BUILD_MARKER = '.omml-build'
export const BUILD_MARKER_CONTENT = 'built by packages/omml/scripts/build-package.ts; safe to delete and rebuild\n'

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
    // Fallbacks for TypeScript consumers on moduleResolution node10, which ignores exports.
    main: './dist/index.js',
    types: './dist/index.d.ts',
    typesVersions: { '*': { 'stix-two-math': ['./dist/stix.d.ts'] } },
    exports: {
      '.': { types: './dist/index.d.ts', import: './dist/index.js' },
      './stix-two-math': { types: './dist/stix.d.ts', import: './dist/stix.js' },
      './package.json': './package.json',
    },
    files: ['dist', 'fonts', 'README.md', 'LICENSE'],
  }
}

/** The real path of `path`, or of its nearest existing ancestor with the rest appended, so symlinks can't hide the repo. */
function realPath(path: string): string {
  if (existsSync(path)) return realpathSync(path)
  const parent = dirname(path)
  return parent === path ? path : join(realPath(parent), path.slice(parent.length).replace(/^[\\/]+/, ''))
}

const isSameOrAncestor = (candidate: string, of: string): boolean => of === candidate || of.startsWith(candidate.endsWith(sep) ? candidate : candidate + sep)

function isEarlierBuild(dir: string): boolean {
  const marker = join(dir, BUILD_MARKER)
  try {
    return statSync(marker).isFile() && readFileSync(marker, 'utf8') === BUILD_MARKER_CONTENT
  } catch {
    return false
  }
}

/**
 * Throws, before anything is deleted, unless `outDir` is safe to clear: not the repo root, the package folder or an
 * ancestor of either, and either missing, an empty directory or an earlier build (it holds this script's marker file).
 * An unpacked tarball or a copy has no marker, so it is refused even when its manifest names @officeview/omml.
 */
export function assertSafeOutDir(outDir: string): void {
  const out = realPath(resolve(outDir))
  for (const guarded of [realPath(repoRoot), realPath(packageDir)]) {
    if (isSameOrAncestor(out, guarded)) throw new Error(`refusing to build into ${out}: it is or contains ${guarded}`)
  }
  if (!existsSync(out)) return
  if (!statSync(out).isDirectory()) throw new Error(`refusing to build into ${out}: it is not a directory`)
  if (readdirSync(out).length > 0 && !isEarlierBuild(out)) throw new Error(`refusing to build into ${out}: it is a non-empty directory without the ${BUILD_MARKER} marker of an earlier build; delete it yourself or pick another directory`)
}

export async function buildPackage(outDir: string): Promise<{ files: string[]; bytes: number; fontBytes: number }> {
  const out = resolve(outDir)
  assertSafeOutDir(out)
  rmSync(out, { recursive: true, force: true })
  mkdirSync(out, { recursive: true })
  // Before anything else, so an interrupted build still leaves a directory the next build may clear.
  writeFileSync(join(out, BUILD_MARKER), BUILD_MARKER_CONTENT)

  // The repo's own TypeScript, run by whichever runtime runs this script (Node under vitest, Bun from the CLI).
  const tsc = createRequire(join(repoRoot, 'package.json')).resolve('typescript/bin/tsc')
  const result = spawnSync(process.execPath, [tsc, '-p', join(packageDir, 'tsconfig.build.json'), '--outDir', join(out, 'dist')], { encoding: 'utf8' })
  if (result.status !== 0) throw new Error(`tsc failed (${result.status ?? result.signal}):\n${result.stdout}${result.stderr}${result.error?.message ?? ''}`)

  mkdirSync(join(out, 'fonts'))
  for (const name of FONT_FILES) copyFileSync(join(packageDir, 'fonts', name), join(out, 'fonts', name))
  copyFileSync(join(packageDir, 'README.md'), join(out, 'README.md'))
  copyFileSync(join(repoRoot, 'LICENSE'), join(out, 'LICENSE'))
  writeFileSync(join(out, 'package.json'), `${JSON.stringify(manifest(), null, 2)}\n`)

  const files = filesUnder(out).map(path => relative(out, path).split('\\').join('/')).filter(f => f !== BUILD_MARKER).sort()
  const bytes = files.reduce((sum, f) => sum + statSync(join(out, f)).size, 0)
  const fontBytes = statSync(join(out, 'fonts', 'STIXTwoMath-Regular.otf')).size
  return { files, bytes, fontBytes }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const outDir = process.argv[2] ?? join(packageDir, 'pack')
  const { files, bytes, fontBytes } = await buildPackage(outDir)
  console.log(`built ${relative(process.cwd(), resolve(outDir)) || '.'}: ${files.length} files, ${bytes} bytes (font ${fontBytes} bytes, code and docs ${bytes - fontBytes} bytes)`)
}
