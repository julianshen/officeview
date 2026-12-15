/**
 * Builds the publishable @officeview/assistant into one directory: dist/index.js (one ES module bundled by esbuild),
 * dist/*.d.ts (tsc declarations whose relative imports carry .js and whose officeview types import from 'officeview'),
 * the README, the repo's MIT LICENSE and a generated manifest. The workspace package.json stays private; only this
 * directory is ever packed.
 *
 * Writes go to the build directory and to a work directory under os.tmpdir() that the script makes and deletes:
 *   1. officeview's own declarations go to the work directory (the root tsconfig.build.json with --outDir), so the
 *      package's program sees officeview only as .d.ts files;
 *   2. the package's program is listed with --listFilesOnly first: every file in it that is not a .d.ts must be under
 *      packages/assistant/src, or the build stops before emitting anything;
 *   3. tsc emits the declarations into the work directory (rootDir src, noEmitOnError), and they are copied in.
 *
 *   bun packages/assistant/scripts/build-package.ts [outDir]   (default: packages/assistant/dist)
 */
import { spawnSync } from 'node:child_process'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, posix, relative, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')
const srcDir = join(packageDir, 'src')

/**
 * Written first into every build directory, so a later build deletes only directories this script made. Not in the
 * manifest's files list, so npm never packs it.
 */
export const BUILD_MARKER = '.assistant-build'
export const BUILD_MARKER_CONTENT = 'built by packages/assistant/scripts/build-package.ts; safe to delete and rebuild\n'

/** The only bare module the published declarations may import. */
export const PEER = 'officeview'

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
    description: 'Tools that let a language model read and move an officeview document viewer: outline, text, cells, search, navigation and slideshow.',
    keywords: ['officeview', 'llm', 'tools', 'tool-use', 'docx', 'pptx', 'xlsx'],
    license: 'MIT',
    repository: { type: 'git', url: 'git+https://github.com/julianshen/officeview.git', directory: 'packages/assistant' },
    homepage: root.homepage,
    bugs: root.bugs,
    type: 'module',
    sideEffects: false,
    main: './dist/index.js',
    module: './dist/index.js',
    types: './dist/index.d.ts',
    exports: {
      '.': { types: './dist/index.d.ts', import: './dist/index.js' },
      './package.json': './package.json',
    },
    peerDependencies: workspace.peerDependencies,
    files: ['dist', 'README.md'],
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
  try {
    return readFileSync(join(dir, BUILD_MARKER), 'utf8') === BUILD_MARKER_CONTENT
  } catch {
    return false
  }
}

/**
 * Throws, before anything is deleted, unless `outDir` is safe to clear: not the repo root, the package folder, its
 * src, or an ancestor of any of them, and either missing, an empty directory or an earlier build (it holds the marker).
 */
export function assertSafeOutDir(outDir: string): void {
  const out = realPath(resolve(outDir))
  for (const guarded of [realPath(repoRoot), realPath(packageDir), realPath(srcDir)]) {
    if (isSameOrAncestor(out, guarded)) throw new Error(`refusing to build into ${out}: it is or contains ${guarded}`)
  }
  if (isSameOrAncestor(realPath(srcDir), out)) throw new Error(`refusing to build into ${out}: it is inside ${srcDir}`)
  if (!existsSync(out)) return
  if (!statSync(out).isDirectory()) throw new Error(`refusing to build into ${out}: it is not a directory`)
  if (readdirSync(out).length > 0 && !isEarlierBuild(out)) throw new Error(`refusing to build into ${out}: it is a non-empty directory without the ${BUILD_MARKER} marker of an earlier build; delete it yourself or pick another directory`)
}

function tscPath(): string {
  return createRequire(join(repoRoot, 'package.json')).resolve('typescript/bin/tsc')
}

function tsc(args: string[]): string {
  // The repo's own TypeScript, run by whichever runtime runs this script (Node under vitest, Bun from the CLI).
  const result = spawnSync(process.execPath, [tscPath(), ...args], { cwd: repoRoot, encoding: 'utf8' })
  if (result.status !== 0) throw new Error(`tsc ${args.join(' ')} failed (${result.status ?? result.signal}):\n${result.stdout}${result.stderr}${result.error?.message ?? ''}`)
  return result.stdout
}

/** officeview's declarations (the root tsconfig.build.json), emitted into `dir` only. */
export function emitOfficeviewTypes(dir: string): string {
  tsc(['-p', join(repoRoot, 'tsconfig.build.json'), '--outDir', dir])
  const entry = join(dir, 'index.d.ts')
  if (!existsSync(entry)) throw new Error(`officeview declarations have no ${entry}`)
  return entry
}

function writeBuildConfig(temp: string, officeviewEntry: string, declarationDir: string): string {
  const config = {
    extends: join(packageDir, 'tsconfig.json'),
    compilerOptions: {
      noEmit: false,
      declaration: true,
      emitDeclarationOnly: true,
      noEmitOnError: true,
      rootDir: srcDir,
      outDir: declarationDir,
      paths: { [PEER]: [officeviewEntry] },
    },
    include: [srcDir],
  }
  const path = join(temp, 'tsconfig.build.json')
  writeFileSync(path, `${JSON.stringify(config, null, 2)}\n`)
  return path
}

/** Throws unless every file of the program that is not a declaration file is one of the package's sources. */
function assertOnlyPackageSources(listing: string): number {
  const files = listing.split('\n').map(line => line.trim()).filter(Boolean)
  const root = realPath(srcDir) + sep
  const foreign = files.filter(file => !file.endsWith('.d.ts') && !realPath(file).startsWith(root))
  if (foreign.length > 0) throw new Error(`the declaration program reaches outside ${srcDir}:\n${foreign.join('\n')}`)
  return files.filter(file => !file.endsWith('.d.ts')).length
}

const SPECIFIER = /(\bfrom\s*|\bimport\s*\(\s*|\bimport\s+)(['"])([^'"]+)\2/g

/**
 * Gives each relative import in a declaration file the .js its emitted module has (Node ESM and nodenext consumers
 * need it), and throws on a relative import that leaves the declaration directory or a bare one other than the peer.
 */
export function rewriteDeclaration(text: string, file: string, declarationDir: string): string {
  return text.replace(SPECIFIER, (whole, lead: string, quote: string, spec: string) => {
    if (!spec.startsWith('.')) {
      if (spec !== PEER) throw new Error(`${file} imports ${spec}; the published declarations may import only ${PEER}`)
      return whole
    }
    const from = dirname(file)
    const target = resolve(from, spec)
    if (!isSameOrAncestor(declarationDir, target)) throw new Error(`${file} imports ${spec}, outside the package`)
    const asFile = `${target}.d.ts`
    const asIndex = join(target, 'index.d.ts')
    const published = existsSync(asFile) ? `${spec}.js` : existsSync(asIndex) ? posix.join(spec, 'index.js') : undefined
    if (!published) throw new Error(`${file} imports ${spec}, which has no declaration file`)
    return `${lead}${quote}${published.startsWith('.') ? published : `./${published}`}${quote}`
  })
}

async function bundle(outFile: string): Promise<void> {
  const { build } = await import('esbuild')
  const result = await build({
    entryPoints: [join(srcDir, 'index.ts')],
    outfile: outFile,
    bundle: true,
    format: 'esm',
    platform: 'neutral',
    target: 'es2020',
    external: [PEER],
    logLevel: 'silent',
    write: true,
  })
  if (result.errors.length > 0) throw new Error(`esbuild: ${result.errors.map(e => e.text).join('\n')}`)
  const js = readFileSync(outFile, 'utf8')
  if (/\bfrom\s*['"]|\bimport\s*\(/.test(js)) throw new Error(`${outFile} imports a module at run time; the package has no runtime dependency`)
}

export async function buildPackage(outDir: string, opts: { officeviewTypes?: string } = {}): Promise<{ files: string[]; bytes: number }> {
  const out = resolve(outDir)
  assertSafeOutDir(out)
  const temp = realpathSync(mkdtempSync(join(tmpdir(), 'assistant-build-')))
  try {
    const officeviewEntry = opts.officeviewTypes ? join(resolve(opts.officeviewTypes), 'index.d.ts') : emitOfficeviewTypes(join(temp, 'officeview'))
    const declarationDir = join(temp, 'declarations')
    const config = writeBuildConfig(temp, officeviewEntry, declarationDir)
    const sources = assertOnlyPackageSources(tsc(['-p', config, '--listFilesOnly']))
    tsc(['-p', config])

    rmSync(out, { recursive: true, force: true })
    mkdirSync(out, { recursive: true })
    // Before anything else, so an interrupted build still leaves a directory the next build may clear.
    writeFileSync(join(out, BUILD_MARKER), BUILD_MARKER_CONTENT)
    const dist = join(out, 'dist')
    const declarations = filesUnder(declarationDir)
    if (declarations.length !== sources) throw new Error(`expected ${sources} declaration files, tsc wrote ${declarations.length}`)
    for (const file of declarations) {
      if (!file.endsWith('.d.ts')) throw new Error(`tsc wrote ${file}, which is not a declaration file`)
      const target = join(dist, relative(declarationDir, file))
      mkdirSync(dirname(target), { recursive: true })
      writeFileSync(target, rewriteDeclaration(readFileSync(file, 'utf8'), file, declarationDir))
    }
    if (!readFileSync(join(dist, 'types.d.ts'), 'utf8').includes(`from '${PEER}'`)) throw new Error(`dist/types.d.ts does not import its viewer types from '${PEER}'`)
    await bundle(join(dist, 'index.js'))

    copyFileSync(join(packageDir, 'README.md'), join(out, 'README.md'))
    copyFileSync(join(repoRoot, 'LICENSE'), join(out, 'LICENSE'))
    writeFileSync(join(out, 'package.json'), `${JSON.stringify(manifest(), null, 2)}\n`)

    const files = filesUnder(out).map(path => relative(out, path).split('\\').join('/')).filter(f => f !== BUILD_MARKER).sort()
    const bytes = files.reduce((sum, f) => sum + statSync(join(out, f)).size, 0)
    return { files, bytes }
  } finally {
    rmSync(temp, { recursive: true, force: true })
  }
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const outDir = process.argv[2] ?? join(packageDir, 'dist')
  const { files, bytes } = await buildPackage(outDir)
  console.log(`built ${relative(process.cwd(), resolve(outDir)) || '.'}: ${files.length} files, ${bytes} bytes`)
}
