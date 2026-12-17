/**
 * Builds the publishable @officeview/assistant into one directory: dist/index.js and dist/ui.js (ES modules bundled by
 * Bun.build, one per entry: the core imports nothing at run time, and the React UI imports only React and the core
 * entry, ./index.js, so there is one copy of the tools), the .d.ts files under dist (tsc declarations
 * whose relative imports carry .js and whose officeview types import from 'officeview'),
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
 * The build directory must be inside packages/assistant (not its src) or under os.tmpdir().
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

/** The only bare module the published core declarations may import. */
export const PEER = 'officeview'

/** The bare modules the UI (dist/ui.js and the declarations under dist/ui/) may import besides the peer. */
export const UI_PEERS: readonly string[] = ['react', 'react/jsx-runtime', 'react-dom']

/** How dist/ui.js imports the core entry (dist/index.js). */
export const CORE_IMPORT = './index.js'

/** Functions of the tools engine; dist/ui.js gets them from the core entry and must not define them. */
const ENGINE_FUNCTIONS = ['createDocumentTools', 'createRun', 'createQueue', 'createDefinitions', 'validateInput']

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
    description: 'Tools that let a language model read and move an officeview document viewer: outline, text, cells, search, navigation and slideshow, plus an optional React assistant UI.',
    keywords: ['officeview', 'llm', 'tools', 'tool-use', 'assistant', 'react', 'docx', 'pptx', 'xlsx'],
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
      './ui': { types: './dist/ui/index.d.ts', import: './dist/ui.js' },
      './package.json': './package.json',
    },
    typesVersions: { '*': { ui: ['./dist/ui/index.d.ts'] } },
    peerDependencies: workspace.peerDependencies,
    peerDependenciesMeta: workspace.peerDependenciesMeta,
    files: ['dist', 'README.md'],
  }
}

/** The real path of `path`, or of its nearest existing ancestor with the rest appended, so symlinks can't hide the repo. */
function realPath(path: string): string {
  if (existsSync(path)) return realpathSync.native(path)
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

const isInside = (dir: string, path: string): boolean => path.startsWith(dir.endsWith(sep) ? dir : dir + sep)

/**
 * Throws, before anything is deleted, unless `outDir` is safe to clear. Its real path (symlinks resolved, through its
 * nearest existing ancestor) must be inside the package directory but not inside src, or inside os.tmpdir(); and it
 * must be missing, an empty directory or an earlier build (it holds the marker).
 */
export function assertSafeOutDir(outDir: string): void {
  const out = realPath(resolve(outDir))
  const pkg = realPath(packageDir)
  const src = realPath(srcDir)
  const temp = realPath(tmpdir())
  const inPackage = isInside(pkg, out) && !isSameOrAncestor(src, out)
  if (!inPackage && !isInside(temp, out)) {
    throw new Error(`refusing to build into ${out}: a build directory must be inside ${pkg} (not ${src}) or inside ${temp}`)
  }
  if (!existsSync(out)) return
  if (!statSync(out).isDirectory()) throw new Error(`refusing to build into ${out}: it is not a directory`)
  if (readdirSync(out).length > 0 && !isEarlierBuild(out)) throw new Error(`refusing to build into ${out}: it is a non-empty directory without the ${BUILD_MARKER} marker of an earlier build; delete it yourself or pick another directory`)
}

function tscPath(): string {
  return createRequire(join(repoRoot, 'package.json')).resolve('typescript/bin/tsc')
}

function tsc(args: string[]): string {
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
 * Gives each relative import in a declaration file the .js its emitted module has, and throws on a relative import
 * that leaves the declaration directory or a bare one other than the peer (or, under ui/, React).
 */
export function rewriteDeclaration(text: string, file: string, declarationDir: string): string {
  const allowed = isInside(join(declarationDir, 'ui'), resolve(file)) ? [PEER, ...UI_PEERS] : [PEER]
  return text.replace(SPECIFIER, (whole, lead: string, quote: string, spec: string) => {
    if (!spec.startsWith('.')) {
      if (!allowed.includes(spec)) throw new Error(`${file} imports ${spec}; it may import only ${allowed.join(', ')}`)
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

interface BunBuild {
  build(options: {
    entrypoints: string[]
    root: string
    target: 'browser'
    format: 'esm'
    external: string[]
    minify: boolean
    jsx: { runtime: 'automatic'; importSource: string; development: boolean }
    plugins: BunPlugin[]
  }): Promise<{
    success: boolean
    logs: Array<{ message: string }>
    outputs: Array<{ kind: string; text(): Promise<string> }>
  }>
}

interface BunPlugin {
  name: string
  setup(build: { onResolve(options: { filter: RegExp }, callback: (args: { path: string; importer: string }) => { path: string; external: boolean } | undefined): void }): void
}

/** Resolves the UI's imports of the core entry (src/index.ts) to the published core bundle, so the UI does not bundle it. */
const coreEntryExternal: BunPlugin = {
  name: 'assistant-core-entry',
  setup(build) {
    build.onResolve({ filter: /^\.{1,2}\/(.*\/)?index(\.ts)?$/ }, ({ path, importer }) => {
      const target = resolve(dirname(importer), path).replace(/\.ts$/, '')
      return target === join(srcDir, 'index') ? { path: CORE_IMPORT, external: true } : undefined
    })
  },
}

/** The specifiers of a bundle's static imports. */
export function bundleImports(js: string): string[] {
  return [...js.matchAll(/^import\b[^;'"]*?\bfrom\s*(['"])([^'"]+)\1;?$/gm)].map(([, , spec]) => spec)
}

/**
 * What is wrong with a UI bundle, or nothing: it may import only UI_PEERS and the core entry (which it must import),
 * each by a top-level static `import … from`, and must not define the tools engine or load anything dynamically.
 */
export function uiBundleProblems(js: string): string[] {
  const problems: string[] = []
  const imports = bundleImports(js)
  const stray = imports.filter(spec => spec !== CORE_IMPORT && !UI_PEERS.includes(spec))
  if (stray.length > 0) problems.push(`it imports ${stray.join(', ')}; it may import only ${[...UI_PEERS, CORE_IMPORT].join(', ')}`)
  if (!imports.includes(CORE_IMPORT)) problems.push(`it does not import the core entry ${CORE_IMPORT}`)
  const statements = (js.match(/\bfrom\s*['"]/g) ?? []).length
  if (statements !== imports.length) problems.push(`it has ${statements - imports.length} imports that are not a top-level static import`)
  if (/\bimport\s*['"(]|\brequire\s*\(|['"]bun:/.test(js)) problems.push('it loads a module dynamically or for its side effects')
  if (/jsxDEV|jsx-dev-runtime/.test(js)) problems.push('it uses the development JSX runtime')
  const engine = ENGINE_FUNCTIONS.filter(name => new RegExp(`\\bfunction\\s+${name}\\b`).test(js))
  if (engine.length > 0) problems.push(`it defines ${engine.join(', ')}, which the core entry provides`)
  return problems
}

/**
 * Bundles one entry into one ES module with Bun.build. The core (src/index.ts) may import nothing at run time. The UI
 * (src/ui/index.ts) imports the core entry as ./index.js and React (see uiBundleProblems); the few core helpers it uses
 * directly are bundled. Every module the bundle carries must be one of the package's sources, so no copy of React or
 * officeview gets in.
 */
async function bundle(entry: 'index' | 'ui', outFile: string): Promise<{ imports: string[]; modules: string[] }> {
  const bun = (globalThis as { Bun?: BunBuild }).Bun
  if (!bun) throw new Error('build-package.ts bundles with Bun.build: run it with bun')
  const entryPath = entry === 'index' ? join(srcDir, 'index.ts') : join(srcDir, 'ui', 'index.ts')
  const external = entry === 'index' ? [PEER] : [PEER, ...UI_PEERS]
  const result = await bun.build({
    entrypoints: [entryPath],
    root: repoRoot,
    target: 'browser',
    format: 'esm',
    external,
    minify: false,
    jsx: { runtime: 'automatic', importSource: 'react', development: false },
    plugins: entry === 'ui' ? [coreEntryExternal] : [],
  })
  if (!result.success) throw new Error(`Bun.build failed:\n${result.logs.map(log => log.message).join('\n')}`)
  const chunks = result.outputs.filter(output => output.kind === 'entry-point')
  if (chunks.length !== 1 || result.outputs.length !== 1) throw new Error(`Bun.build wrote ${result.outputs.length} outputs for ${entry}; expected one entry point`)
  const bundled = await chunks[0].text()
  const imports = bundleImports(bundled)
  if (entry === 'index') {
    if (/\bfrom\s*['"]|\bimport\s*['"(]|\brequire\s*\(|['"]bun:/.test(bundled)) throw new Error('the core bundle imports a module at run time; the package has no runtime dependency')
  } else {
    const problems = uiBundleProblems(bundled)
    if (problems.length > 0) throw new Error(`the UI bundle is wrong: ${problems.join('; ')}`)
  }
  const modules: string[] = []
  const js = bundled.replace(/^\/\/ (\S+\.tsx?)$/gm, (_line, path: string) => {
    const source = relative(repoRoot, resolve(process.cwd(), path)).split(sep).join('/')
    if (!source.startsWith('packages/assistant/src/')) throw new Error(`the ${entry} bundle contains ${source}, which is not a source of the package`)
    modules.push(source)
    return `// ${source}`
  })
  if (entry === 'ui' && !modules.some(m => m.startsWith('packages/assistant/src/ui/'))) throw new Error('the UI bundle has no module markers under packages/assistant/src/ui')
  if (entry === 'ui' && modules.includes('packages/assistant/src/index.ts')) throw new Error('the UI bundle contains the core entry instead of importing it')
  if (entry === 'index' && modules.some(m => m.startsWith('packages/assistant/src/ui/'))) throw new Error('the core bundle contains UI modules')
  if (modules.length === 0) throw new Error(`the ${entry} bundle has no module markers`)
  writeFileSync(outFile, js)
  return { imports, modules }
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
    if (!existsSync(join(dist, 'ui', 'index.d.ts'))) throw new Error('tsc wrote no dist/ui/index.d.ts')
    await bundle('index', join(dist, 'index.js'))
    await bundle('ui', join(dist, 'ui.js'))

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
