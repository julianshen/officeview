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
import { closeSync, copyFileSync, existsSync, mkdirSync, mkdtempSync, openSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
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

/** The bare modules the UI's declarations (under dist/ui/) may import besides the peer. */
export const UI_PEERS: readonly string[] = ['react', 'react/jsx-runtime', 'react-dom']

/** How dist/ui.js imports the core entry (dist/index.js). */
export const CORE_IMPORT = './index.js'

/** Everything dist/ui.js may import at run time. */
export const UI_BUNDLE_IMPORTS: readonly string[] = [CORE_IMPORT, 'react', 'react/jsx-runtime', 'react-dom']

/** The languages with a file of their own, dist/locales/<tag>.js, which dist/ui.js loads on demand. */
export const LANGUAGES: readonly string[] = ['zh-CN', 'zh-TW', 'ja', 'ko', 'de', 'es']
const LANGUAGE_DIR = 'packages/assistant/src/ui/i18n/locales/'

/** The only dynamic imports dist/ui.js may have, and must have. */
export const LANGUAGE_IMPORTS: readonly string[] = LANGUAGES.map(tag => `./locales/${tag}.js`)

/** The core modules dist/ui.js may carry: the helpers src/ui imports directly. Any other core module is the engine. */
export const UI_CORE_MODULES: readonly string[] = ['watch.ts', 'errors.ts', 'run.ts', 'tools/cut.ts', 'tools/slideshow.ts'].map(m => `packages/assistant/src/${m}`)

/** Names the tools engine defines; dist/ui.js gets the engine from the core entry and must not define them. */
const ENGINE_NAMES = ['createDocumentTools', 'createRun', 'createQueue', 'createDefinitions', 'resolveLimits', 'validateInput', 'getOutline', 'getText', 'getCells', 'search', 'showMatch', 'goTo', 'slideshow', 'HANDLERS']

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

/**
 * Runs a command and returns what it wrote, with its stdout and stderr going to files in a directory of its own, not to
 * pipes. tsc runs under Bun, which writes each listed file with its own process.stdout.write and then calls
 * process.exit; on a pipe or socket the writes that did not fit in the kernel buffer (about 300 short lines) are queued
 * in the process and dropped at exit, so a listing of that many files came back without its last lines. A file takes
 * every write.
 */
export function captureOutput(command: string, args: string[], cwd: string): { status: number | null; signal: string | null; stdout: string; stderr: string; error?: string } {
  const dir = mkdtempSync(join(tmpdir(), 'assistant-capture-'))
  try {
    const stdoutPath = join(dir, 'stdout')
    const stderrPath = join(dir, 'stderr')
    const stdoutFd = openSync(stdoutPath, 'w')
    const stderrFd = openSync(stderrPath, 'w')
    let result: ReturnType<typeof spawnSync>
    try {
      result = spawnSync(command, args, { cwd, stdio: ['ignore', stdoutFd, stderrFd] })
    } finally {
      closeSync(stdoutFd)
      closeSync(stderrFd)
    }
    return { status: result.status, signal: result.signal, stdout: readFileSync(stdoutPath, 'utf8'), stderr: readFileSync(stderrPath, 'utf8'), error: result.error?.message }
  } finally {
    rmSync(dir, { recursive: true, force: true })
  }
}

function tsc(args: string[]): string {
  const result = captureOutput(process.execPath, [tscPath(), ...args], repoRoot)
  if (result.status !== 0) throw new Error(`tsc ${args.join(' ')} failed (${result.status ?? result.signal}):\n${result.stdout}${result.stderr}${result.error ?? ''}`)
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

/**
 * Throws unless every file of the program that is not a declaration file is one of the package's sources (under `src`).
 * Returns the declaration file each source must produce, relative to the declaration directory (src/ui/Pencil.tsx
 * gives ui/Pencil.d.ts), sorted.
 */
export function assertOnlyPackageSources(listing: string, src: string = srcDir): string[] {
  const files = listing.split('\n').map(line => line.trim()).filter(Boolean)
  const root = realPath(src) + sep
  const sources = files.filter(file => !file.endsWith('.d.ts'))
  const foreign = sources.filter(file => !realPath(file).startsWith(root))
  if (foreign.length > 0) throw new Error(`the declaration program reaches outside ${src}:\n${foreign.join('\n')}`)
  const unknown = sources.filter(file => !/\.tsx?$/.test(file))
  if (unknown.length > 0) throw new Error(`the declaration program has sources that are neither .ts nor .tsx:\n${unknown.join('\n')}`)
  return [...new Set(sources.map(file => relative(root, realPath(file)).split(sep).join('/').replace(/\.tsx?$/, '.d.ts')))].sort()
}

/**
 * Throws, naming the files, unless the declarations tsc wrote (paths relative to the declaration directory) are exactly
 * the ones the listed sources must produce. A source with no declaration, or a declaration with no listed source (a
 * listing cut short, a file reached twice) is an error, so a count that happens to match cannot hide one.
 */
export function assertDeclarationsMatch(expected: string[], written: string[]): void {
  const have = new Set(written)
  const want = new Set(expected)
  const missing = expected.filter(file => !have.has(file))
  const extra = written.filter(file => !want.has(file))
  if (missing.length === 0 && extra.length === 0) return
  const lines = [`expected ${expected.length} declaration files, tsc wrote ${written.length}`]
  if (missing.length > 0) lines.push(`listed sources with no declaration:\n${missing.join('\n')}`)
  if (extra.length > 0) lines.push(`declarations with no listed source:\n${extra.join('\n')}`)
  throw new Error(lines.join('\n'))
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

/** What a relative import of `path` from `importer` resolves to when it names the core entry (src/index.ts), else undefined. */
export function coreEntryTarget(path: string, importer: string): string | undefined {
  if (!path.startsWith('./') && !path.startsWith('../')) return undefined
  const target = resolve(dirname(importer), path).replace(/\.ts$/, '')
  return target === join(srcDir, 'index') ? CORE_IMPORT : undefined
}

/** Resolves the UI's imports of the core entry to the published core bundle, so the UI does not bundle it. */
const coreEntryExternal: BunPlugin = {
  name: 'assistant-core-entry',
  setup(build) {
    build.onResolve({ filter: /^\.{1,2}\/(.*\/)?index(\.ts)?$/ }, ({ path, importer }) => {
      const target = coreEntryTarget(path, importer)
      return target === undefined ? undefined : { path: target, external: true }
    })
  },
}

/** What a relative import of `path` from `importer` is published as when it names a language file, else undefined. */
export function languageTarget(path: string, importer: string): string | undefined {
  if (!path.startsWith('./') && !path.startsWith('../')) return undefined
  const target = resolve(dirname(importer), path).replace(/\.ts$/, '')
  const tag = LANGUAGES.find(name => target === join(repoRoot, LANGUAGE_DIR, name))
  return tag === undefined ? undefined : `./locales/${tag}.js`
}

/** Leaves the language files out of the UI bundle; each is bundled on its own. */
const languagesExternal: BunPlugin = {
  name: 'assistant-languages',
  setup(build) {
    build.onResolve({ filter: /^\.{1,2}\/(.*\/)?locales\/[\w-]+(\.ts)?$/ }, ({ path, importer }) => {
      const target = languageTarget(path, importer)
      return target === undefined ? undefined : { path: target, external: true }
    })
  },
}

const REGEX_FOLLOWS = new Set([...'(,=:[!&|?{};+-*%<>~^'])
const REGEX_KEYWORDS = /\b(return|typeof|instanceof|in|of|new|delete|void|throw|case|do|else|yield|await)$/

/**
 * The code of a bundle with every string, template, regular expression and comment blanked: a string or template
 * becomes "S<n>" (its text is strings[n]), a regular expression /R/, a comment a space. Line breaks are kept.
 */
export function codeOf(js: string): { code: string; strings: string[] } {
  const strings: string[] = []
  let code = ''
  let i = 0
  const stack: number[] = []
  const lastSignificant = (): string => code.replace(/\s+$/, '')
  const blankString = (text: string) => {
    code += `"S${strings.length}"`
    strings.push(text)
  }
  const template = (): void => {
    let text = ''
    i++
    while (i < js.length) {
      const c = js[i]
      if (c === '\\') { text += js.slice(i, i + 2); i += 2; continue }
      if (c === '`') { i++; break }
      if (c === '$' && js[i + 1] === '{') {
        blankString(text)
        text = ''
        code += '+('
        i += 2
        stack.push(0)
        return
      }
      text += c
      i++
    }
    blankString(text)
  }
  while (i < js.length) {
    const c = js[i]
    const next = js[i + 1]
    if (c === '/' && next === '/') {
      while (i < js.length && js[i] !== '\n') i++
      code += ' '
    } else if (c === '/' && next === '*') {
      const close = js.indexOf('*/', i + 2)
      const end = close === -1 ? js.length : close + 2
      code += js.slice(i, end).replace(/[^\n]/g, '').padStart(1, ' ')
      i = end
    } else if (c === '"' || c === "'") {
      let text = ''
      i++
      while (i < js.length && js[i] !== c && js[i] !== '\n') {
        if (js[i] === '\\') { text += js[i + 1] ?? ''; i += 2; continue }
        text += js[i]
        i++
      }
      i++
      blankString(text)
    } else if (c === '`') {
      template()
    } else if (c === '}' && stack.length > 0 && stack[stack.length - 1] === 0) {
      stack.pop()
      code += ')+'
      template()
    } else if (c === '/') {
      const before = lastSignificant()
      const last = before[before.length - 1]
      if (last === undefined || REGEX_FOLLOWS.has(last) || REGEX_KEYWORDS.test(before)) {
        i++
        let inClass = false
        while (i < js.length && js[i] !== '\n') {
          if (js[i] === '\\') { i += 2; continue }
          if (js[i] === '[') inClass = true
          else if (js[i] === ']') inClass = false
          else if (js[i] === '/' && !inClass) break
          i++
        }
        i++
        while (i < js.length && /[a-z]/i.test(js[i])) i++
        code += '/R/'
      } else {
        code += c
        i++
      }
    } else {
      if (stack.length > 0) {
        if (c === '{') stack[stack.length - 1]++
        else if (c === '}') stack[stack.length - 1]--
      }
      code += c
      i++
    }
  }
  return { code, strings }
}

const IMPORT_FROM = /^import\b[^;"]*?\bfrom\s*"S(\d+)";?[ \t]*$/gm

/** The specifiers of a bundle's top-level static `import … from` statements, ignoring comments and strings. */
export function bundleImports(js: string): string[] {
  const { code, strings } = codeOf(js)
  return [...code.matchAll(IMPORT_FROM)].map(([, n]) => strings[Number(n)])
}

/** Problems shared by both bundles: imports other than a top-level `import … from`, re-exports, dynamic loading. */
function loadingProblems(code: string): string[] {
  const problems: string[] = []
  if (/\bimport\s*"S\d+"/.test(code)) problems.push('it imports a module for its side effects')
  if (/\bimport\s*\(|\brequire\s*\(/.test(code)) problems.push('it loads a module dynamically')
  if (/\bexport\b[^;]*?\bfrom\s*"S\d+"/.test(code)) problems.push('it re-exports a module')
  const froms = (code.match(/\bfrom\s*"S\d+"/g) ?? []).length
  const imports = [...code.matchAll(IMPORT_FROM)].length
  const reexports = (code.match(/\bexport\b[^;]*?\bfrom\s*"S\d+"/g) ?? []).length
  if (froms !== imports + reexports) problems.push(`it has ${froms - imports - reexports} imports that are not a top-level static import`)
  return problems
}

const DYNAMIC_IMPORT = /\bimport\s*\(\s*"S(\d+)"\s*\)/g

/** The language files a bundle loads on demand, as it names them. */
export function bundleLanguages(js: string): string[] {
  const { code, strings } = codeOf(js)
  return [...code.matchAll(DYNAMIC_IMPORT)].map(([, n]) => strings[Number(n)]).filter(spec => LANGUAGE_IMPORTS.includes(spec))
}

/** The module markers (`// <path>` lines) of a bundle. */
export function bundleModules(js: string): string[] {
  return [...js.matchAll(/^\/\/ (\S+\.tsx?)$/gm)].map(([, path]) => path)
}

/** What is wrong with a core bundle, or nothing: it may import nothing at run time. */
export function coreBundleProblems(js: string): string[] {
  const { code } = codeOf(js)
  const problems = loadingProblems(code)
  if ([...code.matchAll(IMPORT_FROM)].length > 0) problems.push('it imports a module at run time; the package has no runtime dependency')
  return problems
}

/**
 * What is wrong with a UI bundle (module markers already relative to the repo), or nothing. It may import only
 * UI_BUNDLE_IMPORTS, each by a top-level static `import … from`, and must import the core entry. It must not load
 * anything dynamically but the language files (LANGUAGE_IMPORTS, every one of them) or for its side effects, re-export, use the development JSX runtime, carry a core module other
 * than UI_CORE_MODULES, or define an engine name.
 */
export function uiBundleProblems(js: string): string[] {
  const { code: whole, strings } = codeOf(js)
  const code = whole.replace(DYNAMIC_IMPORT, (found, n: string) => (LANGUAGE_IMPORTS.includes(strings[Number(n)]) ? 'language()' : found))
  const problems = loadingProblems(code)
  const missing = LANGUAGE_IMPORTS.filter(spec => !bundleLanguages(js).includes(spec))
  if (missing.length > 0) problems.push(`it does not load ${missing.join(', ')}`)
  const imports = [...code.matchAll(IMPORT_FROM)].map(([, n]) => strings[Number(n)])
  const stray = imports.filter(spec => !UI_BUNDLE_IMPORTS.includes(spec))
  if (stray.length > 0) problems.push(`it imports ${stray.join(', ')}; it may import only ${UI_BUNDLE_IMPORTS.join(', ')}`)
  if (!imports.includes(CORE_IMPORT)) problems.push(`it does not import the core entry ${CORE_IMPORT}`)
  if (/\bjsxDEV\b/.test(code) || strings.some(text => text.includes('jsx-dev-runtime'))) problems.push('it uses the development JSX runtime')
  const engine = ENGINE_NAMES.filter(name => new RegExp(`\\b(function\\*?|var|let|const|class)\\s+${name}\\b`).test(code))
  if (engine.length > 0) problems.push(`it defines ${engine.join(', ')}, which the core entry provides`)
  const engineModules = [...new Set(bundleModules(js))].filter(m => !m.startsWith('packages/assistant/src/ui/') && !UI_CORE_MODULES.includes(m))
  const eager = bundleModules(js).filter(m => m.startsWith(LANGUAGE_DIR))
  if (eager.length > 0) problems.push(`it carries ${eager.join(', ')}, which are loaded on demand`)
  if (engineModules.length > 0) problems.push(`it carries ${engineModules.join(', ')}, which the core entry provides`)
  return problems
}

/**
 * Bundles one entry into one ES module with Bun.build. The core (src/index.ts) may import nothing at run time. The UI
 * (src/ui/index.ts) imports the core entry as ./index.js and React (see uiBundleProblems); the few core helpers it uses
 * directly are bundled. Every module the bundle carries must be one of the package's sources, so no copy of React or
 * officeview gets in. A language file (src/ui/i18n/locales/<tag>.ts) is a bundle of its own that imports nothing.
 */
async function bundle(entry: 'index' | 'ui' | 'language', outFile: string, language = ''): Promise<{ imports: string[]; modules: string[] }> {
  const bun = (globalThis as { Bun?: BunBuild }).Bun
  if (!bun) throw new Error('build-package.ts bundles with Bun.build: run it with bun')
  const entryPath = entry === 'index' ? join(srcDir, 'index.ts') : entry === 'ui' ? join(srcDir, 'ui', 'index.ts') : join(repoRoot, LANGUAGE_DIR, `${language}.ts`)
  const external = entry === 'ui' ? [PEER, ...UI_PEERS] : [PEER]
  const result = await bun.build({
    entrypoints: [entryPath],
    root: repoRoot,
    target: 'browser',
    format: 'esm',
    external,
    minify: false,
    jsx: { runtime: 'automatic', importSource: 'react', development: false },
    plugins: entry === 'ui' ? [coreEntryExternal, languagesExternal] : [],
  })
  if (!result.success) throw new Error(`Bun.build failed:\n${result.logs.map(log => log.message).join('\n')}`)
  const chunks = result.outputs.filter(output => output.kind === 'entry-point')
  if (chunks.length !== 1 || result.outputs.length !== 1) throw new Error(`Bun.build wrote ${result.outputs.length} outputs for ${entry}; expected one entry point`)
  const bundled = await chunks[0].text()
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
  if (entry === 'language' && modules.join() !== `${LANGUAGE_DIR}${language}.ts`) throw new Error(`the bundle of the language ${language} contains ${modules.join(', ')}`)
  if (modules.length === 0) throw new Error(`the ${entry} bundle has no module markers`)
  const problems = entry === 'ui' ? uiBundleProblems(js) : coreBundleProblems(js)
  if (problems.length > 0) throw new Error(`the ${entry} bundle is wrong: ${problems.join('; ')}`)
  writeFileSync(outFile, js)
  return { imports: bundleImports(js), modules }
}

export async function buildPackage(outDir: string, opts: { officeviewTypes?: string } = {}): Promise<{ files: string[]; bytes: number }> {
  const out = resolve(outDir)
  assertSafeOutDir(out)
  const temp = realpathSync(mkdtempSync(join(tmpdir(), 'assistant-build-')))
  try {
    const officeviewEntry = opts.officeviewTypes ? join(resolve(opts.officeviewTypes), 'index.d.ts') : emitOfficeviewTypes(join(temp, 'officeview'))
    const declarationDir = join(temp, 'declarations')
    const config = writeBuildConfig(temp, officeviewEntry, declarationDir)
    const expectedDeclarations = assertOnlyPackageSources(tsc(['-p', config, '--listFilesOnly']))
    tsc(['-p', config])

    rmSync(out, { recursive: true, force: true })
    mkdirSync(out, { recursive: true })
    writeFileSync(join(out, BUILD_MARKER), BUILD_MARKER_CONTENT)
    const dist = join(out, 'dist')
    const declarations = filesUnder(declarationDir)
    assertDeclarationsMatch(expectedDeclarations, declarations.map(file => relative(declarationDir, file).split(sep).join('/')))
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
    mkdirSync(join(dist, 'locales'), { recursive: true })
    for (const language of LANGUAGES) await bundle('language', join(dist, 'locales', `${language}.js`), language)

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
