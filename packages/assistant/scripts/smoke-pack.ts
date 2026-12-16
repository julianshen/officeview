/**
 * Smoke-tests the published shape of @officeview/assistant: packs a build with `npm pack`, installs the tarball into a
 * fresh consumer outside the repo (offline; the package has no dependencies, and its peer officeview is given to the
 * consumer as officeview's own declarations) and runs these checks against the install:
 *   node  - a plain .mjs consumer creates the tools with a fake viewer ref and runs them
 *   types - the repo's tsc accepts a correct consumer and rejects a wrong one (node10, nodenext and bundler)
 *   decls - the installed declarations import only relative files inside the package and 'officeview'
 *   files - the tarball lists dist/index.js, dist/index.d.ts, package.json and README.md, and no src/, tests/ or scripts/
 *   git   - `git status --short` in the repo is the same after the run as before it
 * Prints one line per check and exits 0 only when all pass.
 *
 *   bun packages/assistant/scripts/smoke-pack.ts [packDir]   (default: build into a fresh directory under os.tmpdir())
 */
import { spawnSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { BUILD_MARKER, PEER, buildPackage, emitOfficeviewTypes } from './build-package'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')

/** Environment for npm: its cache and logs go under the run's temp root, and it checks for no updates. */
let npmEnv: NodeJS.ProcessEnv = process.env

function useTempRoot(temp: string): void {
  npmEnv = { ...process.env, npm_config_cache: join(temp, 'npm-cache'), npm_config_logs_dir: join(temp, 'npm-logs'), npm_config_update_notifier: 'false' }
}

function run(command: string, args: string[], cwd: string): { status: number | null; out: string } {
  const result = spawnSync(command, args, { cwd, encoding: 'utf8', env: npmEnv })
  return { status: result.status, out: `${result.stdout ?? ''}${result.stderr ?? ''}${result.error?.message ?? ''}` }
}

function must(command: string, args: string[], cwd: string): string {
  const { status, out } = run(command, args, cwd)
  if (status !== 0) throw new Error(`${command} ${args.join(' ')} exited ${status}:\n${out}`)
  return out
}

/** Refuses a directory that is not a build of build-package.ts, or whose manifest declares scripts, before npm reads it. */
function assertPackable(packDir: string): void {
  if (!existsSync(join(packDir, BUILD_MARKER))) throw new Error(`${packDir} has no ${BUILD_MARKER}; is it a build-package.ts build?`)
  const manifestPath = join(packDir, 'package.json')
  if (!existsSync(manifestPath)) throw new Error(`${packDir} has no package.json`)
  const manifest = JSON.parse(readFileSync(manifestPath, 'utf8')) as Record<string, unknown>
  if (manifest.scripts !== undefined) throw new Error(`${manifestPath} declares scripts; refusing to pack it`)
}

const gitStatus = (): string => must('git', ['status', '--short'], repoRoot)

const NODE_CHECK = `
import { createDocumentTools } from '@officeview/assistant'

const fail = message => { console.error(message); process.exit(1) }
if (process.versions.bun) fail('check.mjs ran under bun, not node')
const expect = (label, actual, expected) => {
  if (JSON.stringify(actual) !== JSON.stringify(expected)) fail(label + ': got ' + JSON.stringify(actual) + ', expected ' + JSON.stringify(expected))
}

const empty = createDocumentTools({ current: null })
expect('names', empty.definitions.map(d => d.name), ['get_outline', 'get_text', 'get_cells', 'search', 'show_match', 'go_to', 'slideshow'])
expect('no viewer', (await empty.run('get_outline', {})).error, 'no-viewer')
expect('unknown tool', (await empty.run('nope', {})).error, 'unknown-tool')
expect('undefined input', (await empty.run('get_outline', undefined)).error, 'bad-input')

const controller = {
  outline: async () => ({ kind: 'document', count: 2, headings: [{ level: 1, text: 'Intro' }], copyAllowed: true }),
  text: async () => ({ text: 'hello world' }),
  where: () => ({ kind: 'document', page: 0, count: 2, presenting: false }),
  goTo: async () => ({ kind: 'document', page: 1, count: 2, presenting: false }),
  slideshow: () => null,
  on: () => () => undefined,
}
const tools = createDocumentTools({ current: { controller: async () => controller } }, { limits: { textChars: 5 } })
expect('outline', await tools.run('get_outline', {}), { kind: 'document', count: 2, copy_allowed: true, headings: [{ level: 1, text: 'Intro' }], truncated: false })
expect('text', await tools.run('get_text', { page: 1 }), { page: 1, text: 'hello', truncated: true, next_offset: 5, total_chars: 11 })
expect('go_to', await tools.run('go_to', { page: 2 }), { kind: 'document', page: 2, count: 2, presenting: false })
expect('slideshow', (await tools.run('slideshow', { action: 'next' })).error, 'not-a-presentation')
console.log('node ' + process.version + ', ' + tools.definitions.length + ' tools ran against a fake viewer')
`

const GOOD_TS = `
import { createDocumentTools, type DocumentTools, type DocumentToolsOptions, type ToolDefinition, type ToolError } from '@officeview/assistant'
import type { OfficeViewerHandle } from 'officeview'

const ref: { current: OfficeViewerHandle | null } = { current: null }
const options: DocumentToolsOptions = { limits: { textChars: 2000 }, requestSlideshow: async ({ from }) => (from === undefined ? 'started' : 'dismissed') }
const tools: DocumentTools = createDocumentTools(ref, options)
export const names: string[] = tools.definitions.map((d: ToolDefinition) => d.name)
export async function first(): Promise<ToolError | undefined> {
  const result = await tools.run('get_outline', {})
  return typeof result === 'object' && result !== null && 'error' in result ? (result as ToolError) : undefined
}
`

const BAD_TS = `
import { createDocumentTools } from '@officeview/assistant'

export const tools = createDocumentTools({ current: null }, { limits: { textChars: 'many' } })
`

const TYPE_MODES: Array<[string, string[]]> = [
  ['nodenext', ['--module', 'nodenext', '--moduleResolution', 'nodenext']],
  ['bundler', ['--module', 'esnext', '--moduleResolution', 'bundler']],
  ['node10', ['--module', 'commonjs', '--moduleResolution', 'node10']],
]

function checkTypes(consumer: string): string {
  const tsc = createRequire(join(repoRoot, 'package.json')).resolve('typescript/bin/tsc')
  writeFileSync(join(consumer, 'good.ts'), GOOD_TS)
  writeFileSync(join(consumer, 'bad.ts'), BAD_TS)
  for (const [mode, options] of TYPE_MODES) {
    const tscRun = (file: string) => run(process.execPath, [tsc, '--noEmit', '--strict', '--skipLibCheck', '--target', 'es2020', '--lib', 'es2020,dom', ...options, file], consumer)
    const good = tscRun('good.ts')
    if (good.status !== 0) throw new Error(`${mode}: good.ts did not compile:\n${good.out}`)
    const bad = tscRun('bad.ts')
    if (bad.status === 0 || !/bad\.ts\(4,\d+\): error TS2322/.test(bad.out) || /TS2307|TS7016/.test(bad.out)) {
      throw new Error(`${mode}: bad.ts did not fail with the expected type error:\n${bad.out}`)
    }
  }
  return `good.ts compiles and bad.ts fails with TS2322 under ${TYPE_MODES.map(([mode]) => mode).join(', ')}`
}

const SPECIFIER = /(?:\bfrom\s*|\bimport\s*\(\s*|\bimport\s+)(['"])([^'"]+)\1/g

function checkDeclarations(installed: string): string {
  const dist = join(installed, 'dist')
  const files = (function walk(dir: string): string[] {
    return readdirSync(dir).flatMap(name => (statSync(join(dir, name)).isDirectory() ? walk(join(dir, name)) : [join(dir, name)]))
  })(dist).filter(file => file.endsWith('.d.ts'))
  let peerImports = 0
  for (const file of files) {
    for (const [, , spec] of readFileSync(file, 'utf8').matchAll(SPECIFIER)) {
      if (spec === PEER) {
        peerImports++
        continue
      }
      if (!spec.startsWith('./') && !spec.startsWith('../')) throw new Error(`${file.slice(installed.length + 1)} imports ${spec}`)
      if (!spec.endsWith('.js')) throw new Error(`${file.slice(installed.length + 1)} imports ${spec} without .js`)
      const target = resolve(dirname(file), spec.replace(/\.js$/, '.d.ts'))
      if (!target.startsWith(dist + sep) || !existsSync(target)) throw new Error(`${file.slice(installed.length + 1)} imports ${spec}, not a declaration file of the package`)
    }
  }
  if (!/from 'officeview'/.test(readFileSync(join(dist, 'types.d.ts'), 'utf8'))) throw new Error(`dist/types.d.ts does not import from '${PEER}'`)
  const js = readFileSync(join(dist, 'index.js'), 'utf8')
  if (/\bfrom\s*['"]|\bimport\s*\(|\brequire\s*\(/.test(js)) throw new Error('dist/index.js imports a module at run time')
  if (/['"]bun:/.test(js)) throw new Error('dist/index.js names a bun: module')
  const modules = [...js.matchAll(/^\/\/ (\S+\.tsx?)$/gm)].map(([, path]) => path)
  const foreign = modules.filter(path => !path.startsWith('packages/assistant/src/'))
  if (modules.length === 0 || foreign.length > 0) throw new Error(`dist/index.js bundles modules outside packages/assistant/src: ${foreign.join(', ') || '(no module markers found)'}`)
  return `${files.length} declaration files; relative imports end in .js and stay in dist; ${peerImports} imports of '${PEER}'; dist/index.js imports nothing and bundles only ${modules.length} package modules`
}

function checkFiles(packDir: string, temp: string): string {
  const listing = JSON.parse(must('npm', ['pack', packDir, '--dry-run', '--json', '--ignore-scripts'], temp)) as Array<{ files: Array<{ path: string }> }>
  const paths = listing[0].files.map(file => file.path)
  const leaked = paths.filter(path => /^(src|tests|scripts)\//.test(path))
  if (leaked.length > 0) throw new Error(`the tarball lists ${leaked.join(', ')}`)
  const missing = ['dist/index.js', 'dist/index.d.ts', 'package.json', 'README.md'].filter(path => !paths.includes(path))
  if (missing.length > 0) throw new Error(`the tarball lacks ${missing.join(', ')}`)
  if (!existsSync(join(packDir, BUILD_MARKER))) throw new Error(`${packDir} has no ${BUILD_MARKER}; is it a build-package.ts build?`)
  if (paths.includes(BUILD_MARKER)) throw new Error(`the tarball lists the build marker ${BUILD_MARKER}`)
  return `${paths.length} files, none under src/, tests/ or scripts/, no ${BUILD_MARKER}`
}

/** officeview's declarations as the consumer's installed peer: a package.json naming them, and the .d.ts files. */
function installPeer(consumer: string, officeviewTypes: string): void {
  const peer = join(consumer, 'node_modules', PEER)
  mkdirSync(peer, { recursive: true })
  cpSync(officeviewTypes, join(peer, 'dist'), { recursive: true })
  const manifest = { name: PEER, version: '0.13.0', type: 'module', types: './dist/index.d.ts', exports: { '.': { types: './dist/index.d.ts' } } }
  writeFileSync(join(peer, 'package.json'), `${JSON.stringify(manifest, null, 2)}\n`)
}

async function main(before: string): Promise<number> {
  const temp = realpathSync(mkdtempSync(join(tmpdir(), 'assistant-smoke-')))
  useTempRoot(temp)
  try {
    const officeviewTypes = join(temp, 'officeview-types')
    emitOfficeviewTypes(officeviewTypes)
    let packDir = process.argv[2] ? resolve(process.argv[2]) : undefined
    if (!packDir) {
      packDir = join(temp, 'pack')
      const built = await buildPackage(packDir, { officeviewTypes })
      console.log(`built ${packDir}: ${built.files.length} files, ${built.bytes} bytes`)
    }
    assertPackable(packDir)

    const packs = join(temp, 'packs')
    mkdirSync(packs)
    const packed = JSON.parse(must('npm', ['pack', packDir, '--pack-destination', packs, '--json', '--ignore-scripts'], temp)) as Array<{ unpackedSize: number }>
    const tarballs = readdirSync(packs).filter(name => name.endsWith('.tgz'))
    if (tarballs.length !== 1) throw new Error(`npm pack wrote ${tarballs.length} tarballs: ${tarballs.join(', ')}`)
    const tarballFile = join(packs, tarballs[0])
    console.log(`tarball ${tarballFile.slice(packs.length + 1)}: ${statSync(tarballFile).size} bytes (unpacked ${packed[0].unpackedSize} bytes)`)

    const consumer = join(temp, 'consumer')
    mkdirSync(consumer)
    writeFileSync(join(consumer, 'package.json'), `${JSON.stringify({ type: 'module', private: true }, null, 2)}\n`)
    must('npm', ['install', tarballFile, '--offline', '--legacy-peer-deps', '--no-audit', '--no-fund', '--ignore-scripts'], consumer)
    installPeer(consumer, officeviewTypes)
    const installed = realpathSync(join(consumer, 'node_modules', '@officeview', 'assistant'))

    const checks: Array<[string, () => string | Promise<string>]> = [
      ['node', () => {
        writeFileSync(join(consumer, 'check.mjs'), NODE_CHECK)
        const node = run('node', ['check.mjs'], consumer)
        if (node.status !== 0) throw new Error(node.out.trim())
        return node.out.trim()
      }],
      ['types', () => checkTypes(consumer)],
      ['decls', () => checkDeclarations(installed)],
      ['files', () => checkFiles(packDir, temp)],
      ['git', () => {
        const after = gitStatus()
        if (after !== before) throw new Error(`git status --short changed during the run:\nbefore:\n${before || '(clean)\n'}after:\n${after || '(clean)\n'}`)
        return before === '' ? 'the repo is clean before and after' : 'git status --short is unchanged'
      }],
    ]
    let failed = 0
    for (const [name, check] of checks) {
      try {
        console.log(`PASS ${name}: ${await check()}`)
      } catch (error) {
        failed++
        console.log(`FAIL ${name}: ${error instanceof Error ? error.message : String(error)}`)
      }
    }
    return failed === 0 ? 0 : 1
  } finally {
    rmSync(temp, { recursive: true, force: true })
  }
}

try {
  process.exitCode = await main(gitStatus())
} catch (error) {
  console.log(`FAIL setup: ${error instanceof Error ? error.message : String(error)}`)
  process.exitCode = 1
}
