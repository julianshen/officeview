/**
 * Builds the `@officeview/stream-server` package into `server/dist/`:
 *
 *   bun server/scripts/build.ts
 *
 *   dist/index.js           the library (`createStreamServer`, the hook types)
 *   dist/index.d.ts, …      its types
 *   dist/cli.js             the `officeview-server` command
 *   dist/render-worker.js   what each render worker runs
 *   dist/python-job-worker.js   the thread a Python run is prepared in
 *   dist/harfbuzz.wasm      the text shaper, which the bundle reads from beside itself
 *   dist/fontpack/          the pinned font pack
 *   dist/fonts/             the math font
 *   dist/python/ovpy/       the Python side of Python cells
 *   dist/package.json       the package as published: the library's version, and the two packages that are
 *                           not bundled (a native canvas, and an encoder that reads its own WebAssembly file)
 *
 * The library source the server imports is bundled in, so the package needs no checkout. The `canvas` specifier the
 * library draws through is wired to the napi shim here; a checkout does that with a preload (`paths.ts`).
 * Nothing is published by this script.
 */
import { cpSync, mkdirSync, readFileSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { dirname, join, resolve } from 'node:path'

const server = resolve(import.meta.dir, '..'), root = resolve(server, '..'), out = join(server, 'dist')
const EXTERNAL = ['@napi-rs/canvas', '@jsquash/webp'] as const
const json = (p: string) => JSON.parse(readFileSync(p, 'utf8')) as Record<string, unknown>

rmSync(out, { recursive: true, force: true })
mkdirSync(out, { recursive: true })

const built = await Bun.build({
  entrypoints: [join(server, 'src/index.ts'), join(server, 'src/cli.ts'), join(server, 'src/worker/entry.ts'), join(server, 'src/python/job-entry.ts')],
  outdir: out, target: 'bun', format: 'esm', naming: '[name].js', sourcemap: 'none', minify: false,
  external: EXTERNAL.flatMap((name) => [name, `${name}/*`]),
  define: { OV_BUNDLED: 'true' },
  plugins: [{ name: 'canvas-is-napi', setup(b) { b.onResolve({ filter: /^canvas$/ }, () => ({ path: join(root, 'scripts/stream-s0/napi-shim.ts') })) } }],
})
if (!built.success) {
  for (const l of built.logs) console.error(String(l))
  process.exit(1)
}

renameSync(join(out, 'entry.js'), join(out, 'render-worker.js'))
renameSync(join(out, 'job-entry.js'), join(out, 'python-job-worker.js'))

// The command file must say what runs it: Bun, since the server uses Bun's own server, SQLite and workers.
const cli = join(out, 'cli.js'), cliText = readFileSync(cli, 'utf8')
writeFileSync(cli, cliText.startsWith('#!') ? cliText : `#!/usr/bin/env bun\n${cliText}`, { mode: 0o755 })

cpSync(join(root, 'fontpack'), join(out, 'fontpack'), { recursive: true })
const require = createRequire(import.meta.url)
mkdirSync(join(out, 'fonts'), { recursive: true })
cpSync(join(dirname(require.resolve('@officeview/omml/package.json')), 'fonts'), join(out, 'fonts'), { recursive: true })
// harfbuzzjs is bundled, not a dependency: it awaits its WebAssembly as it loads, and a worker that starts with
// such an import loses the message the pool sends it first (`worker/entry.ts`).
cpSync(join(dirname(require.resolve('harfbuzzjs')), 'harfbuzz.wasm'), join(out, 'harfbuzz.wasm'))
cpSync(join(server, 'python/ovpy'), join(out, 'python/ovpy'), { recursive: true })
cpSync(join(root, 'LICENSE'), join(out, 'LICENSE'))
cpSync(join(server, 'README.md'), join(out, 'README.md'))

// Types: what `index.ts` exports and the few declarations those name, beside the bundle. The compiler writes one
// for every file of the server; only the ones reachable from the entry are kept.
const types = join(out, '.types'), tsc = Bun.spawnSync([process.execPath, 'x', 'tsc', '-p', join(server, 'tsconfig.types.json')], { cwd: server, stdout: 'inherit', stderr: 'inherit' })
if (tsc.exitCode !== 0) process.exit(1)
const kept = new Set<string>(), todo = ['index']
while (todo.length) {
  const name = todo.pop()!
  if (kept.has(name)) continue
  kept.add(name)
  const text = readFileSync(join(types, 'server/src', `${name}.d.ts`), 'utf8')
  for (const m of text.matchAll(/(?:from|import\()\s*['"]\.\/([^'"]+)['"]/g)) todo.push(m[1]!)
  // A declaration that reaches outside the server's own folder would need the library's, which are not shipped.
  if (/(?:from|import\()\s*['"]\.\.\//.test(text) || name.includes('/')) { console.error(`the types of ${name} reach outside server/src: keep the library entry's types self-contained`); process.exit(1) }
  cpSync(join(types, 'server/src', `${name}.d.ts`), join(out, `${name}.d.ts`))
}
rmSync(types, { recursive: true, force: true })

// The versions that were built and tested against, exactly: the canvas version is part of the layout fingerprint.
const lib = json(join(root, 'package.json'))
const installed = (name: string) => json(require.resolve(`${name}/package.json`)).version as string
writeFileSync(join(out, 'package.json'), `${JSON.stringify({
  name: '@officeview/stream-server',
  version: lib.version,
  description: 'The OfficeView stream server: renders Office documents on the server and streams the pages to the OfficeView viewer. Runs on Bun.',
  license: lib.license, repository: lib.repository, homepage: lib.homepage, author: lib.author,
  type: 'module',
  main: './index.js',
  types: './index.d.ts',
  exports: { '.': { types: './index.d.ts', default: './index.js' }, './package.json': './package.json' },
  bin: { 'officeview-server': './cli.js' },
  engines: { bun: '>=1.4.5' },
  dependencies: Object.fromEntries(EXTERNAL.map((name) => [name, installed(name)])),
}, null, 2)}\n`)

for (const name of ['index.js', 'cli.js', 'render-worker.js', 'python-job-worker.js']) console.log(`${name}  ${(statSync(join(out, name)).size / 1024 / 1024).toFixed(1)} MB`)
