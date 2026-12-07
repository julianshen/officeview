/**
 * Smoke-tests the published shape of @officeview/omml: packs a build with `npm pack`, installs the tarball into a fresh
 * consumer outside the repo (offline; the package has no dependencies) and runs four checks against the install:
 *   node  - a plain .mjs consumer parses, lays out and draws with the bundled font read from node_modules
 *   types - the repo's tsc accepts a correct consumer and rejects a wrong one (node10, nodenext and bundler)
 *   vite  - the repo's vite builds a page that references the font URL and emits (or inlines) the font
 *   files - the tarball lists no src/, tests/ or scripts/ path
 * Prints one line per check and exits 0 only when all pass.
 *
 *   bun packages/omml/scripts/smoke-pack.ts [packDir]   (default: build into a fresh directory under os.tmpdir())
 */
import { spawnSync } from 'node:child_process'
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { dirname, join, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { BUILD_MARKER, buildPackage } from './build-package'

const packageDir = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const repoRoot = resolve(packageDir, '../..')
const FONT_BYTES = 838_652
const XML = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a+b</m:t></m:r></m:oMath>'

function run(command: string, args: string[], cwd: string): { status: number | null; out: string } {
  const result = spawnSync(command, args, { cwd, encoding: 'utf8' })
  return { status: result.status, out: `${result.stdout ?? ''}${result.stderr ?? ''}${result.error?.message ?? ''}` }
}

function must(command: string, args: string[], cwd: string): string {
  const { status, out } = run(command, args, cwd)
  if (status !== 0) throw new Error(`${command} ${args.join(' ')} exited ${status}:\n${out}`)
  return out
}

const NODE_CHECK = `
import { existsSync, readFileSync, realpathSync } from 'node:fs'
import { join, sep } from 'node:path'
import { fileURLToPath } from 'node:url'
import { draw, layout, loadFont, parse, toLinearText } from '@officeview/omml'
import { stixTwoMathUrl } from '@officeview/omml/stix-two-math'

const fail = message => { console.error(message); process.exit(1) }
if (process.versions.bun) fail('check.mjs ran under bun, not node')
const fontsDir = realpathSync(join(process.cwd(), 'node_modules', '@officeview', 'omml', 'fonts')) + sep
const fontPath = fileURLToPath(stixTwoMathUrl().href)
if (!existsSync(fontPath)) fail('font missing: ' + fontPath)
if (!realpathSync(fontPath).startsWith(fontsDir)) fail('font outside ' + fontsDir + ': ' + fontPath)
const font = loadFont(readFileSync(fontPath))
if ('refused' in font) fail('loadFont refused: ' + font.reason + ': ' + font.detail)
const tree = parse(${JSON.stringify(XML)})
if ('refused' in tree) fail('parse refused: ' + tree.reason + ': ' + tree.detail)
const text = toLinearText(tree)
if (text !== 'a+b') fail('toLinearText gave ' + JSON.stringify(text))
const result = layout(tree, { font, fontSize: 12 })
if ('refused' in result) fail('layout refused: ' + result.reason + ': ' + result.detail)
const box = result.lines[0]
if (!(box && box.width > 0)) fail('box width is not positive: ' + (box && box.width))
const calls = []
const ctx = { fillStyle: '' }
for (const name of ['save', 'restore', 'beginPath', 'moveTo', 'lineTo', 'bezierCurveTo', 'closePath', 'fill', 'fillRect']) ctx[name] = () => { calls.push(name) }
draw(ctx, box, 0, box.ascent, { color: '#000' })
const fills = calls.filter(name => name === 'fill').length
if (fills < 1) fail('draw recorded no fill: ' + calls.join(','))
console.log('node ' + process.version + ', width ' + box.width.toFixed(3) + ', ' + fills + ' fills')
`

const GOOD_TS = `
import { draw, layout, loadFont, parse, toLinearText, type MathBox, type MathCanvas } from '@officeview/omml'
import { stixTwoMathUrl, type FontUrl } from '@officeview/omml/stix-two-math'

export function render(bytes: Uint8Array, xml: string, ctx: MathCanvas): { text: string; boxes: MathBox[] } | string {
  const url: FontUrl = stixTwoMathUrl()
  const font = loadFont(bytes)
  if ('refused' in font) return font.reason + ' ' + url.href
  const tree = parse(xml)
  if ('refused' in tree) return tree.reason
  const result = layout(tree, { font, fontSize: 12, display: true, width: 400 })
  if ('refused' in result) return result.reason
  let y = 0
  for (const line of result.lines) {
    y += line.ascent
    draw(ctx, line, line.x ?? 0, y, { color: '#000' })
    y += line.descent
  }
  return { text: toLinearText(tree), boxes: result.lines }
}
`

const BAD_TS = `
import { layout } from '@officeview/omml'

export const result = layout('not a tree', {})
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
    const tscRun = (file: string) => run(process.execPath, [tsc, '--noEmit', '--strict', '--target', 'es2020', ...options, file], consumer)
    const good = tscRun('good.ts')
    if (good.status !== 0) throw new Error(`${mode}: good.ts did not compile:\n${good.out}`)
    const bad = tscRun('bad.ts')
    // TS2345: the string is not assignable to MathTree. A missing module (TS2307) or an implicit any would not prove the types.
    if (bad.status === 0 || !/bad\.ts\(4,\d+\): error TS2345/.test(bad.out) || /TS2307|TS7016/.test(bad.out)) {
      throw new Error(`${mode}: bad.ts did not fail with the expected type error:\n${bad.out}`)
    }
  }
  return `good.ts compiles and bad.ts fails with TS2345 under ${TYPE_MODES.map(([mode]) => mode).join(', ')}`
}

async function checkVite(consumer: string): Promise<string> {
  const { build } = await import('vite')
  writeFileSync(join(consumer, 'index.html'), '<!doctype html><html><body><script type="module" src="./main.js"></script></body></html>\n')
  writeFileSync(join(consumer, 'main.js'), "import { stixTwoMathUrl } from '@officeview/omml/stix-two-math'\ndocument.body.dataset.font = stixTwoMathUrl().href\n")
  const installed = realpathSync(join(consumer, 'node_modules', '@officeview', 'omml')) + sep
  const resolved: string[] = []
  const outDir = join(consumer, 'dist')
  await build({
    root: consumer,
    configFile: false,
    logLevel: 'silent',
    build: { outDir, emptyOutDir: true },
    plugins: [{
      name: 'omml-smoke-record',
      enforce: 'post',
      load(id: string) {
        if (id.includes('omml')) resolved.push(id.split('?')[0])
        return null
      },
    }],
  })
  const omml = resolved.filter(id => /[\\/]dist[\\/]stix\.js$/.test(id))
  if (omml.length === 0) throw new Error(`the build loaded no stix.js; loaded: ${resolved.join(', ') || 'nothing'}`)
  const foreign = omml.filter(id => !realpathSync(id).startsWith(installed))
  if (foreign.length > 0) throw new Error(`stix.js resolved outside the consumer's install: ${foreign.join(', ')}`)

  const files = (function walk(dir: string): string[] {
    return readdirSync(dir).flatMap(name => (statSync(join(dir, name)).isDirectory() ? walk(join(dir, name)) : [join(dir, name)]))
  })(outDir)
  const otf = files.filter(file => file.endsWith('.otf'))
  if (otf.length === 1 && statSync(otf[0]).size === FONT_BYTES) return `font emitted as ${otf[0].slice(outDir.length + 1)} (${FONT_BYTES} bytes)`
  if (otf.length > 0) throw new Error(`unexpected .otf output: ${otf.map(file => `${file} ${statSync(file).size}`).join(', ')}`)
  const inline = files.filter(file => file.endsWith('.js')).map(file => readFileSync(file, 'utf8')).join('\n')
  const dataUrl = /data:(?:font\/otf|application\/octet-stream|font\/opentype)?;base64,([A-Za-z0-9+/=]+)/.exec(inline)
  if (dataUrl && Buffer.from(dataUrl[1], 'base64').length === FONT_BYTES) return `font inlined as a data: URL (${FONT_BYTES} bytes)`
  throw new Error(`no ${FONT_BYTES}-byte .otf asset in the build: ${files.map(file => file.slice(outDir.length + 1)).join(', ')}`)
}

function checkFiles(packDir: string, temp: string): string {
  const listing = JSON.parse(must('npm', ['pack', packDir, '--dry-run', '--json'], temp)) as Array<{ files: Array<{ path: string }> }>
  const paths = listing[0].files.map(file => file.path)
  const leaked = paths.filter(path => /^(src|tests|scripts)\//.test(path))
  if (leaked.length > 0) throw new Error(`the tarball lists ${leaked.join(', ')}`)
  // The marker is on disk in every build, so its absence from the listing is the files list at work.
  if (!existsSync(join(packDir, BUILD_MARKER))) throw new Error(`${packDir} has no ${BUILD_MARKER}; is it a build-package.ts build?`)
  if (paths.includes(BUILD_MARKER)) throw new Error(`the tarball lists the build marker ${BUILD_MARKER}`)
  return `${paths.length} files, none under src/, tests/ or scripts/, no ${BUILD_MARKER}`
}

async function main(): Promise<number> {
  const temp = realpathSync(mkdtempSync(join(tmpdir(), 'omml-smoke-')))
  try {
    let packDir = process.argv[2] ? resolve(process.argv[2]) : undefined
    if (!packDir) {
      packDir = join(temp, 'pack')
      const built = await buildPackage(packDir)
      console.log(`built ${packDir}: ${built.files.length} files, ${built.bytes} bytes`)
    }
    if (!existsSync(join(packDir, 'package.json'))) throw new Error(`${packDir} has no package.json`)

    const packs = join(temp, 'packs')
    mkdirSync(packs)
    const packed = JSON.parse(must('npm', ['pack', packDir, '--pack-destination', packs, '--json'], temp)) as Array<{ unpackedSize: number }>
    // The only file in a fresh directory, so npm versions that name scoped tarballs differently in --json don't matter.
    const tarballs = readdirSync(packs).filter(name => name.endsWith('.tgz'))
    if (tarballs.length !== 1) throw new Error(`npm pack wrote ${tarballs.length} tarballs: ${tarballs.join(', ')}`)
    const tarballFile = join(packs, tarballs[0])
    console.log(`tarball ${tarballFile.slice(packs.length + 1)}: ${statSync(tarballFile).size} bytes (unpacked ${packed[0].unpackedSize} bytes)`)

    const consumer = join(temp, 'consumer')
    mkdirSync(consumer)
    writeFileSync(join(consumer, 'package.json'), `${JSON.stringify({ type: 'module', private: true }, null, 2)}\n`)
    // A private, empty cache: the install must succeed with no registry and no previously cached packages.
    must('npm', ['install', tarballFile, '--offline', '--no-audit', '--no-fund', '--cache', join(temp, 'npm-cache')], consumer)

    const checks: Array<[string, () => string | Promise<string>]> = [
      ['node', () => {
        writeFileSync(join(consumer, 'check.mjs'), NODE_CHECK)
        const node = run('node', ['check.mjs'], consumer)
        if (node.status !== 0) throw new Error(node.out.trim())
        return node.out.trim()
      }],
      ['types', () => checkTypes(consumer)],
      ['vite', () => checkVite(consumer)],
      ['files', () => checkFiles(packDir, temp)],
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
  process.exitCode = await main()
} catch (error) {
  console.log(`FAIL setup: ${error instanceof Error ? error.message : String(error)}`)
  process.exitCode = 1
}
