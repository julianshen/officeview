// Read only the pinned public fixtures. No Office, sandbox, or network access.
// The files are numbered inert .bin copies, never selected by extension.
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { closeSync, constants, fstatSync, openSync, readFileSync, readSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { runnerImport } from 'vite'

const args = process.argv.slice(2)
const mode = args.shift()
if (!['--baseline', '--view-padding'].includes(mode) || args.length !== 1)
  throw Error('Usage: node scripts/test-vba-public.mjs (--baseline|--view-padding) <fixture-directory>')
const padding = mode === '--view-padding'

const pins = JSON.parse(readFileSync('validation/vba-native/2026-12-31/poi.json', 'utf8'))
const options = { configFile: false, envFile: false }
const { module: { scanVba } } = await runnerImport('./scripts/vba-scan.ts', options)
const { module: { readProject } } = await runnerImport('./src/core/vba/source.ts', options)
const digest = value => createHash('sha256').update(value).digest('hex')

function readPinned(i, { size, sha256 }) {
  const file = join(args[0], String(i).padStart(2, '0') + '.bin')
  const fd = openSync(file, constants.O_RDONLY | constants.O_NONBLOCK | constants.O_NOFOLLOW)
  try {
    const info = fstatSync(fd)
    assert.ok(info.isFile() && info.size === size && size <= 1024 * 1024, 'Invalid size or type at ' + i)
    const bytes = Buffer.alloc(size)
    let n = 0
    while (n < size) {
      const read = readSync(fd, bytes, n, size - n, null)
      assert.ok(read, 'Short read at ' + i)
      n += read
    }
    assert.equal(digest(bytes), sha256, 'Fixture changed at ' + i)
    return bytes
  } finally {
    closeSync(fd)
  }
}

assert.equal(pins.cases.length, 22)
assert.equal(new Set(pins.cases.map(row => row.sha256)).size, 22)
const totals = { packages: 0, vba: 0, readable: 0, modules: 0, strict: 0, bound: 0 }
for (const [index, expected] of pins.cases.entries()) {
  const bytes = readPinned(index, expected)
  const result = await scanVba(bytes)
  const status = padding && expected.viewStatus ? expected.viewStatus : expected.status
  assert.equal(result.status, status, expected.path)
  if (status === 'scan-error') {
    // This .docm actually starts with the binary compound-file signature.
    assert.equal(bytes.subarray(0, 8).toString('hex'), 'd0cf11e0a1b11ae1')
    continue
  }
  totals.packages++
  assert.equal(result.xlm, expected.xlm ?? 0)
  assert.equal(result.candidates, expected.candidates)
  assert.equal(result.refusal?.feature, expected.feature)
  if (status === 'analyzed') {
    assert.equal(result.entries.length, 1)
    assert.equal(result.entries[0].status, 'bound')
    totals.bound++
  } else assert.ok(!result.entries?.length)
  if (status === 'no-vba') {
    assert.equal(result.projects, 0)
    continue
  }
  assert.equal(result.projects, 1)
  totals.vba++
  // Recheck both modes directly, including Word and PowerPoint, where the
  // scanner deliberately never attempts Excel discovery.
  const zip = await JSZip.loadAsync(bytes)
  const parts = zip.file(/^(word|ppt|xl)\/vbaProject\.bin$/)
  assert.equal(parts.length, 1)
  const data = await parts[0].async('uint8array')
  for (const strict of [false, true]) {
    if (expected.viewStatus && (!padding || strict)) {
      assert.throws(() => readProject(data, strict), { code: 'invalid' })
      continue
    }
    const project = readProject(data, strict)
    if (status === 'protected-or-unknown') {
      assert.deepEqual(project, { protected: true })
      continue
    }
    assert.equal(project.protected, false)
    assert.equal(project.modules.length, expected.modules)
    assert.equal(digest(JSON.stringify(project.modules)), expected.sourceDigest, expected.path)
    if (strict) totals.strict++
    else {
      assert.equal(result.modules.length, expected.modules)
      totals.readable++
      totals.modules += project.modules.length
    }
  }
}
console.log(JSON.stringify({ revision: pins.revision, padding, ...totals }))
