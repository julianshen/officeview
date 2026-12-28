/**
 * Runs one CI runner's share of the server tests: `bun scripts/server-test-shard.ts <shard> <count>`.
 * `bun test --shard` deals files out by name, which put 1383 of 1788 s on one of two runners; this puts each file,
 * slowest first, on the runner with the least time so far.
 */
import { spawnSync } from 'node:child_process'
import { readdirSync } from 'node:fs'
import { fileURLToPath } from 'node:url'

/** Seconds in CI of the files that take 15 s or more (run 52252234208, 2026-12-28). Only the balance depends on them. */
export const SECONDS: Readonly<Record<string, number>> = {
  'test/trace.test.ts': 286,
  'test/mark-geometry.test.ts': 102,
  'test/show-build.test.ts': 98,
  'test/parse-oracle.test.ts': 77,
  'test/media/media-wire.test.ts': 74,
  'test/show-wire.test.ts': 64,
  'test/stream-show-parity.test.ts': 62,
  'test/sheet-view-prep.test.ts': 58,
  'test/show-admission.test.ts': 58,
  'test/show-eligibility-media.test.ts': 55,
  'test/t5-wire-audit.test.ts': 55,
  'test/media/lifecycle.test.ts': 52,
  'test/saved-spills-equivalence.test.ts': 52,
  'test/media/wire-audit.test.ts': 43,
  'test/xml-from-ordered.test.ts': 38,
  'test/print-wire.test.ts': 29,
  'test/show-accounting.test.ts': 29,
  'test/trace-tiles.test.ts': 29,
  'test/server-parse-oracle.test.ts': 26,
  'test/sheet-tiles-wire.test.ts': 26,
  'test/show-session.test.ts': 26,
  'test/sheet-view-sort-memory.test.ts': 23,
  'test/sheet-view-ops.test.ts': 22,
  'test/show-build-media.test.ts': 19,
  'test/sheet-key-view.test.ts': 19,
  'test/sheet-sort-filter.test.ts': 16,
  'test/policy-xml-seed.test.ts': 16,
  'test/sheet-sort-corpus.test.ts': 16,
}
/** The mean of the other files. */
const OTHER_SECONDS = 2.5

/** Every file `bun test` finds in the `server` folder. */
export function serverTestFiles(server: string): string[] {
  return readdirSync(server, { recursive: true, encoding: 'utf8' })
    .filter((file) => /[._](test|spec)\.[cm]?[jt]sx?$/i.test(file) && !file.split('/').includes('node_modules'))
    .sort()
}

/** `files` in `count` groups of about equal time by the `timed` seconds; the same files always give the same groups. */
export function balance(files: readonly string[], count: number, timed: Readonly<Record<string, number>> = SECONDS): string[][] {
  const seconds = (file: string) => timed[file] ?? OTHER_SECONDS
  const groups = Array.from({ length: count }, () => ({ files: [] as string[], total: 0 }))
  for (const file of [...files].sort((a, b) => seconds(b) - seconds(a) || (a < b ? -1 : 1))) {
    const least = groups.reduce((a, b) => (b.total < a.total ? b : a))
    least.files.push(file)
    least.total += seconds(file)
  }
  return groups.map((group) => group.files.sort())
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const [shard, count] = process.argv.slice(2).map(Number)
  if (!Number.isInteger(shard) || !Number.isInteger(count) || !(shard! >= 1 && shard! <= count!)) throw new Error('usage: server-test-shard.ts <shard> <count>, 1 <= shard <= count')
  const server = fileURLToPath(new URL('../server', import.meta.url))
  const files = balance(serverTestFiles(server), count!)[shard! - 1]!
  if (!files.length) throw new Error(`shard ${shard}/${count} has no test files`)
  console.log(`server tests ${shard}/${count}: ${files.length} files`)
  process.exit(spawnSync('bun', ['test', ...files.map((file) => `./${file}`)], { cwd: server, stdio: 'inherit' }).status ?? 1)
}
