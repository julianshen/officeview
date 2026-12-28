import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { describe, expect, test } from 'vitest'
import { balance, SECONDS, serverTestFiles } from '../scripts/server-test-shard'

const root = resolve(__dirname, '..'), files = serverTestFiles(join(root, 'server'))

describe('the CI split of the server tests', () => {
  test('every file runs on exactly one runner', () => {
    expect(files.length).toBeGreaterThan(100)
    for (const count of [1, 2, 3, 5]) expect(balance(files, count).flat().sort()).toEqual(files)
  })

  test('a test file anywhere in the folder is found, except in node_modules', () => {
    const dir = mkdtempSync(join(tmpdir(), 'ov-shard-'))
    try {
      for (const file of ['test/a.test.ts', 'test/deep/b.spec.tsx', 'src/c.test.ts', 'src/D.Test.ts', 'src/plain.ts', 'node_modules/x/e.test.ts']) {
        mkdirSync(join(dir, file, '..'), { recursive: true })
        writeFileSync(join(dir, file), '')
      }
      expect(serverTestFiles(dir)).toEqual(['src/D.Test.ts', 'src/c.test.ts', 'test/a.test.ts', 'test/deep/b.spec.tsx'])
    } finally { rmSync(dir, { recursive: true, force: true }) }
  })

  test('the workflow runs every shard of the count it asks for', () => {
    const job = readFileSync(join(root, '.github/workflows/ci.yml'), 'utf8').split(/^ {2}server:$/m)[1]!.split(/^ {2}\w+:$/m)[0]!
    const shards = job.match(/shard: \[([\d, ]+)\]/)![1]!.split(',').map(Number)
    expect(shards).toEqual(shards.map((_, i) => i + 1))
    expect(job).toContain(`run: OV_MEDIA_REQUIRED=1 bun scripts/server-test-shard.ts \${{ matrix.shard }} ${shards.length}\n`)
    expect(job).toContain(`(shard \${{ matrix.shard }}/${shards.length})`)
  })

  test('each timed file exists, and no runner gets much more than its share', () => {
    expect(Object.keys(SECONDS).filter((file) => !existsSync(join(root, 'server', file)))).toEqual([])
    const totals = balance(files, 3).map((group) => group.reduce((n, file) => n + (SECONDS[file] ?? 0), 0))
    expect(Math.max(...totals)).toBeLessThan(1.25 * totals.reduce((a, b) => a + b) / 3)
  })
})
