import { existsSync, readFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { describe, expect, test } from 'vitest'
import { balance, SECONDS, serverTestFiles } from '../scripts/server-test-shard'

const root = resolve(__dirname, '..'), files = serverTestFiles(join(root, 'server'))

describe('the CI split of the server tests', () => {
  test('every file runs on exactly one runner', () => {
    expect(files.length).toBeGreaterThan(100)
    for (const count of [1, 2, 3, 5]) expect(balance(files, count).flat().sort()).toEqual(files)
  })

  test('the workflow runs every shard of the count it asks for', () => {
    const job = readFileSync(join(root, '.github/workflows/ci.yml'), 'utf8').split(/^ {2}server:$/m)[1]!.split(/^ {2}\w+:$/m)[0]!
    const shards = job.match(/shard: \[([\d, ]+)\]/)![1]!.split(',').map(Number)
    expect(shards).toEqual(shards.map((_, i) => i + 1))
    expect(job).toContain(`server-test-shard.ts \${{ matrix.shard }} ${shards.length})`)
    expect(job).toContain(`(shard \${{ matrix.shard }}/${shards.length})`)
  })

  test('each timed file exists, and no runner gets much more than its share', () => {
    expect(Object.keys(SECONDS).filter((file) => !existsSync(join(root, 'server', file)))).toEqual([])
    const totals = balance(files, 3).map((group) => group.reduce((n, file) => n + (SECONDS[file] ?? 0), 0))
    expect(Math.max(...totals)).toBeLessThan(1.25 * totals.reduce((a, b) => a + b) / 3)
  })
})
