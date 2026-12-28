import { existsSync, readdirSync, readFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { describe, expect, test } from 'vitest'
import { SECONDS, viewerSpecs } from '../scripts/browser-test-shard'
import { balance } from '../scripts/server-test-shard'

const root = resolve(__dirname, '..'), folder = join(root, 'tests/browser'), files = viewerSpecs(folder)
const job = readFileSync(join(root, '.github/workflows/ci.yml'), 'utf8').split(/^ {2}viewer-browser:$/m)[1]!.split(/^ {2}[\w-]+:$/m)[0]!
const shards = job.match(/shard: \[([\d, ]+)\]/)![1]!.split(',').map(Number)

describe('the CI split of the viewer browser suite', () => {
  test('every spec runs on exactly one runner, except those of the slideshow and stream projects', () => {
    for (const count of [1, 2, shards.length]) expect(balance(files, count, SECONDS).flat().sort()).toEqual(files)
    const left = readdirSync(folder, { recursive: true, encoding: 'utf8' }).filter((file) => /\.(spec|test)\.[cm]?[jt]sx?$/.test(file) && !files.includes(file))
    expect(left.filter((file) => !/^(slideshow|stream)-[^/]*\.spec\.ts$/.test(file))).toEqual([])
    expect(files.length).toBeGreaterThan(30)
  })

  test('the workflow runs every shard of the count it asks for', () => {
    expect(shards).toEqual(shards.map((_, i) => i + 1))
    expect(job).not.toMatch(/^\s*(exclude|include):/m)
    expect(job).toContain(`run: bun scripts/browser-test-shard.ts \${{ matrix.shard }} ${shards.length} `)
    expect(job).toContain(`(shard \${{ matrix.shard }}/${shards.length})`)
  })

  test('each timed spec exists, and no runner gets much more than its share', () => {
    expect(Object.keys(SECONDS).filter((file) => !existsSync(join(folder, file)))).toEqual([])
    const totals = balance(files, shards.length, SECONDS).map((group) => group.reduce((n, file) => n + (SECONDS[file] ?? 0), 0))
    expect(Math.max(...totals)).toBeLessThan(1.25 * totals.reduce((a, b) => a + b) / shards.length)
  })
})
