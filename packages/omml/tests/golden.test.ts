/**
 * PNG goldens for every layout case. Local only: pixel-exact PNGs recorded on the developer Mac; CI excludes this
 * suite (vitest.config.ts) as it does the repo's other golden suites.
 *   bun run test:omml:golden                 compare
 *   OMML_GOLDEN=record bunx vitest run --config packages/omml/vitest.config.ts tests/golden.test.ts   record
 */
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { LAYOUT_CASES } from './fixtures/layout-cases'
import { diffImage, diffRatio, GOLDEN, renderCase } from './helpers/png'

const dir = fileURLToPath(new URL('./goldens/', import.meta.url))
const record = process.env.OMML_GOLDEN === 'record'

describe('PNG goldens', () => {
  it.each(LAYOUT_CASES.map(c => [c.name, c] as const))('%s matches its golden', async (name, c) => {
    const png = renderCase(c)
    const path = join(dir, `${name}.png`)
    if (record) {
      mkdirSync(dir, { recursive: true })
      writeFileSync(path, png)
      return
    }
    expect(existsSync(path), `no golden for ${name}; record with OMML_GOLDEN=record`).toBe(true)
    const ratio = await diffRatio(png, readFileSync(path))
    if (ratio > GOLDEN.maxRatio) {
      const out = join(tmpdir(), 'omml-golden-diff')
      mkdirSync(out, { recursive: true })
      writeFileSync(join(out, `${name}.actual.png`), png)
      writeFileSync(join(out, `${name}.diff.png`), await diffImage(png, readFileSync(path)))
      console.error(`${name}: ${(ratio * 100).toFixed(3)}% of pixels changed; actual and diff images in ${out}`)
    }
    expect(ratio).toBeLessThanOrEqual(GOLDEN.maxRatio)
  })
})
