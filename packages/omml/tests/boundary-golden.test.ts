/** The PNG golden suite is local only: the package's default test run (and so CI) must not collect it. */
import { describe, expect, it } from 'vitest'
import config from '../vitest.config'

describe('golden suite exclusion', () => {
  it('the default config excludes tests/golden*.test.ts when OMML_GOLDEN is unset', () => {
    if (process.env.OMML_GOLDEN) return
    expect(config.test?.exclude).toContain('tests/golden*.test.ts')
  })
})
