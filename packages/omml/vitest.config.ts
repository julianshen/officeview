import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { configDefaults, defineConfig } from 'vitest/config'

export default defineConfig({
  root: dirname(fileURLToPath(import.meta.url)),
  test: {
    environment: 'node',
    include: ['tests/**/*.test.ts'],
    // PNG goldens are recorded on the developer Mac and run locally only (bun run test:omml:golden), like the repo's
    // other golden suites; the default run, and so CI, leaves them out.
    exclude: process.env.OMML_GOLDEN ? [...configDefaults.exclude] : [...configDefaults.exclude, 'tests/golden*.test.ts'],
  },
})
