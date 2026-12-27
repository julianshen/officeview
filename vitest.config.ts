import { availableParallelism } from 'node:os'
import { configDefaults, defineConfig } from 'vitest/config'
import react from '@vitejs/plugin-react'
import { ovCss } from './scripts/ov-css-config'

export default defineConfig({
  // vitest has its own config: the same CSS pipeline, spread explicitly.
  css: ovCss.css,
  plugins: [react(), ...ovCss.plugins],
  test: {
    environment: 'jsdom',
    globals: true,
    include: ['tests/**/*.test.{ts,tsx}', 'packages/assistant/tests/**/*.test.tsx'],
    // Playwright browser specs live under tests/browser and run via
    // `bun run test:browser` — never through vitest.
    // Stage-0 streaming feasibility tests run via `bun run s0:test` /
    // `s0:test:napi` (node environment, backend-pinned configs).
    exclude: [...configDefaults.exclude, 'tests/browser/**', 'tests/stream-s0/**', 'server/**'],
    // Every jsdom test gets the compiled stylesheet (tokens, sentinel).
    setupFiles: ['tests/setup/styles.ts'],
    // vitest blanks CSS it is not told to process; run the real pipeline
    // for the officeview stylesheet.
    css: { include: [/src\/styles\/officeview\.css/] },
    // The cache key covers a module's own text, but the compiled stylesheet also depends on the class names in
    // every scanned source file, so a cached copy goes stale when only those change.
    fsModuleCache: false,
    // Bound CPU-heavy canvas/jsdom workers while preserving test assertions.
    maxWorkers: Math.min(2, availableParallelism()),
  },
})
