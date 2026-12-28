/**
 * Playwright configuration for the interactive-viewer real-browser harness.
 *
 * The webServer is the vite harness server (vite.harness.config.ts), which
 * transforms and serves the dev-only harness page at
 * /src/debug/interactive-viewer.html and answers /__harness-id. The page is
 * excluded from the library build (tsconfig.build.json) — this config only
 * ever runs it in a real browser engine.
 *
 * Projects: chromium always; webkit only when its engine is actually
 * installed. WebKit here is Playwright emulation and results are labeled
 * `webkit-playwright` — never Safari or physical-device evidence (spec §12.2).
 *
 * `slideshow` (slideshow plan S1-2): Chromium with SwiftShader WebGL2, running
 * only tests/browser/slideshow-*.spec.ts. The viewer projects ignore those
 * specs, so their own test set is unchanged. CI runs `--project slideshow`.
 */
import { defineConfig, devices, type Project } from '@playwright/test'
import { existsSync, readdirSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

// The identity marker, not the page: vite answers 200 + index.html for any path,
// so only /__harness-id (JSON, checked again by the spec) proves which server this is.
// IV_HARNESS_PORT moves the server off 4173 when another checkout holds it
// (interactive-viewer.spec.ts reads the same variable for its identity check).
const PORT = Number(process.env.IV_HARNESS_PORT ?? 4173)
const HARNESS_ID_URL = `http://127.0.0.1:${PORT}/__harness-id`
function msPlaywrightDir(): string {
  const override = process.env.PLAYWRIGHT_BROWSERS_PATH
  if (override) return override
  return process.platform === 'darwin'
    ? join(process.env.HOME ?? tmpdir(), 'Library', 'Caches', 'ms-playwright')
    : join(process.env.HOME ?? tmpdir(), '.cache', 'ms-playwright')
}

function engineInstalled(prefix: string): boolean {
  try {
    return readdirSync(msPlaywrightDir()).some((entry) => entry.startsWith(prefix))
  } catch {
    return false
  }
}

// `--project slideshow` alone (the CI job) is Chromium-only by design, so the
// missing-WebKit notice would be noise there.
function slideshowOnly(): boolean {
  const selected: string[] = []
  const argv = process.argv
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === '--project' && argv[i + 1]) selected.push(argv[++i])
    else if (argv[i].startsWith('--project=')) selected.push(argv[i].slice('--project='.length))
  }
  const only = selected.length > 0 && selected.every((name) => name === 'slideshow')
  // Workers re-load this file with their own argv; the env carries the decision to them.
  if (only) process.env.OV_PW_SLIDESHOW_ONLY = '1'
  return only
}

const SLIDESHOW_SPECS = /(^|[\\/])slideshow-[^\\/]*\.spec\.ts$/
// Stage 1d stream specs need server/test/app.ts (the second webServer below).
const STREAM_SPECS = /(^|[\\/])stream-[^\\/]*\.spec\.ts$/
const STREAM_PORT = Number(process.env.OV_STREAM_PORT ?? 4181)
// Stage 4b: the `stream-4b` project (stream-sheet-4b.spec.ts) has its own stream harness, so its sessions never count
// toward the `stream` project's per-IP gate (§14: 30 new sessions/min; the `stream` project alone fills that minute).
// Its ports are OV_STREAM_4B_PORT .. +2 (default OV_STREAM_PORT + 10); workers read the same variable.
const STREAM_4B_SPECS = /(^|[\\/])stream-sheet-4b\.spec\.ts$/
const STREAM_4B_PORT = Number(process.env.OV_STREAM_4B_PORT ?? STREAM_PORT + 10)
process.env.OV_STREAM_4B_PORT = String(STREAM_4B_PORT)
// Stage 4c: the `stream-4c` project (stream-sheet-4c.spec.ts) has a third stream harness for the same reason, on
// OV_STREAM_4C_PORT .. +2 (default OV_STREAM_PORT + 20, clear of `stream-4b`'s +10 .. +12); workers read the same variable.
const STREAM_4C_SPECS = /(^|[\\/])stream-sheet-4c\.spec\.ts$/
const STREAM_4C_PORT = Number(process.env.OV_STREAM_4C_PORT ?? STREAM_PORT + 20)
process.env.OV_STREAM_4C_PORT = String(STREAM_4C_PORT)
const projects: Project[] = [
  { name: 'chromium', testIgnore: [SLIDESHOW_SPECS, STREAM_SPECS], use: { ...devices['Desktop Chrome'] } },
]
if (engineInstalled('webkit-')) {
  projects.push({ name: 'webkit', testIgnore: [SLIDESHOW_SPECS, STREAM_SPECS], use: { ...devices['Desktop Safari'] } })
} else if (process.env.OV_PW_SLIDESHOW_ONLY !== '1' && !slideshowOnly()) {
  console.warn('[playwright.viewer.config] WebKit is not installed (bunx playwright install webkit): running chromium only')
}
projects.push({
  name: 'slideshow',
  testMatch: SLIDESHOW_SPECS,
  use: {
    ...devices['Desktop Chrome'],
    launchOptions: { args: ['--use-gl=angle', '--use-angle=swiftshader', '--enable-unsafe-swiftshader'] },
  },
})

projects.push({ name: 'stream', testMatch: STREAM_SPECS, testIgnore: [STREAM_4B_SPECS, STREAM_4C_SPECS], use: { ...devices['Desktop Chrome'] } })
projects.push({ name: 'stream-4b', testMatch: STREAM_4B_SPECS, use: { ...devices['Desktop Chrome'] } })
projects.push({ name: 'stream-4c', testMatch: STREAM_4C_SPECS, use: { ...devices['Desktop Chrome'] } })

export default defineConfig({
  testDir: 'tests/browser',
  timeout: 120_000,
  expect: { timeout: 15_000 },
  fullyParallel: false,
  workers: 1,
  retries: 0,
  reporter: [['list']],
  use: {
    baseURL: `http://127.0.0.1:${PORT}`,
    trace: 'retain-on-failure',
  },
  projects,
  webServer: [{
    command: `bunx vite --config vite.harness.config.ts --port ${PORT} --strictPort --host 127.0.0.1`,
    url: HARNESS_ID_URL,
    // A reused server is accepted only if the spec's identity check passes
    // (same commit and checkout); a stale or foreign server fails that check.
    reuseExistingServer: !process.env.CI,
    timeout: 60_000,
  }, {
    // The stream harness (server/test/app.ts): only the stream project's specs talk to it.
    command: `bun --preload ./scripts/stream-s0/napi-preload.ts server/test/app.ts`,
    url: `http://127.0.0.1:${STREAM_PORT + 1}/__stream-harness`,
    env: { OV_STREAM_PORT: String(STREAM_PORT), IV_HARNESS_PORT: String(PORT) },
    reuseExistingServer: false,
    timeout: 60_000,
  }, {
    // The `stream-4b` project's own stream harness: the same server/test/app.ts on OV_STREAM_4B_PORT.
    command: `bun --preload ./scripts/stream-s0/napi-preload.ts server/test/app.ts`,
    url: `http://127.0.0.1:${STREAM_4B_PORT + 1}/__stream-harness`,
    env: { OV_STREAM_PORT: String(STREAM_4B_PORT), IV_HARNESS_PORT: String(PORT) },
    reuseExistingServer: false,
    timeout: 60_000,
  }, {
    // The `stream-4c` project's own stream harness: the same server/test/app.ts on OV_STREAM_4C_PORT.
    command: `bun --preload ./scripts/stream-s0/napi-preload.ts server/test/app.ts`,
    url: `http://127.0.0.1:${STREAM_4C_PORT + 1}/__stream-harness`,
    env: { OV_STREAM_PORT: String(STREAM_4C_PORT), IV_HARNESS_PORT: String(PORT) },
    reuseExistingServer: false,
    timeout: 60_000,
  }],
})
