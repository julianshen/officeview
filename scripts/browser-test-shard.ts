/**
 * Runs one CI runner's share of the viewer browser suite: `bun scripts/browser-test-shard.ts <shard> <count>`.
 * Playwright's `--shard` splits by the number of tests, which puts about two thirds of the time on one of two runners.
 */
import { spawnSync } from 'node:child_process'
import { readdirSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { balance } from './server-test-shard'

/** Seconds of the files that take 5 s or more (CI run 52332348559, 2026-12-28; i18n-sheets: 52352738998). Only the balance depends on them. */
export const SECONDS: Readonly<Record<string, number>> = {
  'xlsx-cf.spec.ts': 459,
  'interactive-viewer.spec.ts': 98,
  'paged-toolbar.spec.ts': 73,
  'i18n-sheets.spec.ts': 73,
  'ui-restyle-pivots.spec.ts': 50,
  'xlsx-pivots.spec.ts': 47,
  'interactive-viewer-capability.spec.ts': 45,
  'interactive-viewer-visual.spec.ts': 38,
  'viewer-layout-shift.spec.ts': 37,
  'ui-restyle-filter.spec.ts': 34,
  // The two touch selection specs: measured on a development container (2027-01-01), not in CI.
  'paged-touch-selection.spec.ts': 33,
  'i18n-pages.spec.ts': 32,
  'ui-restyle-paged.spec.ts': 24,
  'interactive-viewer-touch-selection.spec.ts': 22,
  'interactive-viewer-dpr.spec.ts': 21,
  'ui-restyle-toolbar.spec.ts': 20,
  'interactive-viewer-a11y.spec.ts': 20,
  'ui-host-isolation.spec.ts': 19,
  'paged-spine-inspector.spec.ts': 18,
  'ui-chrome-geometry.spec.ts': 14,
  'ui-control-polish.spec.ts': 13,
  'appearance-matrix.spec.ts': 13,
  'appearance-switcher.spec.ts': 9,
  'interactive-viewer-mobile.spec.ts': 8,
  'interactive-viewer-resize.spec.ts': 7,
  'ui-sheet-tabs.spec.ts': 6,
  'ui-motion.spec.ts': 6,
  'paged-charts.spec.ts': 6,
  'viewer-perf.spec.ts': 5,
  'ui-icon-fill.spec.ts': 5,
}

/** The `chromium` project's specs in `folder`: every spec but the `slideshow` and `stream` projects' own. */
export function viewerSpecs(folder: string): string[] {
  return readdirSync(folder).filter((file) => file.endsWith('.spec.ts') && !/^(slideshow|stream)-/.test(file)).sort()
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const [shard, count] = process.argv.slice(2).map(Number)
  if (!Number.isInteger(shard) || !Number.isInteger(count) || !(shard! >= 1 && shard! <= count!)) throw new Error('usage: browser-test-shard.ts <shard> <count> [playwright options], 1 <= shard <= count')
  const root = fileURLToPath(new URL('..', import.meta.url))
  const files = balance(viewerSpecs(`${root}tests/browser`), count!, SECONDS)[shard! - 1]!
  if (!files.length) throw new Error(`shard ${shard}/${count} has no spec files`)
  console.log(`viewer browser specs ${shard}/${count}: ${files.length} files`)
  const args = ['playwright', 'test', '--config', 'playwright.viewer.config.ts', '--project=chromium', '--forbid-only', ...process.argv.slice(4), ...files.map((file) => `tests/browser/${file}`)]
  process.exit(spawnSync('bunx', args, { cwd: root, stdio: 'inherit' }).status ?? 1)
}
