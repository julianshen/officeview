/**
 * Runs one CI runner's share of the viewer browser suite: `bun scripts/browser-test-shard.ts <shard> <count>`.
 * Playwright's `--shard` splits by the number of tests, which put about 590 of 890 s on one of two runners.
 */
import { spawnSync } from 'node:child_process'
import { readdirSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { balance } from './server-test-shard'

/** Seconds of the files that take 5 s or more (developer Mac, 2026-12-28). Only the balance depends on them. */
export const SECONDS: Readonly<Record<string, number>> = {
  'xlsx-cf.spec.ts': 376,
  'interactive-viewer.spec.ts': 63,
  'paged-toolbar.spec.ts': 45,
  'xlsx-pivots.spec.ts': 43,
  'ui-restyle-pivots.spec.ts': 40,
  'interactive-viewer-capability.spec.ts': 35,
  'i18n-pages.spec.ts': 34,
  'viewer-layout-shift.spec.ts': 30,
  'interactive-viewer-visual.spec.ts': 29,
  'ui-restyle-filter.spec.ts': 26,
  'paged-spine-inspector.spec.ts': 17,
  'ui-restyle-paged.spec.ts': 16,
  'interactive-viewer-a11y.spec.ts': 15,
  'ui-host-isolation.spec.ts': 15,
  'ui-restyle-toolbar.spec.ts': 14,
  'appearance-matrix.spec.ts': 13,
  'ui-chrome-geometry.spec.ts': 12,
  'appearance-switcher.spec.ts': 9,
  'ui-control-polish.spec.ts': 9,
  'interactive-viewer-dpr.spec.ts': 6,
  'interactive-viewer-resize.spec.ts': 6,
  'paged-charts.spec.ts': 5,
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
