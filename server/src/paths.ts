/**
 * Where the server's own files are.
 *
 * From a checkout they sit at their places in the repository, and the render worker is TypeScript started with the
 * canvas preload. In the built package (`scripts/build.ts`, which defines `OV_BUNDLED`) everything sits beside the
 * bundle: `render-worker.js`, `python-job-worker.js`, `fontpack/`, `fonts/`, `python/`. The bundle has the canvas backend wired in, so its
 * worker needs no preload.
 */
import { createRequire } from 'node:module'
import { join, resolve } from 'node:path'

declare const OV_BUNDLED: boolean | undefined
export const BUNDLED: boolean = typeof OV_BUNDLED !== 'undefined'

const here = import.meta.dir

export const WORKER_PATH = BUNDLED ? join(here, 'render-worker.js') : resolve(here, 'worker/entry.ts')
/** The thread one Python run is prepared in (`python/runs.ts`). */
export const PYTHON_JOB_WORKER = BUNDLED ? join(here, 'python-job-worker.js') : resolve(here, 'python/job-entry.ts')
export const WORKER_PRELOAD: string[] = BUNDLED ? [] : [resolve(here, '../../scripts/stream-s0/napi-preload.ts')]
export const FONT_PACK_DIR = BUNDLED ? join(here, 'fontpack') : resolve(here, '../../fontpack')
/** The math font beside the bundle; from a checkout the omml package says where its own copy is. */
export const BUNDLED_MATH_FONT = BUNDLED ? join(here, 'fonts', 'STIXTwoMath-Regular.otf') : undefined
export const PYTHON_RUNNER = BUNDLED ? join(here, 'python', 'ovpy', 'runner.py') : resolve(here, '../python/ovpy/runner.py')

/** The installed canvas backend's `package.json` (its version is part of the layout fingerprint). */
export const canvasPackageJson = (): string => createRequire(import.meta.url).resolve('@napi-rs/canvas/package.json')
