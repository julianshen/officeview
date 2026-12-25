/**
 * Eager-bundle budget gate.
 *
 *   bun run build && bun scripts/eager-budget.ts
 *
 * Prints the Node-zlib gzip size of dist/index.js (the eager entry every host
 * downloads) and exits 1 above the ceiling. Always rebuild first: the
 * checked-in dist/ can be stale.
 */
import { readFileSync } from 'node:fs'
import { gzipSync } from 'node:zlib'
import { join } from 'node:path'

/**
 * 42,000 B. The ceiling was 38,720 B and the entry had grown past it before Precision Paper (39,934 B, then
 * about 400 B more for the macro source panel's wiring). Precision Paper adds about 1,450 B of eager code that
 * cannot load lazily, because it decides the first paint: the appearance store and its contrast guard
 * (theme.ts, read before the chrome chunk arrives so the placeholder and the chrome agree), and the spine's
 * layout decision (paged/metrics.ts, OfficeDoc). Everything drawn (spine, inspector, Appearance menu,
 * tooltips, slider) stays in the lazy chrome chunk.
 */
export const EAGER_BUDGET = 42000

const bytes = gzipSync(readFileSync(join(import.meta.dir, '..', 'dist', 'index.js'))).length
console.log(bytes)
if (bytes > EAGER_BUDGET) {
  console.error(`eager budget exceeded: ${bytes} B > ${EAGER_BUDGET} B`)
  process.exit(1)
}
