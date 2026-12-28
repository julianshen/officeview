/**
 * Eager-bundle budget gate.
 *
 *   bun run build && bun scripts/eager-budget.ts
 *
 * Prints the gzip size, as Bun compresses it (Node gives about 350 B less), of dist/index.js (the eager entry every host
 * downloads) and exits 1 above the ceiling. Always rebuild first: the
 * checked-in dist/ can be stale.
 */
import { readFileSync } from 'node:fs'
import { gzipSync } from 'node:zlib'
import { join } from 'node:path'

/**
 * 42,300 B, the ceiling from before the interface languages: taking the ZIP sniffer out of the main file (about 905 B)
 * paid for them. The ceiling was once 38,720 B and the entry had grown past it before Precision Paper (39,934 B, then
 * about 400 B more for the macro source panel's wiring). Precision Paper adds about 1,450 B of eager code that
 * cannot load lazily, because it decides the first paint: the appearance store and its contrast guard
 * (theme.ts, read before the chrome chunk arrives so the placeholder and the chrome agree), and the spine's
 * layout decision (paged/metrics.ts, OfficeDoc). Everything drawn (spine, inspector, Appearance menu,
 * tooltips, slider) stays in the lazy chrome chunk.
 * The entry stood at 42,024 B once the appearance store kept an unsaved choice in memory; the docked spine's
 * room on the wrapper (issue #238) adds about 30 B.
 * The interface languages add about 420 B that decide the first paint: the text context, the loader with its
 * 3-second limit, the held places, and the error and notice wording's hand-over in <OfficeFile>. The languages load on
 * demand. The lookup, the formatter and the main file's English (src/i18n/say.ts, fmt.ts, en/core.ts) are not in this
 * number, because src/render/paint.ts imports them and so they ship in the file shared with the worker; without that
 * import they would count here, about 430 B more.
 */
export const EAGER_BUDGET = 42300

const bytes = gzipSync(readFileSync(join(import.meta.dir, '..', 'dist', 'index.js'))).length
console.log(bytes)
if (bytes > EAGER_BUDGET) {
  console.error(`eager budget exceeded: ${bytes} B > ${EAGER_BUDGET} B`)
  process.exit(1)
}
