# Large-open speed, Part A: validation

Spec: `docs/superpowers/specs/2026-11-28-large-open-speed-design.md`, Part A. Task 3 adds the measurements; Task 1 wrote
the section below.

## A1b: open-time refusals

Question: a tiles XLSX open today runs `detectAndParse(projected.pkg)` (the engine-values parse) and then
`parseXlsx(projected.pkg, { valuePolicy: 'cached' })` (`savedParse`, F1). Part A drops the first. Which refusals does
the engine parse raise that the cached parse does not, so that dropping it could turn a refused open into an opened one?

Method: read `parseXlsx` and `detectAndParse`, list each throw site the engine path owns, and either find the input that
fires it or show it cannot. The cases are in `server/test/sheet-open-cached-equivalence.test.ts` (describe
`A1b: open-time refusals stay at open (tiles mode)`). Every case opens through
`new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })`, under both policies, and pins the open's result
as of this commit (base `0487d0d6` plus the spec and plan commits), so the same cases run unchanged against the swap.

What the cached parse already guarantees: the tiles open runs it today on the same package, so any throw that is
specific to the cached branch is already an open refusal. Only throws that the engine path alone owns can be lost.

What differs between the two parses of `parseXlsx` (src/xlsx/parse.ts, `valuePolicy`):

| Branch | Engine | Cached |
| --- | --- | --- |
| formulas | `evaluateWorkbookFormulas(doc, ...)` | `markSavedValuesOnly(doc)` |
| chart fill `available` callback | every cell counts | an uncached formula cell does not |
| `resolveWorkbookSparklines(..., { cached })` | `false` | `true` |

`fillWorkbookCharts` runs inside a `try/catch` in both. `settleChartFallbacks` and the rest of `parseXlsx` are shared
code. `resolveWorkbookSparklines` has no `throw` site (`src/xlsx/sparklines`).

| # | Throw site (engine-only) | Can it fire on admitted input? | Kept or proved |
| --- | --- | --- | --- |
| 1 | `evaluateWorkbookFormulas` (src/xlsx/formula/workbook.ts): an unexpected exception from a formula function or the scheduler. `evaluateWorkbookFormulasInternal` rethrows anything that is not one of its own control-flow signals (`SpillSuspension`, `UnavailableIterationSeed`, `PendingDependency`) | No input was found. The battery tried nested parentheses 100000 deep, a self reference, unbounded LAMBDA recursion, a 1048576 x 16384 SEQUENCE, a full-sheet SUM, a 1500 x 1500 MMULT, a one-gigabyte REPT and a 50000-link dependency chain: every one opens, under both policies (parse errors and limits become error values or `#NAME?`). The load-time caps `maxArrayCells`, `maxArraySide` and `maxMaterializedCells` are not passed by `detectAndParse`. Not provable in general: a future evaluator defect is exactly this row | proved (as far as a battery can): `formulas that stress the evaluator open (no engine-only throw is reachable)`, seven cases and the chain. After Task 2 the cached parse never evaluates, so these keep opening |
| 2 | `fillWorkbookCharts` (chart fill, engine `available` rule) | No: wrapped in `try { ... } catch { /* charts keep their placeholder state */ }` in both policies | kept: the same `try/catch` |
| 3 | `settleChartFallbacks` | Shared code and no value-dependent throw site | kept: same call in both |
| 4 | `resolveWorkbookSparklines` | No `throw` site in `src/xlsx/sparklines` | kept: same call, a different flag |
| 5 | `detectAndParse`, content-type byte cap (`boundedText(CT_NAME, 4 MiB)`, `ImportRefusal 'resource-limit'`) | No: `admit` reads the same part under a 1 MiB cap first and refuses `unsupported-format` | kept: `admit` (proved: `over the 1 MiB admission cap`) |
| 6 | `detectAndParse`, `parseXml(ctSource)` of the content types | No: `admit` parses them with `readTree` first. Malformed, DOCTYPE and trailing-content inputs are refused there | kept: `admit` (proved: `malformed (unclosed root)`, `a DOCTYPE with an entity`, `trailing content after the root`) |
| 7 | `detectAndParse`, the format dispatch by content-type text. It looks at the whole content-types part, not at the workbook's own entry | Yes. An admitted XLSX can carry another Override that names `wordprocessingml.document.main`; `detectAndParse` then calls `parseDocx` and never the xlsx parser (Review Focus 3) | proved: `no word/document.xml` (today: `Error`, "word/document.xml missing — not a valid docx?") and `with a word/document.xml` (today: `TypeError`, "undefined is not an object (evaluating 'xlsx.sheets.map')", an accident of the cast in `open`). Both must still be refused at open after Task 2; the second needs a decision, see below |
| 8 | `detectAndParse`, a presentation Override beside the workbook's | It is ignored: the xlsx check precedes the pptx check | proved: `a presentation main part named beside the workbook's is ignored` (opens) |
| 9 | `detectAndParse` fallthrough: `Unrecognized office file`, the OpenDocument refusals | No: `admit` requires `xl/workbook.xml` and its Override for an XLSX | kept: `admit` |

Reading of row 7 for Task 2. The swap `detectAndParse(projected.pkg, (p) => parseXlsx(p, { valuePolicy: 'cached' }))`
keeps the dispatch, so both rejections hold if `open` still goes through `detectAndParse`. The second case's message
comes from `xlsx.sheets.map` in `open` and is the only pinned message that is not a deliberate refusal; if Task 2
changes where that read happens, the test fails and the new refusal must be chosen, not discovered.

### A1: names and specs of the two parses

`sheet-open-cached-equivalence.test.ts`, `A1`: 33 corpus XLSX and 53 sheet fixtures (every zero-argument builder in
`sheet-fixtures.ts` except `oneMillionSort`, plus the parameterised builders at their tests' arguments), under
`visible-only` and `full`. 167 (file, policy) pairs are compared over 209 sheets: sheet names and
`sheets.map(staticSheetSpec)` are equal in every one. No file is refused by one parse and not the other. Not compared,
because admission or projection refuses them before either parse runs (the host refuses them `unsupported-format`
in both modes): `corpus/poi-59021.xlsx` and `corpus/poi-59746_NoRowNums.xlsx` (not admitted), and
`corpus/lo-calc-PivotTableFormatsSubTotals.xlsx` under `visible-only` (projection: unowned hidden definedName).

## A measurement: the tiles open without the engine parse

Question: how much does Part A (head `1e19c886`) take off a tiles open of the million-row fixture, against the base
`0487d0d6`? Spec, "Measurement".

### Setup

- Fixture: `oneMillionSort()`, 7,970,544 bytes, generated once and used for every run (the same file as Stage 4c).
- macOS: darwin-arm64, Bun 1.4.5, 14 cores.
- Container: OrbStack, ubuntu 24.04, aarch64, 14 vCPU, Bun 1.4.5, node-canvas libraries, run with `--privileged --init` as
  a non-root user, `bun install --frozen-lockfile` in a copy of the head and of the base (4c's recipe). It is arm64; CI is
  x86_64 `ubuntu-latest`.
- Base: a detached worktree at `0487d0d6`. Head: this branch. Each of 3 runs is a fresh process; runs were interleaved
  base, head, base, head, one at a time. Medians are reported (the three values are in the raw lines below).
- Three modes, all `sheetMode: 'tiles'`:
  - `phases`: the steps of `DocumentHost.open` by hand (`admit`, `OfficePackage.load`, `projectPackage`, the parses). At
    the base this is the engine parse (`detectAndParse`) then the cached parse. At the head the open runs one parse, so
    `phases` runs the cached parse alone.
  - `host`: a whole `new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })` in-process. At the head the
    script asserts `host.engineParses === 0` afterwards (it passed in all 12 runs); at the base the field does not exist.
    After the timing it runs `Bun.gc(true)` twice and reads `process.memoryUsage().heapUsed`.
  - `pool`: a whole `Pool.open` (one worker), timed only; no `engineParses` assertion there (the worker's host is out of
    process).
- The load on the Mac was not zero: another session's `tsc --noEmit` and a busy Preview.app were running. Timings
  there are noisier than the container's.

### macOS, median of 3, ms

| | admit | load | project | engine parse | cached parse | total |
| --- | --- | --- | --- | --- | --- | --- |
| base, visible-only | 2 | 4 | 11077 | 8179 | 2313 | 21307 |
| head, visible-only | 2 | 5 | 11025 | gone | 7938 | 18976 |
| base, full | 2 | 5 | 0 | 5071 | 1241 | 6319 |
| head, full | 3 | 5 | 0 | gone | 5026 | 5033 |

| whole open | base | head | change |
| --- | --- | --- | --- |
| `DocumentHost.open`, visible-only | 21988 | 19118 | -2870 |
| `DocumentHost.open`, full | 7037 | 5483 | -1554 |
| `Pool.open`, visible-only | 19293 | 17170 | -2123 |
| `Pool.open`, full | 7209 | 5981 | -1228 |

### Container (ubuntu 24.04 arm64, Bun 1.4.5), median of 3, ms

| | admit | load | project | engine parse | cached parse | total |
| --- | --- | --- | --- | --- | --- | --- |
| base, visible-only | 3 | 5 | 13662 | 9259 | 2277 | 25925 |
| head, visible-only | 3 | 5 | 13007 | gone | 7615 | 20287 |
| base, full | 3 | 5 | 0 | 6083 | 1485 | 7575 |
| head, full | 3 | 4 | 0 | gone | 5886 | 5894 |

| whole open | base | head | change |
| --- | --- | --- | --- |
| `DocumentHost.open`, visible-only | 23661 | 20866 | -2795 |
| `DocumentHost.open`, full | 8143 | 6446 | -1697 |
| `Pool.open`, visible-only | 23220 | 24297 | +1077 |
| `Pool.open`, full | 8622 | 6875 | -1747 |

Raw per-run values (base / head, ms):

- Container `DocumentHost.open`, visible-only: 21351, 23661, 25822 / 20108, 20866, 22645.
- Container `Pool.open`, visible-only: 23844, 23220, 22859 / 23701, 24297, 24310.
- Container `Pool.open`, full: 8622, 8203, 8704 / 6875, 7030, 6759.
- macOS `DocumentHost.open`, visible-only: 21988, 19283, 22042 / 22189, 16917, 19118.
- macOS `Pool.open`, visible-only: 19293, 20324, 19196 / 16698, 17989, 17170.

### Retained heap after a tiles open (`heapUsed` after two forced GCs, `host` mode)

| | base | head |
| --- | --- | --- |
| macOS, visible-only | 1428 MB | 602 MB |
| macOS, full | 1086 MB | 594 MB |
| container, visible-only | 1423 MB | 600 MB |
| container, full | 1081 MB | 592 MB |

Every run of a case gave the same figure to the MB. Fix round 1 of Task 2 (the retained projected package drops its read
cache) accounts for most of the visible-only head figure: before it, the head retained 928 MB (a macOS run of the same
open). That is the 1420 MB at base against 602 MB at head recorded in `task-2-report.md`; these runs reproduce it.

### Reading

1. The engine-parse phase is gone from the tiles open and `host.engineParses` is 0 after every head open (12 of 12).
   That proof is the in-process host's; `Pool.open` was only timed.
2. **The gain is 1.2 to 2.9 s per open, not the roughly 7 s the brief expected.** The engine parse used to cost 5.1 s
   (full) and 8.2 s (visible-only) on the Mac, but the cached parse that now runs alone is not the cheap 1.2 s / 2.3 s
   it was after it. Alone, it takes 5.0 s (full) and 7.9 s (visible-only), about as long as the engine parse it replaced.
   The same holds in the container (5.9 s and 7.6 s). Measured sequence: with the engine parse first, the cached parse
   took 1.2 s; without it, 5.0 s. M2 below measured the shared work directly and confirms it: about 3.7 s of the
   5 s is package reading and XML parsing that the second parse gets from the read cache, whichever parse runs first.
3. The projection (`projectPackage`, 11.0 s on the Mac and 13.0 s in the container under visible-only) is now the largest
   single phase, and the cold cached parse is next. Both are B's targets.
4. The container `Pool.open`, visible-only showed no gain in this first set (head 24.3 s, base 23.2 s, three runs each).
   **M1 below supersedes that**: six interleaved pairs in a later session give head 25.6 s against base 28.2 s (one base
   run hit the pool's 30 s open deadline). The first set's "no gain" was noise: the machine's baseline moved by about 5 s
   between the two sessions, more than the gain.
5. Retained heap after the open falls by 2.4 times under visible-only (1423 to 600 MB in the container) and 1.8 times
   under full, because the engine parse is no longer retained and the projected package keeps its archive, not its cache.

### CI estimate (container to the CI runner, x 2.3)

4c measured CI as 2.0 to 2.9 times slower than this container (median about 2.3). Applying 2.3 to the container figures,
as an estimate and not a measurement:

| visible-only | container | CI estimate | against the 30 s pool `openDeadlineMs` |
| --- | --- | --- | --- |
| `DocumentHost.open`, base | 23.7 s | 54 s | over |
| `DocumentHost.open`, head | 20.9 s | 48 s | over |
| `Pool.open`, base (first set; see M1) | 23.2 s | 53 s | over |
| `Pool.open`, head (first set; see M1) | 24.3 s | 56 s | over |
| `Pool.open`, base (M1, later session) | 28.2 s | 65 s | over |
| `Pool.open`, head (M1, later session) | 25.6 s | 59 s | over |

| full | container | CI estimate |
| --- | --- | --- |
| `Pool.open`, base | 8.6 s | 20 s |
| `Pool.open`, head | 6.9 s | 16 s |

At a ratio of 2.0 to 2.9 the head's visible-only host open is 42 to 61 s. Part A does not bring the million-row
visible-only open under the 30 s deadline, in the container or on the estimated CI runner.

### Where this leaves the target

The spec's target is at most 12 s for the visible-only open in the container. After A the container takes 20.9 s
(`DocumentHost.open`) or 24.3 to 25.6 s (`Pool.open`, M1). **Part A alone is not expected to reach the target and does not**: the gap
is about 9 s on the host figure. B follows (the projection, 13.0 s, and the cold cached parse, 7.6 s are the two largest
phases left). No deadline was changed.

## M1: container `Pool.open`, visible-only, six interleaved pairs

The first set's container `Pool.open` showed no gain. Re-run: one process per open, interleaved base, head, base, head,
and so on, six pairs, same fixture and container recipe, default pool (`workers: 1`, `openDeadlineMs` 30 s), in ms.

| pair | base `0487d0d6` | head `1e19c886` |
| --- | --- | --- |
| 1 | RenderTimeout (30 s open deadline) | 24614 |
| 2 | 27653 | 27739 |
| 3 | 29038 | 26170 |
| 4 | 28822 | 24934 |
| 5 | 26489 | 23732 |
| 6 | 26613 | 26341 |
| min / median / max | 26489 / 28238 / over 30000 | 23732 / 25552 / 27739 |

The base median counts the timed-out run as 30 s or more (middle two of six: 27653 and 28822). Head is faster in 5 of the
6 pairs (pair 2 is level, 86 ms the other way). The median gain is about 2.7 s, in line with the in-process host's
-2.8 s. The first set's "no gain" (head 23.7 to 24.3 s against base 22.9 to 23.8 s) was an artefact of three runs in a
session where the machine was about 5 s faster than in this one: the base alone ran at 23 s there and 28 s here.
Cross-session figures are not comparable; only the interleaved pairs are.

**The tiles mode reaches the worker.** `Pool.open(docRef, bytes, policy, { sheetMode: 'tiles' })` (`server/src/pool.ts`
`open`, line 409) calls `ensureOpen(slot, docRef, policy, true, o.sheetMode ?? 'units')`, which posts
`{ type: 'open', ..., sheetMode }` (line 397). `render-worker.ts` passes `m.sheetMode` on as
`host.open(m.docRef, m.bytes, m.contentPolicy, { sheetMode })`. At head that is the lazy tiles open. I did not assert
`engineParses` over the worker boundary (the ledger ruling keeps that proof on the in-process host).

The pool's 30 s open deadline is a live risk on the same machine: one of six base opens exceeded it here, and the head's
slowest was 27.7 s. At CI speed (x 2.3) the head's median is about 59 s.

## M2: how much of the engine parse was shared reading

Question: of 4c's "engine parse 6.9 s", how much was package reading and XML parsing that the following cached parse got
from the read cache? Base `0487d0d6`, `projectPackage` once, then the parses on the same projected package, three runs
each (fresh process per run), ms. "Alone" is one parse on a fresh projected package. Mac figures were taken with the
machine busy (Preview.app, another session's tsc); the container's visible-only runs are very noisy.

macOS, median (min to max):

| policy | cached, then engine | engine, then cached | cached alone | engine alone |
| --- | --- | --- | --- | --- |
| full | 5150 (5065-5250), then 1683 (1404-1962) | 5271 (5002-5303), then 1314 (1212-1372) | 4997 (4975-5104) | 5068 (5064-5239) |
| visible-only | 6124 (5871-7736), then 1580 (1487-1953) | 8058 (6041-8740), then 2740 (1842-2972) | 7660 (6633-8086) | 8006 (7688-9051) |

Container (ubuntu 24.04 arm64), median (min to max):

| policy | cached, then engine | engine, then cached | cached alone | engine alone |
| --- | --- | --- | --- | --- |
| full | 5805 (5741-5903), then 1486 (1472-1611) | 5828 (5766-5894), then 1419 (1356-1522) | 5986 (5853-6309) | 6109 (6053-6116) |
| visible-only | 11908 (10734-12477), then 2761 (2716-2891) | 9906 (6387-13754), then 2634 (1686-3221) | 8373 (7503-9309) | 11201 (6907-15533) |

Reading:
- Under `full` the numbers are tight and clear. Either parse alone costs about 5.0 s (Mac) and 6.0 s (container). Either
  parse run second costs about 1.3 to 1.7 s. So about 3.7 s (Mac) and 4.4 s (container), roughly 75% of one parse, is
  shared work (reading the sheet part, decoding it, XML parsing) that the second parse reuses from the read cache.
- The two parses cost the same to within 0.3 s on this fixture, in either order and either position. `oneMillionSort`
  has no formulas, so the engine parse has no evaluation to add over the cached parse. The 4c "engine parse 6.9 s" was
  therefore mostly the first parse paying for the shared reading, not the engine's own work. The engine-specific cost
  here is about 0.3 s; a formula-heavy sheet would show more (M3's fixtures have a formula column).
- Under `visible-only` the same pattern holds (a second parse costs 1.5 to 2.9 s against 6 to 12 s for the first) but
  the first-parse figures are noisy. In the container they range from 6.4 s to 15.5 s for the same operation, so I report
  them with their spread and draw no figure from them beyond the pattern.
- This is why Part A's gain is small: dropping the engine parse removes the second, cache-warm parse's work (about
  1.3 to 1.7 s under `full`), and the first parse still pays the shared 3.7 to 4.4 s.

## M3: the first units job on a tiles-created entry

Question: at head the engine-values parse waits for the first units use, so that job now carries it. What does it cost?
In-process `DocumentHost`, macOS only: `open(..., { sheetMode: 'tiles' })`, then `await host.ensurePaintables(docKey)`
(at head, the lazy engine parse plus `getPaintables`, `engineParses` read as 1; at base `getPaintables` only). Three runs
each, interleaved, one at a time, ms, median (the three runs in brackets). Fixtures: `rows50k` (50,000 rows, A to D, D a
formula with a cached value, 1.4 MB), `rows200k` (200,000 rows, the same shape, 5.9 MB), `oneMillionSort`, and the corpus
file `lo-calc-shared-numgroup.xlsx` (a 17.8 KB pivot workbook, the one I picked; every corpus file is small).

| fixture, policy | open base | open head | first `ensurePaintables` base | first `ensurePaintables` head | open + first, base | open + first, head |
| --- | --- | --- | --- | --- | --- | --- |
| corpus, visible-only | 63 | 59 | 1 | 9 | 64 | 68 |
| corpus, full | 42 | 38 | 1 | 8 | 43 | 46 |
| 50k rows, visible-only | 2861 | 2493 | 51 | 995 [973, 995, 1010] | 2912 | 3466 |
| 50k rows, full | 1168 | 863 | 45 | 942 [957, 942, 932] | 1213 | 1800 |
| 200k rows, visible-only | 11493 | 9566 | 237 | 4176 [4055, 4176, 4661] | 11723 | 13742 |
| 200k rows, full | 4731 | 3569 | 220 | 4426 [4584, 4239, 4426] | 4951 | 7995 |
| 1M rows, visible-only | 25281 [27574, 25281, 19431] | 16765 | 872 [872, 1131, 537] | 7262 [7240, 9544, 7262] | 26412 | 24005 |
| 1M rows, full | 6799 | 5618 | 553 | 6086 [6504, 6086, 6060] | 7350 | 11766 |

A second `ensurePaintables` call costs 0 ms in every run (the build is single-flight and kept).

**The render job deadline.** `DEFAULT_CAPS.renderDeadlineMs` is 2000 ms (`server/src/admission.ts`); `server/src/main.ts`
passes no override. `Pool.text` and `Pool.render` post their job through `runJob` with that default, and the pool waits
`deadline + 1` ms for the reply; past it the worker is replaced (`replace`) and the job throws `RenderTimeout`.
`unitsPath` (`server/src/worker/render-worker.ts`) runs `host.ensurePaintables(docKey)` inside that job, so the first
units job on a tiles-created entry now carries the lazy engine parse under the 2000 ms deadline.

Against that deadline, the head's first units job on this Mac takes: about 9 ms for a corpus file, about 1.0 s at 50,000
rows (2.3 s at x 2.3), about 4.2 to 4.4 s at 200,000 rows, and 6.1 to 7.3 s at one million rows. The 200,000 and
1,000,000 row cases are over 2 s on this Mac, and the 50,000 row case is under 2 s here but over it at CI speed. At the
base the same job took 0.05 s, 0.24 s and 0.5 to 1.1 s. **Part A moves the engine parse from the open to the first units
job, and that job's deadline is 2 s.** Whether a units job can reach a large tiles-created entry in the stream server is
not something I traced end to end: `ws.ts` refuses the unit and Stage 3 text ops in a tiles session (`TILES_REFUSED`,
"print works"), and a sheet over `MAX_UNIT_PX` advertises a refusal unit. I did not drive a print of a large tiles
sheet, and I did not run a pool job against these timings. What the numbers do show is the in-process cost of the build
that such a job would carry, and that it exceeds the job deadline at 200,000 rows and above.

**Total cost when a units job follows.** The first units job also pays the shared reading again: the entry's package keeps
its archive, not its read cache (fix round 1), so the lazy parse re-reads and re-parses the sheet. Open plus first units
job is therefore slower at head than at base for every fixture of 50,000 rows or more under `full` (7995 against 4951 ms
at 200,000 rows, 11766 against 7350 at one million), and for the 50,000 and 200,000 row `visible-only` cases (+0.6 s and
+2.0 s). The one million row `visible-only` case comes out 2.4 s ahead (24005 against 26412 ms) on spreads that overlap
(base open 19.4 to 27.6 s). The tiles open alone is faster in every row. A tiles session that never runs a units job
(the stream server's normal path) gets the faster open and the smaller retained heap, and one that does pays more.

## M4: Task 4, the units prepare through the pool

Owner decision 2026-11-28 (Task 4): before a units `render` or `text` job on an entry whose paintables the worker has not
built, the pool posts `units-prepare` (the lazy engine parse and `getPaintables`) under `openDeadlineMs` (30 s default),
inside the job's exclusive turn; the job then runs under `renderDeadlineMs` (2000 ms) alone. No deadline changed.

Measured through `Pool` on macOS (a scratchpad script, one worker, `recyclePages: 1`): tiles open, one tile (its page
recycles the worker), then a units render of unit 0 at scale 1, which re-opens the entry as `'tiles'` and prepares it.
The prepare is timed around the pool's private step; "render call" is the whole `pool.render` (re-open, prepare, render).
ms, single runs; the machine's load average was 6 to 33 during the session.

| fixture, policy | tiles open | prepare | render call | outcome |
| --- | --- | --- | --- | --- |
| 200k rows, full | 3273, 3201 | 3984, 3966 | 7475, 7397 | ok, retired 0 |
| 200k rows, visible-only | 9910, 9834 | 4067, 4076 | 13813, 13741 | ok, retired 0 |
| 50k rows, full | 927 | 949 | 1884 | ok, retired 0 |
| control: 200k rows, full, prepare disabled | 3689 | none | 5512 | `RenderTimeout`, retired 1 |

The prepare at 200,000 rows takes about 4.0 s, under the 30 s open deadline, and the render that follows fits the 2 s
render deadline. With the prepare step disabled (the worker's `unitsPath` fallback carries the build, as before Task 4),
the same render times out and retires the worker.

## Corrections to the sections above

- The first set's container `Pool.open` visible-only result ("no gain", +1.1 s) is superseded by M1.
- "I did not profile the head's cached parse to confirm which step carries the 5 s" is replaced by M2: about 3.7 s of the
  5 s is shared reading and XML parsing; the fixture has no formulas, so the engine's own work is about 0.3 s.
- The gain of Part A on the tiles open remains 1.2 to 2.9 s (host), about 2.7 s at the pool in the container (M1).
