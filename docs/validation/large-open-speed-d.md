# Faster large-sheet open, Part D: measurement

Question: how much does Part D take off a million-row open, and is the spec's goal met: about 2 s off the container
`visible-only` open? Part D hands the projected package the protection step's already-parsed trees for untouched
worksheets and shared strings, converted to `parseXml`'s shape, so `parseXlsx` does not parse the big sheet's XML a
second time. Only the initial tiles open opts in (`projectPackage(..., { seedXml: true })`, `server/src/render.ts`).

Base `727653a1` (Task 1's head: oracles only, no `src/` or `server/src` change). Head `0683cf1d` (Part D's head).
`git diff --stat 727653a1 0683cf1d -- src server/src` touches four files: `server/src/policy.ts`,
`server/src/render.ts`, `src/core/xml.ts` and `src/core/zip.ts`. No deadline, limit, budget or test was changed. The
method is that of `large-open-speed-c.md`, with heap added.

## Result

**The goal is met.** Part D takes about 4.8 s off the container `visible-only` host open (46%) and about 4.5 s off the
pool open (42%). The goal was about 2 s. Container, `visible-only`, 16 interleaved base/head pairs (min / median / max,
ms):

| | base `727653a1` | head `0683cf1d` | change (median) |
| --- | --- | --- | --- |
| `DocumentHost.open` | 9727 / 10510 / 13647 | 5335 / 5682 / 6048 | -4828 (-46%) |
| `Pool.open` | 9880 / 10662 / 12020 | 5740 / 6144 / 6642 | -4518 (-42%) |

Paired by round (base minus head, same round): host 16 of 16 pairs positive, median 4622 ms (range 4132 to 7713); pool
16 of 16 positive, median 4454 ms (range 4086 to 5933). No head run of the 16 timed container pairs was over 6.7 s.

`full` is unchanged, as expected: `project()` returns early under `full`, so nothing is seeded. Container `full`
medians: host 5506 to 5465 ms (-41), pool 5644 to 5687 ms (+43), 6 pairs each, with overlapping ranges.

Every head `visible-only` host run seeded one part (`xl/worksheets/sheet1.xml`) and called `parseXml` zero times for
the sheet. Every base run, and every `full` run at both commits, seeded nothing and called `parseXml` once for the sheet.
`engineParses` was 0 after every host open. The analysis script asserts `engineParses === 0` for all 104 host runs, and the seeding and `parseXml` counts for
the 92 host runs of the instrumented copies (the 12 clean-copy runs have no counters).

**Where the time went (container, `visible-only`, host, medians).** The sheet's `parseXml` fell from 5210 ms to 0, and
the rest of the sheet's XML read (decode, cache) from 77 to 0. The conversion that replaces it costs 705 ms inside
`projectPackage`, plus 8 ms for the tracking hints. `projectPackage` rose from 3837 to 4575 ms (+738). The cached parse
fell from 6397 to 1053 ms (-5344). These are differences of medians and do not sum exactly to the whole-open change.

**Decline rate (Task 2).** The converter declined 0 of 437 XML parts across the corpus XLSX and server sheet fixtures
(0.00%). The million-row sheet (`oneMillionSort`) converts and is seeded: zero worksheet `text()` reads on the tiles
open. Re-checked at head for this write-up: `xml-from-ordered corpus: 437 parts, 0 declined (0.00%), 0 not loadable`.

**The projection's output did not change.** At `0683cf1d`, `cd server && bun test test/server-parse-oracle.test.ts
test/projection-oracle.test.ts test/projection-oracle-million.test.ts test/parse-oracle.test.ts
test/xml-from-ordered.test.ts test/policy-xml-seed.test.ts test/render-xml-seed.test.ts`: 300 pass, 0 fail, 3722
`expect()` calls, 77.9 s (bun 1.4.5). These are Task 1's server parse oracle, the projection oracles (including the
million-row one), the parse oracle, and Part D's converter and seeding tests.

**Heap (details below).** Heap after the open is unchanged: 408 MiB at base and head in the container, 410 MiB on
macOS. Peak memory during the open is lower at head by process measures: container median `maxRSS` 3600 to 2965 MiB,
peak `heapTotal` 2943 to 2421 MiB. Peak *live* heap (forced GC at each phase point, separate runs) is higher at head:
946 to 1210 MiB (+264 MiB). It peaks at the end of `projectPackage`, where the strip's tree and the converted tree both
exist. That is the brief overlap D3 accepts; there is no hard limit.

**CI estimate (x 2.3, as Parts A to C; 4c measured 2.0 to 2.9), against the 30 s open deadline.** An estimate, not a
measurement:

| visible-only, container median | container | x 2.3 | x 2.0 to x 2.9 |
| --- | --- | --- | --- |
| `DocumentHost.open`, base | 10.5 s | 24.2 s | 21.0 to 30.5 s |
| `DocumentHost.open`, head | 5.7 s | 13.1 s | 11.4 to 16.5 s |
| `Pool.open`, base | 10.7 s | 24.5 s | 21.3 to 30.9 s |
| `Pool.open`, head | 6.1 s | 14.1 s | 12.3 to 17.8 s |

At x 2.3 the head's pool open is about 15.9 s under the 30 s deadline; at x 2.9 it is about 12.2 s under.

This session's base (10.5 s host, 10.7 s pool) is slower than Part C's head figures (9.6 s and 10.2 s). `git log 8f70590d..727653a1 -- src server/src`
lists one commit, Part C's later opt-in (`ecec5c17`, `server/src/render.ts` and `src/xlsx/parse.ts`), which Part C's
record says leaves the served path as it was timed. The cause of the slower baseline is unknown. It was not isolated. The saving is the comparison the goal states.

### Where the time is now

The head's container host open is 5.7 s: `projectPackage` 4.57 s (80%), the cached parse 1.05 s (19%), everything else
about 0.1 s. Inside `projectPackage`: reading the parts (bytes, decode, `readTree`) 3.19 s, the projection rules,
visibility scan and string purge 0.66 s, the conversion and seeding 0.71 s, the zip build 15 ms, the load 3 ms. Inside
the parse: the row and cell conversion 0.98 s. The largest remaining phase is the strip's `readTree` of the sheet.

## Setup

- Fixture: `oneMillionSort()`, 7,970,544 bytes, SHA-1 `b1041841cd4f2b97662e6cbc2b13550002e2f284` (the Parts A to C
  file, one copy for every run), `sheetMode: 'tiles'`, policies `visible-only` and `full`.
- Base: a temporary detached worktree at `727653a1`, exported with `git archive` to a scratch directory, then removed.
  Head: `git archive 0683cf1d`. Each was exported twice: an instrumented copy and a clean copy. The repository worktree
  was not touched.
- macOS: darwin-arm64, Bun 1.4.5, 14 cores. Dependencies come from the main checkout's `node_modules` (symlinked). Its
  `bun.lock` differs from the head's only in the jszip specifier (`^3.10.2` against `3.10.2`); the installed jszip is
  3.10.2.
- Container: OrbStack 2.2.5, `ubuntu:24.04` (24.04.5), aarch64, 14 vCPU, Bun 1.4.5, node-canvas libraries,
  `--privileged --init`, non-root user `runner`, `bun install --frozen-lockfile` in each copy (Parts A to C's recipe).
  Created for this task and removed afterwards. It is arm64; CI is x86_64.
- Each run is a fresh process, one at a time, order flipped each round (base first in odd rounds, head first in even):
  per round, for each policy, host base/head then pool base/head. 6 rounds for both policies on macOS and in the
  container, then 10 more container rounds for `visible-only` only (16 pairs). Nothing else of this task ran meanwhile.
  The Mac was shared and not idle: its 1-minute load, sampled before each run, was 5.0 to 11.7 over the first
  container set, 5.8 to 9.4 over the extra set, and 5.3 to 14.3 over the macOS set (median 6.4); at the start it read
  10.2. The container VM's 1-minute `/proc/loadavg` was 0.8 to 3.1 (first set) and 1.3 to 2.2 (extra set).
- `host`: `new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })` in-process, timed (module import
  outside the timing; unlike Part C's driver, it runs `Bun.gc(true)` once just before the timed open, for the heap
  baseline). Then `engineParses`, the seeding counters, heap figures, `Bun.gc(true)` twice, and
  `process.memoryUsage()`. `pool`: `new Pool({ workers: 1 })`, then one `Pool.open` timed from just after the
  constructor, one process per open. Pool runs measure no phases and no heap.
- Phases come from the `host` runs, by `performance.now()` stamps in the scratch copies. Part C's stamps are kept: the
  package load, `projectPackage` and the cached parse in `DocumentHost.open`; `parseSheet` as a whole; the sheet's
  `pkg.xml(path)`; `parseXml` inside it (counted, too); `initializeSavedSpills`; `computeMetrics`. New stamps inside
  `project()` (`server/src/policy.ts`): the part read loop (bytes, decode, `readTree`, and at head the hints); at head
  `xmlTrackingHints` on its own; the projection rules through the zip loop; `zip.generateAsync`; `OfficePackage.load`
  of the archive; at head the conversion and seeding loop, with a count of seeded parts.
- Instrumentation cost: 3 runs each, alternating clean and instrumented copies (clean of source stamps only: the
  driver and its 10 ms timer are the same), host `visible-only`. Whole open, ms,
  median (range), clean / instrumented. Mac: head 4608 (4570-4868) / 4781 (4670-4829); base 8101 (8002-8352) / 8263
  (8123-8461). Container: head 6515 (5542-7351) / 5999 (5446-6853); base 11674 (9483-13344) / 9917 (9398-12508). On
  the Mac the instrumented copies were 0.16 to 0.17 s slower in median at both commits; in the container they were
  faster. The 3 runs were too variable to isolate the cost of the instrumentation, and any cost applies to both base and head.

### Heap method

`process.memoryUsage()` is read during the open in two ways:

- A `setInterval` every 10 ms. It runs only when the event loop turns, and most of the open is synchronous, so it fired
  only 7 to 19 times per open (container `visible-only` medians: 16.5 at base, 10 at head).
- Phase points: after each part's `readTree` in the projection read loop, after the read loop, after the projection
  rules, after the zip build, after the archive load, at the end of `projectPackage` (after the seeding at head), after
  `projectPackage` returns, after the sheet's XML read, after `parseSheet`, after the parse, and after
  `computeMetrics`. Plus one sample right after the open.

The peak is the maximum over all samples. Three figures are given:

- Peak `heapUsed`. A probe showed that Bun's `heapUsed` moves only at collections (it held at 147 MiB while 1 to 3
  million live objects were allocated), so this is a lower bound that depends on GC timing.
- Peak `heapTotal`. This grows with allocation and includes garbage.
- `process.resourceUsage().maxRSS`, the process's true high-water mark (the sampled RSS peak was up to about 110 MiB
  below it in median, because the samples miss the synchronous phases).

Heap after the open: `Bun.gc(true)` twice, then `heapUsed`, as Parts B and C.

The live-heap figures come from a separate set of 3 runs per commit per environment (host, `visible-only`, not timed).
In those runs every phase-point sample is preceded by `Bun.gc(true)`, so `heapUsed` is the live heap at that point.
The flag that turns this on was never set in the timed runs. Nothing samples inside the base's sheet `parseXml` call
(the 56 MB text and the parser's working state), so the base's live peak may be higher than the figure below.

## Phases, container, `visible-only`, `DocumentHost.open`, ms: median (min to max) of 16 runs each

| phase | base | head |
| --- | --- | --- |
| package load (`OfficePackage.load`) | 5 (4-5) | 5 (4-6) |
| `projectPackage`, whole, of which: | 3837 (3562-4445) | 4575 (4184-4828) |
| - part read loop (bytes, decode, `readTree`, hints) | 3153 (2960-3655) | 3193 (2957-3285) |
| - - of which `xmlTrackingHints` | - | 8 (8-10) |
| - projection rules, scan, purge, zip loop | 668 (596-769) | 657 (598-753) |
| - `zip.generateAsync` | 14 (3-19) | 15 (3-19) |
| - archive load | 3 (2-5) | 3 (2-4) |
| - conversion and seeding | - | 705 (624-809) |
| cached parse (`parseXlsx`, `'cached'`), whole | 6397 (5920-9037) | 1053 (822-1172) |
| - `parseSheet`, whole | 6338 (5856-8876) | 982 (769-1108) |
| - - sheet XML read (`pkg.xml`), of which: | 5288 (4813-7530) | 0 (0-0) |
| - - - `parseXml` | 5210 (4741-7432) | 0 (0-0) |
| - - - decode and the rest of `pkg.xml` | 77 (63-98) | 0 (0-0) |
| - - row and cell conversion (`parseSheet` minus the XML read) | 997 (892-1346) | 982 (769-1108) |
| - `initializeSavedSpills` | 48 (40-146) | 42 (38-82) |
| - parse rest | 12 (10-16) | 21 (15-30) |
| `computeMetrics` (inside "open rest") | 100 (95-165) | 91 (87-121) |
| open rest (incl. `computeMetrics`) | 104 (98-168) | 94 (91-125) |
| open rest excluding `computeMetrics` | 4 (3-5) | 4 (3-5) |
| whole `DocumentHost.open` | 10510 (9727-13647) | 5682 (5335-6048) |

"Parse rest" is the cached parse minus `parseSheet` and `initializeSavedSpills`. Its 9 ms rise at head was not broken
down. Medians of separate rows do not add exactly.

`full`, container, 6 runs each, ms (base / head): `projectPackage` 0 / 1 (no projection under `full`); cached parse
5401 / 5339; `parseXml` 4382 / 4349; row and cell conversion 867 / 788; whole open 5506 / 5465. The sheet is parsed
from text at both commits.

macOS, `visible-only`, 6 runs each (base / head): `projectPackage` 3315 / 3944; part read loop 2661 / 2642;
conversion and seeding - / 629; cached parse 5533 / 815; `parseXml` 4373 / 0; row and cell conversion 819 / 744;
whole open 9047 / 4838. macOS `full`: cached parse 4582 / 4542; `parseXml` 3753 / 3713; whole open 4696 / 4635.

## Whole opens, ms: min / median / max

Container (`visible-only`: 16 interleaved pairs; `full`: 6 pairs):

| | base | head |
| --- | --- | --- |
| `DocumentHost.open`, visible-only | 9727 / 10510 / 13647 | 5335 / 5682 / 6048 |
| `Pool.open`, visible-only | 9880 / 10662 / 12020 | 5740 / 6144 / 6642 |
| `DocumentHost.open`, full | 5254 / 5506 / 5958 | 5197 / 5465 / 5718 |
| `Pool.open`, full | 5347 / 5644 / 5881 | 5337 / 5687 / 5882 |

macOS (6 interleaved pairs each):

| | base | head |
| --- | --- | --- |
| `DocumentHost.open`, visible-only | 8299 / 9047 / 10571 | 4613 / 4838 / 4952 |
| `Pool.open`, visible-only | 8123 / 8517 / 10489 | 4673 / 5134 / 5386 |
| `DocumentHost.open`, full | 4576 / 4696 / 4764 | 4516 / 4635 / 4726 |
| `Pool.open`, full | 4877 / 5028 / 5294 | 4706 / 5056 / 5183 |

Changes (median): macOS `visible-only` host -4210 ms (-47%), pool -3384 ms (-40%); paired by round, 6 of 6 positive
for both (median 4210 and 3390 ms). `full` host -61 ms, pool +28 ms. The Mac's load was higher than in Part C's record
(5.3 to 14.3 against 4.3 to 5.7), and the base's Mac runs spread more (8.1 to 10.6 s).

Per-run values (ms). Load is the Mac's 1-minute `uptime` and, for the container, the VM's `/proc/loadavg`, written
Mac/VM. Each was sampled just before a run; the column gives the samples before the first and before the last run of
the round, in run order (base first in odd rounds, head first in even; host runs before pool runs).

Container, rounds 1 to 6, `visible-only`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.86/0.79 to 5.81/1.59 | 10762 | 5716 | 9880 | 5740 |
| 2 | head first | 5.11/2.61 to 5.49/2.62 | 9727 | 5483 | 10296 | 5812 |
| 3 | base first | 5.74/2.80 to 6.10/2.76 | 9944 | 5520 | 10085 | 5859 |
| 4 | head first | 9.06/2.20 to 11.67/1.86 | 9971 | 5335 | 10652 | 5875 |
| 5 | base first | 9.14/1.78 to 7.40/2.07 | 9860 | 5508 | 10289 | 6131 |
| 6 | head first | 6.55/1.96 to 6.77/1.63 | 10972 | 5605 | 10671 | 6248 |

Container, rounds 1 to 6, `full`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.66/1.54 to 5.21/2.57 | 5329 | 5326 | 5547 | 5439 |
| 2 | head first | 5.25/2.89 to 5.63/2.47 | 5254 | 5412 | 5347 | 5337 |
| 3 | base first | 6.17/2.62 to 9.50/2.31 | 5531 | 5197 | 5881 | 5667 |
| 4 | head first | 10.48/1.67 to 9.15/1.67 | 5491 | 5718 | 5508 | 5707 |
| 5 | base first | 7.05/1.99 to 6.94/2.05 | 5958 | 5567 | 5843 | 5839 |
| 6 | head first | 6.49/1.61 to 6.81/1.50 | 5520 | 5517 | 5741 | 5882 |

Container, extra rounds X1 to X10, `visible-only`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| X1 | base first | 6.91/1.46 to 6.52/1.47 | 10624 | 6006 | 11516 | 6496 |
| X2 | head first | 6.72/1.44 to 6.16/1.41 | 10201 | 5575 | 10438 | 6135 |
| X3 | base first | 6.55/1.35 to 7.61/1.77 | 10590 | 5783 | 11289 | 6156 |
| X4 | head first | 7.48/1.71 to 6.43/1.76 | 10513 | 5464 | 12020 | 6087 |
| X5 | base first | 6.05/1.80 to 7.55/2.08 | 13647 | 5934 | 10906 | 6304 |
| X6 | head first | 9.35/1.99 to 7.74/1.81 | 10093 | 5763 | 10562 | 6306 |
| X7 | base first | 7.33/1.76 to 6.63/1.61 | 10777 | 5888 | 10928 | 6642 |
| X8 | head first | 6.82/1.64 to 6.55/1.79 | 9779 | 5647 | 10977 | 6095 |
| X9 | base first | 6.08/1.67 to 6.01/2.18 | 10621 | 6048 | 10239 | 6153 |
| X10 | head first | 5.85/2.08 to 6.20/1.92 | 10506 | 5908 | 11589 | 6219 |

macOS, `visible-only`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 6.10 to 14.29 | 10571 | 4613 | 8363 | 5386 |
| 2 | head first | 11.52 to 9.45 | 8299 | 4952 | 8503 | 5299 |
| 3 | base first | 7.86 to 7.76 | 9550 | 4819 | 10489 | 5037 |
| 4 | head first | 6.77 to 6.39 | 9620 | 4820 | 8531 | 4673 |
| 5 | base first | 6.01 to 5.90 | 8544 | 4855 | 8123 | 4857 |
| 6 | head first | 5.75 to 6.36 | 8482 | 4881 | 8743 | 5230 |

macOS, `full`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 13.71 to 11.92 | 4745 | 4651 | 5294 | 5183 |
| 2 | head first | 8.84 to 7.94 | 4764 | 4516 | 4877 | 5174 |
| 3 | base first | 7.62 to 7.10 | 4677 | 4669 | 5007 | 5024 |
| 4 | head first | 6.03 to 6.18 | 4674 | 4619 | 5098 | 4706 |
| 5 | base first | 5.75 to 5.29 | 4715 | 4726 | 5036 | 4854 |
| 6 | head first | 6.07 to 5.54 | 4576 | 4571 | 5020 | 5088 |

## Heap

### During and after the open, timed runs (`host` mode; MiB, median (min to max))

| | container base | container head | macOS base | macOS head |
| --- | --- | --- | --- | --- |
| visible-only: peak `heapUsed` (lower bound) | 1443 (1110-3099) | 1405 (1370-2174) | 1928 (1499-2337) | 1600 (1489-1674) |
| visible-only: peak `heapTotal` | 2943 (2844-4620) | 2421 (2370-3238) | 3393 (2214-4531) | 2804 (2642-2993) |
| visible-only: `maxRSS` | 3600 (3498-5546) | 2965 (2885-3761) | 4067 (2484-5484) | 3270 (2904-3459) |
| visible-only: `heapUsed` after the open (2 forced GCs) | 408 (all 16) | 408 (all 16) | 410 (all 6) | 410 (all 6) |
| full: peak `heapUsed` (lower bound) | 1066 (1032-1162) | 1138 (1050-1514) | 1127 (1115-1208) | 1195 (1133-1386) |
| full: peak `heapTotal` | 1849 (1812-1874) | 1890 (1812-2258) | 2233 (1999-2283) | 2236 (2009-2338) |
| full: `maxRSS` | 2279 (2255-2301) | 2312 (2251-2700) | 2598 (2333-2657) | 2595 (2328-2759) |
| full: `heapUsed` after the open (2 forced GCs) | 400 (all 6) | 400 (all 6) | 402 (all 6) | 402 (all 6) |

Where the peak `heapUsed` sample fell, container `visible-only`: at base, after `parseSheet` in 10 runs, inside the
projection read loop in 5, after the sheet's XML read in 1; at head, at the end of `projectPackage` (after seeding) in
12 and after `parseSheet` in 4.

### Live heap at phase points (forced GC before each sample; median of 3 runs each, `visible-only`; MiB)

Each figure is the median of 3 runs. The runs agree within 1 MiB at every point. For example, macOS base after the sheet's XML read was 497, 498 and 497 MiB.

| point | container base | container head | macOS base | macOS head |
| --- | --- | --- | --- | --- |
| after each part's `readTree` (max) | 938 | 938 | 940 | 940 |
| after the projection rules | 938 | 938 | 941 | 941 |
| after the archive load | 946 | 946 | 948 | 948 |
| end of `projectPackage` (head: after seeding) | 946 | **1210** | 948 | **1213** |
| after `projectPackage` returns | 77 | **461** | 77 | **461** |
| after the sheet's XML read | 498 | 497 | 497 | 497 |
| after `parseSheet` | 803 | 803 | 805 | 806 |
| after `computeMetrics` | 796 | 796 | 798 | 798 |
| peak over these points | 946 | 1210 | 948 | 1213 |
| after the open | 408 | 408 | 410 | 410 |

Reading:

1. At the end of `projectPackage` the head holds both the strip's tree and the converted tree: 264 MiB more live heap
   than base at that point. This is the brief overlap D3 accepts.
2. Once `projectPackage` returns, the strip's tree is collectable at both commits. The head keeps the converted tree
   (seeded in the projected package's cache) until the parse reads it: 461 against 77 MiB. At base that tree does not
   exist yet; it is built by the sheet's `parseXml`. The converted tree alone is about 384 MiB (461 - 77), more than
   the 264 MiB rise at the end of `projectPackage`; what else is freed between the archive load and the end of the
   seeding was not isolated. After the sheet's XML read both commits hold the same 497 to 498
   MiB, and from there on the live heap agrees within 1 MiB at the reported phase points.
3. The forced-GC peak is higher at head (+264 MiB), but the process-level peaks are lower (`maxRSS` -635 MiB, peak
   `heapTotal` -522 MiB in the container). The base's second parse decodes the 56 MB sheet to text and runs the XML
   parser, which allocates far more short-lived memory than the conversion. The base's live heap inside that
   `parseXml` call was not sampled (see Heap method).
4. Under `full` nothing is seeded. The peaks differ by less than their ranges, and the after-open heap is the same.

## Not measured

- x86_64, and CI itself: the CI figures are the container's times x 2.3, an estimate from Part A's ratio (2.0 to 2.9).
- Other fixtures and sizes, and the corpus; only the `oneMillionSort` open. The decline rate over the corpus is Task 2's
  test, re-run here.
- `Pool.open` phases and heap inside the pool's worker; the pool figures are whole opens only.
- Live heap inside the base's sheet `parseXml` call, and inside the head's conversion loop (only its end is sampled).
- The first units job after a tiles open, a pool with more than one worker, media on.
- The 9 ms rise in "parse rest" at head, and the instrumentation's cost, which the 3-run comparison was too variable to isolate.
