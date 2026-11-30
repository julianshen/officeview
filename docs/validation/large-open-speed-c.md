# Faster large-sheet open, Part C: measurement

Question: how much do Part C's three changes take off a million-row open, and is the spec's goal met: about 2 s off the
container `visible-only` open (so about 9.5 s in the container and about 22 s at CI speed, x 2.3, against the unchanged
30 s open deadline)? Base `5f66c930` (Task 1's head: the oracles are present, `src/` and `server/src` are those of
Part B's end), head `8f70590d` (Part C's head). `git diff --stat 5f66c930 8f70590d -- src server/src` touches three
files: `src/xlsx/formula/saved-spills.ts` (C1), `src/xlsx/render.ts` (C2), `src/xlsx/parse.ts` (C3). No deadline, limit,
budget or test was changed; the method is that of `large-open-speed-b.md`, "B measurement".

The final review made C3 opt-in after these timings (`ecec5c17`: `ParseXlsxOptions.shareCellStyles`, set only by the
server's tiles-open parses in `server/src/render.ts`). The served path parses as it did at `8f70590d`, so the timings
were not re-run; only the macOS heap after the open was re-probed (411 MiB, see C3 below).

## Result

**The goal is not met.** Part C takes about 1.2 s off the container `visible-only` host open (11%) and about 0.9 s off the
pool open (8%), against the goal of about 2 s: a gap of about 0.8 s (host) and 1.1 s (pool). Container, `visible-only`,
16 interleaved base/head pairs (min / median / max, ms):

| | base `5f66c930` | head `8f70590d` | change (median) |
| --- | --- | --- | --- |
| `DocumentHost.open` | 9912 / 10832 / 32985 | 9131 / 9610 / 11970 | -1222 (-11%) |
| `Pool.open` | 10256 / 11132 / 12139 | 9699 / 10201 / 17598 | -931 (-8%) |

Paired by round (base minus head, same round, same order flip as Part B): host 16 of 16 pairs positive, median 1196 ms
(range 293 to 21015, the last being the round whose base run took 32985 ms); pool 15 of 16 positive, median 936 ms
(range -6558 to 1480, the negative being the round whose head run took 17598 ms). Three single runs are far out: the
base host run of round X1 (32985 ms), the base host run of round 4 (18568 ms) and the head pool run of round 4 (17598 ms).
The Mac's 1-minute load, sampled before each invocation, was 5.91 before the 32985 ms run and 20.25 before the next run
(the load is a trailing average, so it shows what happened around, not during, a run); round 4 read 5.35 before its first
run, 5.91 before the 18568 ms run, 8.49 before the 17598 ms run and 12.97 before the last. The cause of these three was
not isolated; they are kept in the tables. Leaving out the pair that holds the 32985 ms run moves the head host median
from 9610.5 to 9607 ms, and leaving out the pair that holds the 17598 ms run moves the head pool median from 10201 to
10156 ms (leaving out both rounds X1 and 4 for both modes gives 9610.5 and 10116); the verdict is unchanged, but the
the maxima in the tables are affected by these runs, the minima are not.

Head runs at or under 12000 ms: 16 of 16 for the host open, 15 of 16 for the pool open (the one over is the 17598).
In absolute terms the head's host median, 9.6 s, is close to the "about 9.5 s" the spec named; the pool median is 10.2 s.
This session's base was faster than Part B's head figure (10.8 s host and 11.1 s pool here, against 11.2 and 11.4 s in
Part B's record), so the container's absolute figure at head is not evidence for the goal; the saving is the comparison
the spec's goal states, and it is about 1.2 s.

What the three changes took, in the container (medians of the 16 host runs, ms; phase table below): `initializeSavedSpills`
299 to 44 (-255), `computeMetrics` 584 to 98 (-486), the row and cell conversion in `parseSheet` (excluding the sheet's
XML) 1223 to 936 (-287). These are differences of medians; the phase medians do not partition the whole-open median,
and the whole-open difference (-1222 ms) is not their sum (-1028 ms). The conversion difference sits in code C3 changed
but was not isolated (no run of C3 alone, no GC counters), so it is not attributed to C3 here. C1's and C2's phase
differences together are 0.74 s, a little over the 0.6 to 0.7 s expected; the conversion difference is about 0.3 s that
the plan did not predict (it expected C3 to save memory, not time). `full` falls by about the same amount (host -1058 ms,
pool -1130 ms in the container); the changed code runs in the cached parse and in the sheet sizing, which both policies
run.

**CI estimate (x 2.3, as Parts A and B; 4c measured 2.0 to 2.9), against the 30 s deadline.** An estimate, not a
measurement:

| visible-only, container median | container | x 2.3 | x 2.0 to x 2.9 |
| --- | --- | --- | --- |
| `DocumentHost.open`, base | 10.8 s | 24.9 s | 21.7 to 31.4 s |
| `DocumentHost.open`, head | 9.6 s | 22.1 s | 19.2 to 27.9 s |
| `Pool.open`, base | 11.1 s | 25.6 s | 22.3 to 32.3 s |
| `Pool.open`, head | 10.2 s | 23.5 s | 20.4 to 29.6 s |

At x 2.3 the head's pool open is 6.5 s (22%) under the 30 s deadline; at the top of the observed ratio range (x 2.9) it
is at 29.6 s, 0.4 s under. The head's host open is about 22 s at x 2.3, the spec's figure, and the pool open is 1.4 s
above it. The base figures here are lower than Part B's 25.8 and 26.3 s (the same code, a different session); the
margin to the deadline at the head's pool median is 6.5 s here against Part B's 3.7 s; part of that is this change and
part is the session (the base, the same code as Part B's head, is 0.3 to 0.4 s faster here than in Part B's record), and the split was not isolated.

### Where the gap is

The head's container host open is 9.6 s: the sheet's XML parse (`parseXml`) 4.76 s (49%), `projectPackage` 3.67 s (38%),
the rest of `parseSheet` 0.94 s (10%), `computeMetrics` 0.10 s, `initializeSavedSpills` 0.04 s, everything else under
0.1 s. The largest remaining phase is the sheet's `parseXml`. In a `visible-only` open it is the second XML parse of the
same 56 MB part (`projectPackage`'s `readTree` runs first; Part B measured it at 3.06 s at its head, not re-measured
here). Reading that XML once is the tier the spec named as its non-goal (about 3 to 4 s). The other phases at the head are
`parseSheet`'s conversion (0.94 s), `computeMetrics` (0.10 s) and the small ones above; this measurement did not test
any change to them, so it says nothing about whether one would close the 0.8 s gap.

## Setup

- Fixture: `oneMillionSort()`, 7,970,544 bytes (the Part A and B file, SHA-1 `b1041841cd4f2b97662e6cbc2b13550002e2f284`,
  one copy used for every run), `sheetMode: 'tiles'`, policy `visible-only` and `full`.
- Base: a temporary detached worktree at `5f66c930`, exported with `git archive` to a scratch directory and the
  worktree removed; head: `git archive 8f70590d`. Both were instrumented in the scratch directory; the repository
  worktree was not touched and nothing was committed in the temporary one.
- macOS: darwin-arm64, Bun 1.4.5, 14 cores, dependencies from the main checkout's `node_modules` (symlinked).
- Container: OrbStack 2.2.5, `ubuntu:24.04` (24.04.5), aarch64, 14 vCPU, Bun 1.4.5, node-canvas libraries,
  `--privileged --init`, runs as the non-root user `runner`, `bun install --frozen-lockfile` in each copy (Part A's
  and B's recipe). Freshly created for this task and removed afterwards. It is arm64; CI is x86_64.
- Each run is a fresh process, interleaved one at a time with the order flipped each round (base first in odd rounds,
  head first in even): per round, for each policy, host base/head then pool base/head. 6 rounds for both policies on
  each of macOS and the container, then 10 more container rounds for `visible-only` only, so 16 pairs in that case
  (as Part B). One case at a time; nothing else of this task ran meanwhile. The Mac was shared and not idle: its
  1-minute `uptime` load, sampled before each invocation, was 4.6 to 13.0 over the first container set, 5.2 to 20.3 over
  the extra set, 4.3 to 5.7 over the macOS set (median 5.2); at the start of the session it read 7.1
  (8.5 and 9.0 for 5 and 15 minutes). The container VM's `/proc/loadavg` 1-minute was 1.4 to 2.4 (first set; 1.55 before
  the first run) and 1.2 to 3.6 (extra set). The tables give, per round, the loads sampled before its first and before its last run, in the order the runs were made.
- `host`: `new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })` in-process, timed (module import
  outside the timing); `engineParses === 0` after it (true in every host run); then `Bun.gc(true)` twice and
  `process.memoryUsage().heapUsed`. `pool`: `new Pool({ workers: 1 })`, then one `Pool.open` timed from just after the
  constructor, one process per open (Part B's driver, unchanged apart from its name).
- Phases come from the `host` runs, by `performance.now()` stamps added to the scratch copies, around: the package load,
  `projectPackage` and the whole cached parse in `DocumentHost.open` (`server/src/render.ts`); `parseSheet` as a whole
  (a wrapper), `pkg.xml(path)` for the sheet part (decode, `parseXml`, cache) and `parseXml` itself inside it (only
  while that sheet read runs), and `initializeSavedSpills` in `parseXlsx`; `computeMetrics` (a wrapper, so every call
  is counted: in the open it is the one call per sheet through `staticSheetSpec`). Part B's stamps inside
  `projectPackage` were not repeated: Part C changes nothing there. "Parse rest" is the cached parse minus
  `parseSheet`, minus `initializeSavedSpills`: everything else `parseXlsx` does for this one-sheet workbook (styles,
  strings, theme, workbook parts, `markSavedValuesOnly`, `collectXlsxImages`, ...); "open rest" is the open minus the
  package load, `projectPackage` and the parse, and it contains `computeMetrics`. Neither was broken down further.
- Instrumentation cost, checked as in Part B (3 runs each, alternating clean and instrumented copies, host
  `visible-only`; raw values in `overhead.jsonl`). Mac, whole open, ms (clean / instrumented): head 8407 (8216-8423) / 8406
  (8260-8442); base 9375 (9299-9743) / 9199 (9037-9256). Container: head 10376 (9989-10674) / 9888 (9684-10817); base
  11747 (11010-12180) / 10788 (10600-11065). No cost is visible: the instrumented copy was not slower in any pair of
  medians (in the container it was faster, by more than a few dozen stamps could account for, so that difference is
  session noise), and three runs cannot show a cost below about 0.3 s.

## Phases, container, `visible-only`, `DocumentHost.open`, ms: median (min to max) of 16 runs each

| phase | base | head |
| --- | --- | --- |
| package load (`OfficePackage.load`) | 4 (4-6) | 4 (4-7) |
| `projectPackage` | 3738 (3586-11027) | 3666 (3521-4876) |
| cached parse (`parseXlsx`, `'cached'`), whole | 6480 (5814-20835) | 5760 (5414-6973) |
| - `parseSheet`, whole | 6188 (5551-19746) | 5712 (5365-6881) |
| - - sheet XML read (`pkg.xml`), of which: | 4926 (4526-16887) | 4830 (4567-5943) |
| - - - `parseXml` | 4849 (4454-16551) | 4756 (4498-5809) |
| - - - decode and the rest of `pkg.xml` | 75 (67-336) | 73 (67-134) |
| - - row and cell conversion (`parseSheet` minus the XML read) | 1223 (1025-5210) | 936 (798-1060) |
| - `initializeSavedSpills` | 299 (253-1425) | 44 (38-60) |
| - parse rest | 11 (9-59) | 10 (9-71) |
| `computeMetrics` (inside "open rest") | 584 (478-1128) | 98 (83-172) |
| open rest (incl. `computeMetrics`) | 589 (480-1135) | 100 (86-176) |
| open rest excluding `computeMetrics` | 4 (2-23) | 3 (1-5) |
| whole `DocumentHost.open` | 10832 (9912-32985) | 9610 (9131-11970) |

Medians of separate rows do not add exactly; where the maxima of the larger phases come from is under Reading, item 4. The `full` policy,
same phases, container, 6 runs each, ms (base / head): `projectPackage` 0 / 0 (`full` runs no projection); cached parse
5902 / 5336; `parseXml` 4342 / 4399; row and cell conversion 1103 / 854; `initializeSavedSpills` 292 / 39;
`computeMetrics` 543 / 98; open rest 548 / 102; whole open 6497 / 5439. macOS, `visible-only`, 6 runs each (base /
head): `projectPackage` 3214 / 3230; cached parse 5392 / 4912; `parseXml` 4066 / 4074; row and cell conversion 970 / 715;
`initializeSavedSpills` 256 / 38; `computeMetrics` 477 / 90; open rest 480 / 93; whole open 9068 / 8256. macOS `full`:
cached parse 4992 / 4361; row and cell conversion 996 / 693; `initializeSavedSpills` 263 / 45; `computeMetrics`
503 / 112; whole open 5514 / 4474.

Reading:

1. The medians of the sheet's `parseXml` (4849 at base, 4756 at head) and of `projectPackage` (3738 and 3666) differ by
   93 and 72 ms, and their ranges overlap. Part C changed no code on these paths; this measurement shows those medians
   and ranges and makes no claim about whether their cost is the same. The one-sheet workbook's "parse rest" median is
   10 ms.
2. `initializeSavedSpills` and `computeMetrics` have medians of 299 and 584 ms at base and 44 and 98 ms at head in the
   container, in the ranges Tasks 2 and 3 measured in isolation (230-300 to 29-47 ms; 412-530 to 66-123 ms). Their
   differences, with that of the conversion (item 3), are the ones listed under Result; as there, they are differences
   of medians and do not partition the whole-open difference.
3. The row and cell conversion falls by 287 ms in the container (23%) and 255 on the Mac for `visible-only`, and by 249
   (container) and 303 (Mac) for `full`. Task 4 expected C3
   to be a memory change, not a speed one; fewer per-cell objects to allocate and collect is a plausible reading of the
   speed-up, not something isolated here (no GC counters, no run of C3 on its own).
4. Where the maxima of the larger phases in the container table come from. At base, the maxima of `projectPackage`
   (11027), the cached parse (20835), `parseXml` (16551) and the whole open (32985 ms) are all from round X1; the maxima
   of the conversion (5210), `initializeSavedSpills` (1425), `computeMetrics` (1128) and open rest (1135) are from the base
   host run of round 4 of the first set (whole open 18568 ms). At head, the maxima of `projectPackage` (4876), the cached
   parse (6973), `parseXml` (5809) and the whole open (11970) are also from round X1, and those of the conversion (1060),
   `initializeSavedSpills` (60) and `computeMetrics` (172) are from X5, X7 and round 3. The small phases' maxima come from
   other runs and are not slow-run effects: package load 6 ms (base, first-set round 2) and 7 ms (head, X3), open rest
   excluding `computeMetrics` 23 ms (base, X10). The cause of the slow runs was not isolated.

## Whole opens, ms: min / median / max

Container (all `visible-only` rows: 16 interleaved pairs; `full`: 6 pairs):

| | base | head |
| --- | --- | --- |
| `DocumentHost.open`, visible-only | 9912 / 10832 / 32985 | 9131 / 9610 / 11970 |
| `Pool.open`, visible-only | 10256 / 11132 / 12139 | 9699 / 10201 / 17598 |
| `DocumentHost.open`, full | 6056 / 6497 / 7052 | 5334 / 5439 / 5839 |
| `Pool.open`, full | 6328 / 6514 / 6740 | 5280 / 5384 / 5642 |

macOS (6 interleaved pairs each):

| | base | head |
| --- | --- | --- |
| `DocumentHost.open`, visible-only | 8962 / 9068 / 9527 | 7933 / 8256 / 8458 |
| `Pool.open`, visible-only | 9022 / 9386 / 9528 | 8276 / 8442 / 8581 |
| `DocumentHost.open`, full | 5352 / 5514 / 5590 | 4411 / 4474 / 4630 |
| `Pool.open`, full | 5540 / 5612 / 6102 | 4666 / 4912 / 5146 |

Changes (median): macOS `visible-only` host -812 ms (-9%), pool -944 ms (-10%); `full` host -1040 ms (-19%), pool -700 ms
(-12%). The Mac figures are with a load of 4.3 to 5.7, which is lower than in Part B's record (3.1 to 11.2), so they are
closer to quiet-machine times than the container's.

Pool against host, difference of medians, `visible-only`: container head +591 ms (base +300), macOS head +186 (base
+318). Not paired per round here; Part B's paired figure for the same pool was +439 ms (container, head).

Per-run values (`DocumentHost.open` and `Pool.open`, ms). Load is the Mac's 1-minute `uptime` and, for the container,
the VM's `/proc/loadavg`, written Mac/VM for the container; each was sampled just before an invocation, and the column
gives the sample before the first and before the last run of the round in the order the runs were made (base first in
odd rounds, head first in even; within a round, host runs come before pool runs):

Container, rounds 1 to 6, `visible-only`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 7.08/1.55 to 9.00/1.48 | 11676 | 9607 | 11348 | 9868 |
| 2 | head first | 8.44/1.46 to 7.78/1.47 | 11001 | 9377 | 11429 | 10403 |
| 3 | base first | 5.66/1.48 to 4.82/1.86 | 10351 | 10058 | 11092 | 10246 |
| 4 | head first | 5.35/2.04 to 12.97/1.95 | 18568 | 9327 | 11040 | 17598 |
| 5 | base first | 9.91/1.68 to 7.96/1.60 | 10481 | 9454 | 10256 | 9699 |
| 6 | head first | 6.72/1.92 to 6.36/2.02 | 9912 | 9193 | 10664 | 10076 |

Container, rounds 1 to 6, `full`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 8.87/1.48 to 8.91/1.50 | 7052 | 5538 | 6458 | 5371 |
| 2 | head first | 6.97/1.83 to 5.90/1.52 | 6623 | 5839 | 6328 | 5538 |
| 3 | base first | 4.84/1.80 to 4.94/2.05 | 6642 | 5421 | 6413 | 5642 |
| 4 | head first | 12.64/1.95 to 10.51/1.81 | 6371 | 5457 | 6740 | 5280 |
| 5 | base first | 7.44/1.95 to 6.96/2.00 | 6056 | 5334 | 6571 | 5339 |
| 6 | head first | 6.07/1.86 to 5.90/2.21 | 6065 | 5405 | 6628 | 5396 |

Container, extra rounds X1 to X10, `visible-only`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.91/2.03 to 16.70/1.86 | 32985 | 11970 | 11100 | 10398 |
| 2 | head first | 15.97/1.89 to 12.58/1.80 | 10836 | 9131 | 10875 | 10362 |
| 3 | base first | 11.40/1.67 to 9.05/1.45 | 10522 | 9614 | 11003 | 9910 |
| 4 | head first | 8.67/1.38 to 6.91/1.30 | 11161 | 9369 | 11431 | 10058 |
| 5 | base first | 6.87/1.25 to 6.10/1.65 | 10828 | 10066 | 12139 | 10670 |
| 6 | head first | 6.01/2.14 to 5.22/2.30 | 10601 | 9875 | 11497 | 10156 |
| 7 | base first | 5.23/2.10 to 5.90/2.61 | 11921 | 9542 | 11108 | 9975 |
| 8 | head first | 6.08/3.59 to 5.76/2.95 | 10613 | 9890 | 11156 | 10813 |
| 9 | base first | 5.42/2.65 to 6.32/3.22 | 11809 | 10443 | 11634 | 10882 |
| 10 | head first | 6.46/3.04 to 5.56/2.21 | 10787 | 10217 | 11345 | 9944 |

macOS, `visible-only`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.56 to 5.39 | 9527 | 8458 | 9305 | 8530 |
| 2 | head first | 4.90 to 5.25 | 9153 | 8148 | 9022 | 8581 |
| 3 | base first | 5.09 to 4.98 | 8962 | 8342 | 9528 | 8319 |
| 4 | head first | 4.79 to 5.13 | 9020 | 7933 | 9468 | 8353 |
| 5 | base first | 5.44 to 5.03 | 9079 | 8302 | 9242 | 8276 |
| 6 | head first | 4.75 to 4.63 | 9058 | 8209 | 9519 | 8580 |

macOS, `full`, whole-open ms

| round | order | load before first to before last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.51 to 5.07 | 5508 | 4630 | 6102 | 5146 |
| 2 | head first | 5.65 to 5.27 | 5551 | 4451 | 5540 | 4870 |
| 3 | base first | 4.99 to 4.85 | 5590 | 4411 | 5771 | 4776 |
| 4 | head first | 5.46 to 5.56 | 5500 | 4465 | 5685 | 4955 |
| 5 | base first | 5.36 to 4.90 | 5352 | 4484 | 5540 | 4666 |
| 6 | head first | 4.61 to 4.32 | 5521 | 4523 | 5540 | 4953 |

### Retained heap (`heapUsed` after two forced GCs, `host` mode; MiB)

| | base | head |
| --- | --- | --- |
| container, visible-only | 600 MiB (599 in 2 runs, 608 in 1, 600 in 13) | 408 MiB (all 16) |
| container, full | 592 MiB | 400 MiB |
| macOS, visible-only | 602 MiB | 410 MiB |
| macOS, full | 594 MiB (605 in 1 of 6) | 402 MiB |

C3's change takes about 190 MiB (32%) off the heap the open retains. Task 4 measured 587 to 396 MB after `DocumentHost.open` of the
same file; the present figures are 10 to 15 higher on both sides (the saving is the same within a few MiB; the cause of the
offset was not isolated). Every head run gave the same figure to the MiB; base had two outlying runs (608 and 605). (`pool` mode does not measure heap.)
C3's sharing is opt-in (`shareCellStyles`) and only the server's tiles open passes it; the public `parseXlsx` keeps a style per cell, and every figure here is from that server path.

### Where this leaves the goal

Not met: about 1.2 s off the container host open and 0.9 s off the pool open against about 2 s. Head medians 9.6 s (host)
and 10.2 s (pool) in the container, 22.1 and 23.5 s at x 2.3 against the 30 s deadline. Phase differences of medians:
`initializeSavedSpills` -255 ms, `computeMetrics` -486 ms, row and cell conversion -287 ms (not attributed to C3 alone),
and -190 MiB retained; the phase differences sum to about 1 s, against 1.2 s on the whole open. C1 and C2 are a little
over the 0.6 to 0.7 s expected; the whole is less than the 2 s the spec named; the
recon's 0.7 to 1.0 s for `initializeSavedSpills` (Mac under load 7 to 8) was not what the container showed at base
(0.3 s). The largest remaining phase is the sheet's `parseXml` (4.76 s, 49% of the open), then `projectPackage` (3.67 s, of
which `readTree`, a parse of the same part, was 3.06 s in Part B's record). Reading that XML once is the design's
non-goal tier and a decision of its own. No other phase at the head is over 1 s.

### Not measured

- x86_64, and CI itself: the CI figures are the container's times x 2.3, an estimate from Part A's ratio (2.0 to 2.9).
- Other fixtures and sizes, and the corpus; only the `oneMillionSort` open.
- Part C's three changes one at a time: the phase stamps show C1's and C2's phases directly, but the -287 ms in the
  row and cell conversion was not isolated to C3 (no run with C3 alone, no GC counters).
- `readTree` inside `projectPackage` (Part B's stamps were not repeated), and `Pool.open` phases (the worker ran the
  stamped code, but the driver collected no phase timings from it); the pool figures are whole opens only.
- The first units job after a tiles open, heap inside the pool's worker, a pool with more than one worker, media on.
- The cause of the three outlier runs (33.0 s and 18.6 s base host, 17.6 s head pool); the Mac's load around them is in
  the tables, and is not shown to explain them. They are kept; the outlier-omitted head medians are given under Result.
- The instrumentation's cost to better than about 0.3 s (3 runs per copy, Mac and container).
