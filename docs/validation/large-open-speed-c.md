# Faster large-sheet open, Part C: measurement

Question: how much do Part C's three changes take off a million-row open, and is the spec's goal met: about 2 s off the
container `visible-only` open (so about 9.5 s in the container and about 22 s at CI speed, x 2.3, against the unchanged
30 s open deadline)? Base `5f66c930` (Task 1's head: the oracles are present, `src/` and `server/src` are those of
Part B's end), head `8f70590d` (Part C's head). `git diff --stat 5f66c930 8f70590d -- src server/src` touches three
files: `src/xlsx/formula/saved-spills.ts` (C1), `src/xlsx/render.ts` (C2), `src/xlsx/parse.ts` (C3). No deadline, limit,
budget or test was changed; the method is that of `large-open-speed-b.md`, "B measurement".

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
(range -6558 to 1480, the negative being the round whose head run took 17598 ms). Both outliers are single runs on a Mac
whose 1-minute load was 5.9 to 16.7 (round X1) and 5.9 to 8.5 (round 4); medians are unaffected by them, minima and
maxima are.

Head runs at or under 12000 ms: 16 of 16 for the host open, 15 of 16 for the pool open (the one over is the 17598).
In absolute terms the head's host median, 9.6 s, is close to the "about 9.5 s" the spec named; the pool median is 10.2 s.
This session's base was faster than Part B's head figure (10.8 s host and 11.1 s pool here, against 11.2 and 11.4 s in
Part B's record), so the container's absolute figure at head is not evidence for the goal; the saving is the comparison
the spec's goal states, and it is about 1.2 s.

What the three changes took, in the container (medians of the 16 host runs, ms; phase table below): `initializeSavedSpills`
299 to 44 (-255), `computeMetrics` 584 to 98 (-486), the row and cell conversion in `parseSheet` (excluding the sheet's
XML) 1223 to 936 (-287; C3's share of this was not isolated, see Not measured). Together -1028 ms of phase medians against
-1222 ms of whole-open median; the difference is inside the spread of the other phases (see the table), so the three
phases are the saving and nothing else changed. C1 and C2 together are 0.74 s, a little over the 0.6 to 0.7 s expected;
the cell conversion adds about 0.3 s that the plan did not predict (it expected C3 to save memory, not time). `full` falls by about the same amount (host
-1058 ms, pool -1130 ms in the container), since all three are in the cached parse and the sheet sizing that follows it, which both policies run.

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
0.1 s. The next biggest phase is the sheet's `parseXml`, the first of the two XML parses of the same 56 MB part
(`projectPackage`'s `readTree` is the other; Part B measured it at 3.06 s at its head, not re-measured here). That is
the "read the sheet's XML once" tier the spec named as its non-goal (about 3 to 4 s); nothing smaller on the open path
is left that would close a 0.8 s gap: the remaining phases other than those two total about 1.1 s.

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
  1-minute `uptime` load was 4.3 to 13.0 over the first container set, 5.2 to 20.3 over the extra set (the 20.3 is the
  pair with the 33-s base run), 4.3 to 5.7 over the macOS set (median 5.2); at the start of the session it read 7.1
  (8.5 and 9.0 for 5 and 15 minutes). The container VM's `/proc/loadavg` 1-minute was 1.4 to 2.4 (first set; 1.55 before
  the first run) and 1.2 to 3.6 (extra set). Each run's loads are in the tables.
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

Medians of separate rows do not add exactly; the base's maxima come from the single slow round (X1). The `full` policy,
same phases, container, 6 runs each, ms (base / head): `projectPackage` 0 / 0 (`full` runs no projection); cached parse
5902 / 5336; `parseXml` 4342 / 4399; row and cell conversion 1103 / 854; `initializeSavedSpills` 292 / 39;
`computeMetrics` 543 / 98; open rest 548 / 102; whole open 6497 / 5439. macOS, `visible-only`, 6 runs each (base /
head): `projectPackage` 3214 / 3230; cached parse 5392 / 4912; `parseXml` 4066 / 4074; row and cell conversion 970 / 715;
`initializeSavedSpills` 256 / 38; `computeMetrics` 477 / 90; open rest 480 / 93; whole open 9068 / 8256. macOS `full`:
cached parse 4992 / 4361; row and cell conversion 996 / 693; `initializeSavedSpills` 263 / 45; `computeMetrics`
503 / 112; whole open 5514 / 4474.

Reading:

1. The `parseXml` of the sheet and `projectPackage` do not change (4849 to 4756 ms and 3738 to 3666 ms are inside the
   spread of both sides), as expected: Part C did not touch them. The one-sheet workbook's "parse rest" is 10 ms.
2. The change is in three places and they add up as written under Result. `initializeSavedSpills` and `computeMetrics`
   fall to the ranges Tasks 2 and 3 measured in isolation (230-300 to 29-47 ms; 412-530 to 66-123 ms), here 299 to 44 and
   584 to 98 in the container.
3. The row and cell conversion falls by 287 ms in the container (23%) and 255 on the Mac for `visible-only`, and by 249
   (container) and 303 (Mac) for `full`. Task 4 expected C3
   to be a memory change, not a speed one; fewer per-cell objects to allocate and collect is a plausible reading of the
   speed-up, not something isolated here (no GC counters, no run of C3 on its own).
4. The base's maxima in the container table come from the single round X1, the base run that took 33 s while the Mac's
   load was 16.7; its phases scale together (`parseXml` 16.6 s), so it is a slow machine, not a phase.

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

Per-run values (`DocumentHost.open` and `Pool.open`, ms; load is the Mac's 1-minute `uptime` and, for the container, the
VM's `/proc/loadavg`, at the first and last run of the round, written Mac/VM):

Container, `visible-only`, whole-open ms

| round | order | load | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 7.08/1.55 to 9.00/1.48 | 11676 | 9607 | 11348 | 9868 |
| 2 | head first | 7.91/1.47 to 8.38/1.47 | 11001 | 9377 | 11429 | 10403 |
| 3 | base first | 5.66/1.48 to 4.82/1.86 | 10351 | 10058 | 11092 | 10246 |
| 4 | head first | 5.91/1.88 to 8.49/2.05 | 18568 | 9327 | 11040 | 17598 |
| 5 | base first | 9.91/1.68 to 7.96/1.60 | 10481 | 9454 | 10256 | 9699 |
| 6 | head first | 6.59/2.34 to 6.26/2.20 | 9912 | 9193 | 10664 | 10076 |

Container, `full`, whole-open ms

| round | order | load | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 8.87/1.48 to 8.91/1.50 | 7052 | 5538 | 6458 | 5371 |
| 2 | head first | 6.51/1.77 to 6.15/1.57 | 6623 | 5839 | 6328 | 5538 |
| 3 | base first | 4.84/1.80 to 4.94/2.05 | 6642 | 5421 | 6413 | 5642 |
| 4 | head first | 12.03/1.95 to 11.71/1.88 | 6371 | 5457 | 6740 | 5280 |
| 5 | base first | 7.44/1.95 to 6.96/2.00 | 6056 | 5334 | 6571 | 5339 |
| 6 | head first | 6.06/2.43 to 6.06/2.32 | 6065 | 5405 | 6628 | 5396 |

Container, extra visible-only rounds, whole-open ms

| round | order | load | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.91/2.03 to 16.70/1.86 | 32985 | 11970 | 11100 | 10398 |
| 2 | head first | 14.43/2.12 to 13.75/1.94 | 10836 | 9131 | 10875 | 10362 |
| 3 | base first | 11.40/1.67 to 9.05/1.45 | 10522 | 9614 | 11003 | 9910 |
| 4 | head first | 7.87/1.32 to 7.35/1.35 | 11161 | 9369 | 11431 | 10058 |
| 5 | base first | 6.87/1.25 to 6.10/1.65 | 10828 | 10066 | 12139 | 10670 |
| 6 | head first | 5.83/2.09 to 5.62/1.93 | 10601 | 9875 | 11497 | 10156 |
| 7 | base first | 5.23/2.10 to 5.90/2.61 | 11921 | 9542 | 11108 | 9975 |
| 8 | head first | 5.93/3.27 to 5.73/3.51 | 10613 | 9890 | 11156 | 10813 |
| 9 | base first | 5.42/2.65 to 6.32/3.22 | 11809 | 10443 | 11634 | 10882 |
| 10 | head first | 6.32/2.72 to 5.95/2.34 | 10787 | 10217 | 11345 | 9944 |

macOS, `visible-only`, whole-open ms

| round | order | load | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.56 to 5.39 | 9527 | 8458 | 9305 | 8530 |
| 2 | head first | 5.55 to 5.40 | 9153 | 8148 | 9022 | 8581 |
| 3 | base first | 5.09 to 4.98 | 8962 | 8342 | 9528 | 8319 |
| 4 | head first | 4.95 to 5.32 | 9020 | 7933 | 9468 | 8353 |
| 5 | base first | 5.44 to 5.03 | 9079 | 8302 | 9242 | 8276 |
| 6 | head first | 4.69 to 4.65 | 9058 | 8209 | 9519 | 8580 |

macOS, `full`, whole-open ms

| round | order | load | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 5.51 to 5.07 | 5508 | 4630 | 6102 | 5146 |
| 2 | head first | 5.60 to 5.47 | 5551 | 4451 | 5540 | 4870 |
| 3 | base first | 4.99 to 4.85 | 5590 | 4411 | 5771 | 4776 |
| 4 | head first | 5.51 to 5.44 | 5500 | 4465 | 5685 | 4955 |
| 5 | base first | 5.36 to 4.90 | 5352 | 4484 | 5540 | 4666 |
| 6 | head first | 4.48 to 4.44 | 5521 | 4523 | 5540 | 4953 |

### Retained heap (`heapUsed` after two forced GCs, `host` mode)

| | base | head |
| --- | --- | --- |
| container, visible-only | 600 MB (599 in 2 runs, 608 in 1, 600 in 13) | 408 MB (all 16) |
| container, full | 592 MB | 400 MB |
| macOS, visible-only | 602 MB | 410 MB |
| macOS, full | 594 MB (605 in 1 of 6) | 402 MB |

C3 takes about 190 MB (32%) off the heap the open retains. Task 4 measured 587 to 396 MB after `DocumentHost.open` of the
same file; the present figures are 10 to 15 MB higher on both sides (the saving is the same within a few MB; the cause of the
offset was not isolated). Every head run gave the same figure to the MB; base had two outlying runs (608 and 605). (`pool` mode does not measure heap.)

### Where this leaves the goal

Not met: about 1.2 s off the container host open and 0.9 s off the pool open against about 2 s. Head medians 9.6 s (host)
and 10.2 s (pool) in the container, 22.1 and 23.5 s at x 2.3 against the 30 s deadline. The three changes are what
their tasks said they were (C1 -255 ms, C2 -486 ms, C3 -287 ms of cell conversion plus -190 MB retained) and together
come to about 1 s of phase time, more than the 0.6 to 0.7 s expected, less than the 2 s the spec's recipe named; the
recon's 0.7 to 1.0 s for `initializeSavedSpills` (Mac under load 7 to 8) was not what the container showed at base
(0.3 s). To get the rest, the next biggest phase is the sheet's `parseXml` (4.76 s, 49% of the open), then
`projectPackage` (3.67 s, mostly its own parse of the same part); that is the design's "read the sheet's XML once"
tier, a decision of its own. Nothing else at the head is over 1 s.

### Not measured

- x86_64, and CI itself: the CI figures are the container's times x 2.3, an estimate from Part A's ratio (2.0 to 2.9).
- Other fixtures and sizes, and the corpus; only the `oneMillionSort` open.
- Part C's three changes one at a time: the phase stamps give C1 and C2 directly (their phases), but C3's effect on
  the row and cell conversion (-287 ms) is read from the phase it sits in, not from a run with C3 alone.
- `readTree` inside `projectPackage` (Part B's stamps were not repeated), and `Pool.open` phases (the pool's worker
  was not instrumented); the pool figures are whole opens only.
- The first units job after a tiles open, heap inside the pool's worker, a pool with more than one worker, media on.
- The cause of the two outlier runs (33.0 s base host, 17.6 s head pool) beyond the Mac's load at the time (16.7 and
  8.5); they are kept in the tables and the medians do not depend on them.
- The instrumentation's cost to better than about 0.3 s (3 runs per copy, Mac and container).
