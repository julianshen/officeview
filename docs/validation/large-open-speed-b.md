# Large-open speed, Part B: validation

Spec: `docs/superpowers/specs/2026-11-28-large-open-speed-design.md`. Task 6 wrote the B5 section below; Task 7's
measurement of Part B (base against head, phases, whole opens, heap, the target and the CI estimate) is the last section.

## B5: pool overhead

Question: after Part A, a visible-only million-row `Pool.open` took about 25.6 s in the Linux container against about
20.9 s for an in-process `DocumentHost.open`, so about 4.7 s of "pool overhead" nobody had explained (Part A's own table has 24297 against 20866 ms as 3-run medians). Where does it go?

**Answer.** At the Part B head (`5d11d9e9`) the pool adds nothing measurable to this open: its own work (worker start,
copying the bytes, the reply) is about 0.1 s of 13 s, and 23 interleaved pairs put `Pool.open` minus `DocumentHost.open` at
a median of +87 ms (mean +153 ms, 12 of 23 positive), inside a spread of about 4 s. At Part A's head (`1e19c886`) there
was a real gap, but about 1.3 s (median of 12 pairs; mean 1.9 s; 10 of 12 positive), not 4.7 s, and all of it was inside
the worker's `host.open`: the same open ran 6 to 10% slower on a worker thread than on the main thread. It is not
distinguishable from zero at the Part B head. The pool's plumbing is not where it was, so no production code changed;
the cause of the worker-side slowdown at Part A's head was not isolated (see "The same measurement at Part A's head").

### Method

- Fixture: `oneMillionSort()`, 7,970,544 bytes (the Part A and Stage 4c file, written once and used for every run), policy
  `visible-only`, `sheetMode: 'tiles'`.
- Container: OrbStack, ubuntu 24.04 aarch64, 14 vCPU, Bun 1.4.5, node-canvas libraries, `--privileged --init`, non-root,
  `bun install --frozen-lockfile` in a copy of the head (Part A's recipe, "Setup"). It is arm64; CI is x86_64.
- Instrumentation lived only in a scratch copy of the tree inside the container; the repo is untouched. It takes
  `performance.timeOrigin + performance.now()` stamps on both threads, which share one clock (the unaccounted column
  below is within +-1 ms apart from one outlier of -6 ms):
  - pool thread: `Pool` constructed; `new Worker` called (`worker-start.ts`); the worker's first message arrives
    (loaded); just before `post(open)`; each reply received;
  - worker: the first module of the graph evaluates; the whole graph (including `new DocumentHost()`) has evaluated;
    each message received; just before and after `host.open`; just before `postMessage` of the reply.
- Each run is a fresh process: `new Pool({ workers: 1 })`, then one `Pool.open` timed from the constructor (as Part A
  measured it, so it includes the worker's start), against a fresh process that times one in-process
  `new DocumentHost().open` (its module import is outside the timing, as is the pool's).
- 17 pairs, interleaved one at a time: 7 as host-then-pool, 6 as pool-then-host (order flipped to rule out ordering
  bias), 4 as a host2/pool2 pair (their first open is used here; their second is the warm check below). The Mac's
  `uptime` 1-minute load is recorded per run; it was 5.6 to 12.8 (other agents' work). The container's own load was
  about 1 to 2 (a single open uses 1 to 2 cores); the 14 vCPU were not the limit.

### Per-run results, ms

| # | order | Mac load (1 min), host / pool | `DocumentHost.open` | `Pool.open` (from `new Pool`) | worker start | clone + post | worker `host.open` | reply | unaccounted |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | host, pool | 7.38 / 6.86 | 15661 | 15400 | 108 | 5 | 15288 | 1 | -2 |
| 2 | host, pool | 7.26 / 7.30 | 13915 | 13714 | 130 | 7 | 13576 | 1 | 0 |
| 3 | host, pool | 6.88 / 6.61 | 12598 | 13213 | 101 | 5 | 13106 | 1 | 0 |
| 4 | host, pool | 6.38 / 7.09 | 14673 | 12417 | 94 | 5 | 12317 | 1 | 0 |
| 5 | host, pool | 7.00 / 6.04 | 11867 | 11760 | 97 | 3 | 11659 | 0 | 1 |
| 6 | host, pool | 5.88 / 6.99 | 13637 | 13231 | 103 | 3 | 13124 | 1 | 0 |
| 7 | host, pool | 7.96 / 7.64 | 12881 | 12881 | 96 | 4 | 12781 | 1 | -1 |
| 8 | pool, host | 6.60 / 6.39 | 15050 | 12791 | 94 | 8 | 12688 | 1 | 0 |
| 9 | pool, host | 12.61 / 12.82 | 12905 | 14450 | 98 | 6 | 14345 | 1 | 0 |
| 10 | pool, host | 10.92 / 11.66 | 12767 | 15754 | 93 | 5 | 15654 | 1 | 1 |
| 11 | pool, host | 9.88 / 11.06 | 13251 | 12314 | 90 | 4 | 12219 | 1 | 0 |
| 12 | pool, host | 9.05 / 8.73 | 12639 | 13227 | 91 | 4 | 13130 | 1 | 1 |
| 13 | pool, host | 8.41 / 8.67 | 13616 | 13553 | 97 | 7 | 13448 | 1 | 0 |
| 14 | host2, pool2 | 6.38 / 6.33 | 12969 | 13056 | 115 | 8 | 12938 | 1 | -6 |
| 15 | host2, pool2 | 6.27 / 5.63 | 12696 | 13877 | 98 | 6 | 13773 | 1 | -1 |
| 16 | host2, pool2 | 5.79 / 6.59 | 12323 | 12565 | 99 | 5 | 12461 | 1 | -1 |
| 17 | host2, pool2 | 8.20 / 7.42 | 12386 | 11853 | 101 | 8 | 11744 | 0 | 0 |

Spread over the 17 runs (min / median / max, ms):

| | min | median | max |
| --- | --- | --- | --- |
| `DocumentHost.open` (in-process) | 11867 | 12905 | 15661 |
| `Pool.open` from `new Pool` | 11760 | 13213 | 15754 |
| worker `host.open` (inside the pool open) | 11659 | 13106 | 15654 |
| worker start (constructor to first message) | 90 | 98 | 130 |
| clone and post of the 8 MB bytes to the worker | 3 | 5 | 8 |
| reply (worker `postMessage` to the pool's handler) | 0 | 1 | 1 |

The median `Pool.open` minus the median `DocumentHost.open` is +308 ms over all 17 (paired per run: median -63 ms, 7 of 17
positive). Over runs 1 to 13 (the plain host and pool pairs) the difference of the two medians is -24 ms (13227 against
13251), which is not a paired figure; the paired per-run median over those 13 is -107 ms. All of these sit inside the
run-to-run spread, and none is a pool cost. Adjacent runs differ by more than the
whole claimed overhead in both directions: run 4 has the host open 2.3 s slower than the pool's, run 10 has the pool's
3.0 s slower than the host's.

### The split, and how it sums

Median of the 17, ms. Medians of separate columns do not add exactly (98 + 5 + 13106 + 1 = 13210 against 13213); the
"unaccounted" column above is the per-run remainder, and it is within +-1 ms except one run at -6 ms.

| piece | ms | share of the pool open |
| --- | --- | --- |
| worker start (below) | 98 | 0.7% |
| bytes: structured clone and post | 5 | 0.04% |
| worker idle before `host.open` (message received to `host.open` start) | 0 | 0 |
| worker `host.open` | 13106 | 99.2% |
| reply (small `OpenResult`: one sheet's unit, names, diagnostics) | 1 | 0.01% |
| unaccounted | 0 | 0 |

Worker start (median 98 ms): `new Worker` to the first module evaluated 83 ms (Bun resolves and transpiles the graph,
and the napi preload), evaluating the graph 11 ms, the init round trip about 0. The worker is started when the pool is
constructed (and again for a replacement worker), so a `Pool.open` on a running pool does not include it. The remaining cost, the clone, is 1.9 ms for `structuredClone` of the same bytes in isolation, plus
scheduling.

Worker `host.open` against the in-process one: medians 13106 and 12905, ranges overlapping (11659 to 15654 and 11867 to
15661). Two checks that the worker does not make the open itself slower:

- A cold worker against a warm one, and heap pressure: opening a second, different document in the same process (4 runs
  each). In-process: 12969, 12696, 12323, 12386 for the first and 15722, 14754, 12896, 16666 for the second. In the
  pool's worker: 12938, 13773, 12461, 11744 for the first and 15876, 20121, 13955, 12776 for the second. A warm second
  open is not faster in either (two million-row documents resident; one `ps` sample during a first pool open showed 3.5 GB resident), and
  the worker and the in-process runs are the same within the spread.
- Worker versus main thread startup of the module graph: the in-process run's import of `render.ts` took 101 to 139 ms
  over the 13 single host runs (outside its timing); the worker's 90 to 130 ms is the same load.

### Candidate pieces, one by one

| candidate | measured | verdict |
| --- | --- | --- |
| copying or transferring the bytes to the worker | 3 to 8 ms (structured clone of 8 MB); transferring would save about 5 ms but detaches the buffer the pool keeps in `sources` for a re-open after recycle, so it is not a free change | not worth it |
| worker start and module load | 90 to 130 ms, once, at pool construction | real but small; paid at pool construction, and again whenever a worker is replaced (a recycle after 256 pages, a retire after a timeout) |
| admit or hash done on both sides | `ws.ts` runs `admit` (0.4 ms) and `docRefOf` (2.9 ms) on the pool thread, and `host.open` runs `admit` again in the worker (0.4 ms); the doc ref is a SHA-256 plus HMAC and is not repeated | about 0.4 ms of duplication; not worth a change |
| the reply | 0 to 1 ms (the `OpenResult` is small) | nothing |
| worker-side GC pressure and a cold worker | the worker's `host.open` matches the in-process one (above) | nothing |

### The same measurement at Part A's head

The brief's 4.7 s was measured at Part A's head. To see whether it was ever there, the same two opens were run on a
`git archive` of `1e19c886` (Part A's measured head), `bun install --frozen-lockfile`, interleaved with the Part B head,
order flipped on alternate pairs (6 pairs, totals only, no instrumentation; ms). `1e19c886` is not Part A's final head:
`8af8530f`, Part B's base, adds Task 4 on top (`git diff --stat 1e19c886 8af8530f -- server/src`: `pool.ts`, `render.ts`,
`render-worker.ts`). That is the units-prepare step for units jobs, a test-only hang seam in the lazy parse, and one
bookkeeping `Set` update after a pool open (`slot.prepared.add`); it does not touch `projectPackage`, the parse or the
open's reply, so the Part A head figures here stand for B's base in the pool's open path, but they were not re-measured at
`8af8530f` (Task 7 below does that):

| # | order | Mac load (1 min) | Part A head: host | Part A head: pool | Part B head: host | Part B head: pool |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | host, pool | 2.08 to 3.16 | 22545 | 24082 | 11181 | 11337 |
| 2 | pool, host | 4.68 to 4.37 | 23531 | 24346 | 11300 | 12176 |
| 3 | host, pool | 4.76 to 4.90 | 24233 | 24195 | 13263 | 11746 |
| 4 | pool, host | 4.89 to 4.76 | 23219 | 24535 | 11830 | 13811 |
| 5 | host, pool | 4.63 to 3.86 | 22085 | 23374 | 10967 | 11651 |
| 6 | pool, host | 4.45 to 4.53 | 19881 | 26110 | 10593 | 11704 |

Pool minus host, per pair: Part A's head +1537, +815, -38, +1316, +1289, +6229 (median +1303); Part B's head +156, +876,
-1517, +1981, +684, +1111 (median +780; with the 17 pairs above, 23 pairs, median +87).

Then 6 more pairs at Part A's head with the same stamps as above (ms):

| # | order | Mac load (1 min), host / pool | `DocumentHost.open` | `Pool.open` | worker start | clone + post | worker `host.open` | reply |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | host, pool | 3.87 / 4.19 | 21659 | 22906 | 103 | 6 | 22796 | 1 |
| 2 | pool, host | 5.01 / 4.60 | 23255 | 23238 | 87 | 4 | 23145 | 1 |
| 3 | host, pool | 9.13 / 8.35 | 20079 | 23438 | 92 | 3 | 23342 | 1 |
| 4 | pool, host | 6.66 / 7.22 | 20801 | 22773 | 92 | 4 | 22677 | 1 |
| 5 | host, pool | 5.93 / 5.26 | 20965 | 26299 | 93 | 6 | 26201 | 1 |
| 6 | pool, host | 4.60 / 4.20 | 20031 | 20186 | 95 | 9 | 20081 | 0 |

Pool minus host here: +1247, -17, +3359, +1972, +5334, +155 (median +1610). Over all 12 pairs at Part A's head: median
+1303, mean +1933, 10 positive. At that head the host open has a median of 20.9 to 22.9 s and the pool open 23.1 to
24.3 s (the two sets of six). The pool's own pieces are the same as at the Part B head (start 87 to 103 ms, clone 3 to 9
ms, reply 0 to 1 ms), so the gap at Part A's head is the worker's `host.open` itself (median 22971 against 20883
in-process in the instrumented six).

What this says and does not say:

- The unexplained part of the gap is not in the pool's plumbing (start, copy, post, reply, admit, hash): those total
  about 0.1 s at both heads.
- At Part A's head the open ran about 1.3 to 2 s (6 to 10%) slower in the worker than in-process; at the Part B head the
  difference is not distinguishable from zero. Part B's Tasks 1 to 5 took the in-process open from about 21 to 23 s to
  about 11 to 13 s here (the Mac was also less loaded than in Part A's record), so the gap shrank with the work. An
  allocation-heavy phase (the strip that Tasks 1 to 4 made copy less) is a likely place for a worker's separate heap
  to cost more. That is a reading of the numbers, not something measured here: no GC counters were taken, so the cause
  was not isolated.
- The 4.7 s itself was not reproduced at either head. Single pairs reached +6.2 s (Part A head, run 6) and +5.3 s, so a
  single pair, or a 3-run median on a busy Mac, can show it.

### Conclusion

At the Part B head the pool adds about 0.1 s to a million-row visible-only open of 13 s: 98 ms of worker start, 5 ms to
copy the bytes, 1 ms to reply, and no measurable slowdown of the open inside the worker (23 pairs, median +87 ms). No
pool piece is plain waste, so there is no fix and no new test; the pool tests and the full server suite were not run
for this task, since no production file changed.

**Brought back to the owner:** the 4.7 s in the Part A report was not reproduced at either head. At Part A's head about
1.3 s (median) was real and sat in the worker's `host.open`, not in the pool's plumbing; at this head it is not
distinguishable from noise. The cost of a million-row open is the parse and projection inside `host.open`, the same in a
worker and in-process; the next lever is there, not in the pool.

Not verified: x86_64 (the container is arm64); the cause of the worker-side slowdown at Part A's head (no GC counters);
the `full` policy and other sizes (the pool's fixed costs do not depend on either); a pool with more than one worker or
with media on (a worker's init then also carries the media config).

## B measurement: the strip without the waste

Question: how much do Part B's Tasks 1 to 5 take off a visible-only open of the million-row fixture, and is the spec's
target met: at most 12 s in the Linux container, i.e. about 25 to 28 s at CI speed (x 2.3) against the unchanged 30 s
open deadline? Base `8af8530f` (Part A's final head, B's base), head `81efd0c0` (the code is that of `5d11d9e9`; the
commits after it are docs). No deadline, limit or budget was changed.

### Result

**The target is met on this session's figures, with a thin margin that depends on the machine's state.** Container,
`visible-only`, 16 interleaved base/head pairs (min / median / max, ms):

| | base `8af8530f` | head `81efd0c0` | change (median) |
| --- | --- | --- | --- |
| `DocumentHost.open` | 19105 / 20466 / 23851 | 10420 / 11199 / 13217 | -9267 (-45%) |
| `Pool.open` | 19848 / 22004 / 29977 | 10678 / 11436 / 11909 | -10568 (-48%) |

Head runs at or under 12000 ms: 15 of 16 for the host open (the one over, 13217, ran while the Mac's 1-minute load climbed to 9.2) and
16 of 16 for the pool open. The margin at the median is 0.8 s (host) and 0.6 s (pool), 5 to 7%. The base pool open's
slowest run, 29977 ms, was 23 ms from the pool's 30 s open deadline.

The target was fixed before the second set of rounds was looked at: this session's median, host and pool separately, and
the count of runs at or under 12 s. The first 6 rounds gave host 11244 and pool 11602 (6 of 6 and 6 of 6 under 12 s), the
10 extra rounds gave host 10880 and pool 11276 (9 of 10 and 10 of 10); the 16 are pooled above because they are one
recipe in one container on one afternoon. This is not a robust result: Task 6's measurement of the same code in a busier session (Mac load 5.6 to 12.8; code
identical, `5d11d9e9`) gave a host median of 12905 ms (11867 to 15661, 17 runs) and a pool median of 13213 ms, which
is outside the target. Those are cited as context, not pooled with these; why the two sessions differ by about 1.7 s at
the same code was not isolated (the container's own load was about 1 to 2.8 in both).

**CI estimate (x 2.3, as Part A; 4c measured 2.0 to 2.9), against the 30 s deadline.** An estimate, not a measurement:

| visible-only, container median | container | x 2.3 | x 2.0 to x 2.9 |
| --- | --- | --- | --- |
| `DocumentHost.open`, base | 20.5 s | 47 s | 41 to 59 s |
| `DocumentHost.open`, head | 11.2 s | 25.8 s | 22.4 to 32.5 s |
| `Pool.open`, base | 22.0 s | 50.6 s | 44 to 64 s |
| `Pool.open`, head | 11.4 s | 26.3 s | 22.9 to 33.2 s |

At x 2.3 the head's pool open is 3.7 s (12%) under the 30 s deadline; its slowest run here, 11909 ms, is 27.4 s. At the
top of the observed ratio range (x 2.9) the head is over 30 s, and Task 6's median (13213 ms) at x 2.3 is 30.4 s. So the
open is expected to fit the deadline at CI speed on a quiet runner, and is not guaranteed to on a slow or busy one.
No deadline was changed.

### Setup

- Fixture: `oneMillionSort()`, 7,970,544 bytes (the Part A and B5 file, one copy used for every run), `sheetMode: 'tiles'`,
  policy `visible-only` and `full`.
- Base: a detached worktree at `8af8530f`; head: `81efd0c0` by `git archive`. Both were copied to a scratch directory
  and instrumented there (see below); the repository is untouched. `git diff --stat 8af8530f 81efd0c0 -- server/src`
  touches only `policy.ts` and `policy/{docx,pptx,tree,visibility-scan,xlsx}.ts`, so `render.ts` and the pool are the same
  at both.
- macOS: darwin-arm64, Bun 1.4.5, 14 cores, dependencies from the main checkout's `node_modules` (same lockfile).
- Container: OrbStack, ubuntu 24.04, aarch64, 14 vCPU, Bun 1.4.5, node-canvas libraries, `--privileged --init`, non-root,
  `bun install --frozen-lockfile` in each copy (Part A's recipe). Freshly created for this task and removed afterwards.
  It is arm64; CI is x86_64.
- Each run is a fresh process. Runs were interleaved one at a time, order flipped each round (base first in odd rounds,
  head first in even): per round, for each policy, host base/head then pool base/head. 6 rounds on each of macOS and the
  container for both policies, then 10 more container rounds for `visible-only` only (after the first looked close to the
  target). The host is shared and was not idle: the Mac's 1-minute `uptime` load was 3.1 to 11.2 across the runs (other
  agents' work); the container VM's own load
  was 0.2 to 2.8. The load of each run is in the tables. The interleaving is what keeps the pairs comparable; the
  session-to-session spread is larger than some of the changes (see Result).
- `host`: `new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })` in-process, timed (module import outside
  the timing); `engineParses === 0` after it (true in all 68 host runs); then `Bun.gc(true)` twice and
  `process.memoryUsage().heapUsed`. `pool`: `new Pool({ workers: 1 })`, then one `Pool.open` timed from just after the
  constructor (as Part A's `phases.ts` and B5's `openFromNew`: it includes the worker's start, about 0.1 s), one process
  per open.
- Phases come from the same `host` runs, by stamps in the scratch copies: `performance.now()` around `OfficePackage.load`,
  `projectPackage` and the cached parse in `DocumentHost.open`, and around each step inside `project()` in `policy.ts`
  (reading part bytes, `readTree`, at base the initial `writeTree` of every tree, the format projection plus relationship
  cleanup, `scanVisibility`, `purgeUnusedSharedStrings`, the zip build loop, `zip.generateAsync`, loading the generated
  archive). Whole-open figures are therefore from the instrumented copies. They add a few dozen stamps per open; checked
  on the Mac only: 3 uninstrumented runs of the repository head gave 9361, 9447 and 9357 ms against 8977, 9247 and 9432 ms
  for the instrumented copy, alternating, so no cost is visible there (not checked in the container).
- "rest" is the open minus the package load, `projectPackage` and the parse: `admit`, the sheet metrics for the unit
  sizes, `dropCache`, the media table and the like. It was not broken down further.
- The format-projection step (`projectXlsx` and the relationship and content-type cleanup, labelled "projection rules"
  below) is not `projectPackage`; `projectPackage` is the whole of reading, projection rules, scan, serialize and zip.

### Phases, container, `visible-only`, `DocumentHost.open`, ms: median (min to max) of 16 runs each

| phase | base | head |
| --- | --- | --- |
| package load (`OfficePackage.load`) | 4 (4-6) | 4 (4-7) |
| `projectPackage`, whole | 12542 (11837-13270) | 3776 (3660-4547) |
| - read part bytes | 82 (72-103) | 80 (72-137) |
| - `readTree` (XML to tree) | 7187 (6652-7563) | 3063 (2970-3581) |
| - initial `writeTree` of every tree | 1235 (1049-1587) | not done |
| - projection rules | 1046 (946-1287) | 468 (443-581) |
| - `scanVisibility` | 1096 (860-1278) | 116 (110-138) |
| - serialize and `zip.file` loop | 1280 (1094-1694) | 43 (34-84) |
| - `zip.generateAsync` | 654 (607-686) | 14 (3-21) |
| - load of the generated archive | 2 (2-3) | 2 (2-4) |
| cached parse (`parseXlsx`, `'cached'`) | 7080 (6610-10441) | 6723 (6159-8087) |
| rest | 642 (571-913) | 580 (524-778) |
| whole `DocumentHost.open` | 20466 (19105-23851) | 11199 (10420-13217) |

The sub-steps of `projectPackage` sum to the whole within 3 ms in every run (the unlabelled remainder has median 1 ms);
medians of separate columns do not add exactly.

macOS, same table, 6 runs each, ms: `projectPackage` 10870 (10389-11353) to 3272 (3259-3310); `readTree` 6016 to 2565;
initial `writeTree` 1110 to none; projection rules 956 to 470; `scanVisibility` 868 to 118; serialize and `zip.file`
1156 to 40; `zip.generateAsync` 608 to 14; cached parse 5941 (5155-9163) to 5359 (5214-5496); rest 626 to 480; whole
open 17420 (16449-21300) to 9160 (8954-9296).

Reading:

1. The 9.3 s the head takes off the container host open is `projectPackage`: 12.5 s to 3.8 s (-8.8 s). Inside it,
   `readTree` falls 4.1 s, the initial serialization of every tree (1.2 s) is gone, `scanVisibility` falls 1.0 s,
   the serialize and zip-file loop 1.2 s (untouched parts keep their compressed streams), `zip.generateAsync` 0.6 s,
   and the projection rules 0.6 s.
2. The cached parse did not change in code. Its medians (7.1 s base, 6.7 s head in the container; 5.9 s and 5.4 s on the
   Mac) differ by less than the spread of either side, so no gain is claimed for it. The cause of its run-to-run spread
   (6.6 to 10.4 s at base, 6.2 to 8.1 s at head) was not isolated. A single early smoke run on the Mac showed 8.9 s
   against 5.4 s; the six-run medians above (5.9 against 5.4 s) say that was spread.
3. At the head the open is 60% parse (6.7 s), 34% `projectPackage` (3.8 s, of which `readTree` 3.1 s), 5% rest (0.6 s).
   `readTree` plus the parse's own XML reading make the package's XML parsed twice for the big sheet; that is a reading
   of the code and of Part A's M2 (about 3.7 to 4.4 s of the parse is shared reading and XML parsing), not something
   measured here.

### Whole opens, ms: min / median / max

Container (all `visible-only` rows: 16 interleaved pairs; `full`: 6 pairs):

| | base | head |
| --- | --- | --- |
| `DocumentHost.open`, visible-only | 19105 / 20466 / 23851 | 10420 / 11199 / 13217 |
| `Pool.open`, visible-only | 19848 / 22004 / 29977 | 10678 / 11436 / 11909 |
| `DocumentHost.open`, full | 6326 / 6578 / 6903 | 6382 / 6536 / 7302 |
| `Pool.open`, full | 6491 / 6748 / 7028 | 6320 / 6768 / 7110 |

macOS (6 interleaved pairs each):

| | base | head |
| --- | --- | --- |
| `DocumentHost.open`, visible-only | 16449 / 17420 / 21300 | 8954 / 9160 / 9296 |
| `Pool.open`, visible-only | 16872 / 18468 / 19831 | 9382 / 9486 / 9585 |
| `DocumentHost.open`, full | 5391 / 5506 / 5579 | 5424 / 5443 / 5526 |
| `Pool.open`, full | 5525 / 5938 / 6104 | 5451 / 5759 / 5949 |

`full` does not run the projection, so B has nothing to change there and the numbers show no change (the cached parse
is 6.0 s in the container and 4.9 s on the Mac at both; the rest is the package load and the same 0.5 s of other work).

Per-run values (`DocumentHost.open` and `Pool.open`, ms; the load is the Mac's 1-minute `uptime` and, for the container,
the VM's `/proc/loadavg`, at the first and last run of the round):

Container, rounds 1 to 6, `visible-only`, whole-open ms

| round | order | load, first to last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 2.87/0.38 to 2.76/1.35 | 21673 | 11669 | 21404 | 11580 |
| 2 | head first | 4.14/2.14 to 4.20/1.88 | 20459 | 11257 | 27441 | 11719 |
| 3 | base first | 6.04/2.35 to 6.86/1.88 | 21464 | 11232 | 29977 | 11402 |
| 4 | head first | 5.46/2.22 to 5.28/2.35 | 19369 | 11196 | 20683 | 11625 |
| 5 | base first | 4.92/2.12 to 5.22/2.34 | 20472 | 11869 | 24275 | 11134 |
| 6 | head first | 3.81/2.26 to 3.96/1.83 | 23175 | 11176 | 22934 | 11686 |

Container, rounds 1 to 6, `full`, whole-open ms

| round | order | load, first to last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 3.20/1.74 to 3.85/1.88 | 6672 | 6433 | 6997 | 6320 |
| 2 | head first | 6.15/2.32 to 5.98/2.21 | 6589 | 7302 | 6491 | 6925 |
| 3 | base first | 7.51/1.74 to 6.36/2.60 | 6326 | 6867 | 6729 | 6883 |
| 4 | head first | 4.95/1.79 to 4.80/2.23 | 6418 | 6558 | 6596 | 7110 |
| 5 | base first | 4.79/2.21 to 3.96/1.86 | 6903 | 6382 | 7028 | 6627 |
| 6 | head first | 5.49/1.55 to 5.37/1.50 | 6567 | 6515 | 6766 | 6654 |

Container, extra rounds X1 to X10, `visible-only`, whole-open ms

| round | order | load, first to last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 4.14/0.19 to 3.69/1.03 | 20131 | 10645 | 22394 | 11093 |
| 2 | head first | 3.49/1.14 to 3.41/1.54 | 19872 | 10499 | 21528 | 11204 |
| 3 | base first | 3.20/2.23 to 3.27/1.76 | 19105 | 10756 | 20378 | 11017 |
| 4 | head first | 3.06/1.62 to 3.40/1.66 | 20864 | 10440 | 21716 | 11471 |
| 5 | base first | 4.55/1.61 to 4.35/1.24 | 20191 | 11305 | 19848 | 10678 |
| 6 | head first | 4.21/1.31 to 4.24/1.26 | 20127 | 11202 | 21812 | 11690 |
| 7 | base first | 4.77/1.16 to 4.68/1.21 | 19664 | 11005 | 21604 | 11909 |
| 8 | head first | 6.16/1.20 to 5.87/1.14 | 21173 | 11322 | 23482 | 11348 |
| 9 | base first | 5.14/1.07 to 9.21/1.88 | 23851 | 13217 | 22197 | 11189 |
| 10 | head first | 7.60/2.19 to 6.92/2.82 | 21011 | 10420 | 22787 | 11864 |

macOS, `visible-only`, whole-open ms

| round | order | load, first to last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 4.92 to 7.18 | 21300 | 9248 | 18253 | 9585 |
| 2 | head first | 6.36 to 6.18 | 17406 | 9296 | 19540 | 9499 |
| 3 | base first | 6.07 to 7.09 | 17434 | 8992 | 19831 | 9427 |
| 4 | head first | 5.07 to 4.67 | 16449 | 9125 | 18683 | 9473 |
| 5 | base first | 4.26 to 4.67 | 20067 | 8954 | 16872 | 9382 |
| 6 | head first | 4.07 to 4.49 | 16497 | 9194 | 17891 | 9532 |

macOS, `full`, whole-open ms

| round | order | load, first to last run of the round | host base | host head | pool base | pool head |
| --- | --- | --- | --- | --- | --- | --- |
| 1 | base first | 7.15 to 7.04 | 5499 | 5444 | 5525 | 5775 |
| 2 | head first | 6.36 to 6.02 | 5514 | 5524 | 5968 | 5451 |
| 3 | base first | 6.62 to 5.74 | 5516 | 5424 | 5907 | 5743 |
| 4 | head first | 4.69 to 4.58 | 5391 | 5442 | 6104 | 5727 |
| 5 | base first | 4.33 to 4.48 | 5488 | 5429 | 6001 | 5925 |
| 6 | head first | 4.24 to 4.22 | 5579 | 5526 | 5807 | 5949 |

### Retained heap (`heapUsed` after two forced GCs, `host` mode)

| | base | head |
| --- | --- | --- |
| container, visible-only | 600 MB | 600 MB |
| container, full | 592 MB | 592 MB |
| macOS, visible-only | 602 MB | 602 MB |
| macOS, full | 594 MB | 594 MB |

Every run of a case gave the same figure to the MB. These match Part A's head figures (600, 592, 602, 594). B does not
change what the open retains, as expected: it changes how the projection is built, not what it keeps. (`pool` mode does
not measure heap.)

### Pool against host

Paired per round, `Pool.open` minus `DocumentHost.open`, `visible-only`, ms. Head, container: median +439 over 16
pairs (12 positive, mean +212, range -2028 to +1444); macOS head: +343 (6 of 6 positive, 203 to 435). Base: container
+2559 over the first 6 rounds and +1671 over the 10 extra (range -1654 to +8513), macOS +1764 (-3195 to +2397). So the
pool costs the head open about 0.3 to 0.4 s here (about 0.1 s of it the worker's start, B5), a little more than B5's
+87 ms median over 23 in-process-versus-pool pairs but inside the same spread, and the gap at base is larger and noisier,
as Part A and B5 found at Part A's head. The cause was not isolated here.

### Where this leaves the target

Met in this session: container `visible-only` open of `oneMillionSort`, 11.2 s (host) and 11.4 s (pool) against 12 s,
about 25.8 and 26.3 s at x 2.3 against the 30 s deadline. There is no gap to close on these figures, but the margin is
0.6 to 0.8 s in the container and 3.7 s at the CI estimate, and Task 6's slower session put the same code at 12.9 to
13.2 s. If a larger margin is wanted, the next biggest phase is the cached parse, 6.7 s (60% of the open) and unchanged
by B, then `readTree` inside `projectPackage`, 3.1 s (27%). Everything else at the head is under 0.6 s per phase.

### Not measured

- x86_64, and CI itself: the CI figures are the container's times x 2.3, an estimate from Part A's ratio (2.0 to 2.9),
  not a run on the runner.
- Other fixtures and sizes, and the corpus; only the `oneMillionSort` open.
- The first units job after a tiles open (Part A's M3), `engineParses` across the worker boundary, and heap inside the
  pool's worker.
- The cause of the cached parse's spread, and whether the head's retained compressed streams change the parse's time.
- The breakdown of "rest" (0.6 s), and the instrumentation's cost in the container (checked on the Mac only).
- A pool with more than one worker, media on, or the full server suite (no production file changed).
- The session dependence: the two container sets are separate stretches of one session (the Mac set ran between them); Task 6's session is another.
