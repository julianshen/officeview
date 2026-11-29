# Large-open speed, Part B: validation

Spec: `docs/superpowers/specs/2026-11-28-large-open-speed-design.md`. Task 7 adds the other measurements; Task 6 wrote
the section below.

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
positive; -24 ms over the 13 runs that were plain host and pool pairs): inside the run-to-run spread, not a pool cost. Adjacent runs differ by more than the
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
order flipped on alternate pairs (6 pairs, totals only, no instrumentation; ms):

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
