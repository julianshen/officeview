# Large-open speed, Part B: validation

Spec: `docs/superpowers/specs/2026-11-28-large-open-speed-design.md`. Task 7 adds the other measurements; Task 6 wrote
the section below.

## B5: pool overhead

Question: after Part A, a visible-only million-row `Pool.open` took about 25.6 s in the Linux container against about
20.9 s for an in-process `DocumentHost.open`, so about 4.7 s of "pool overhead" nobody had explained (Part A's own table has 24297 against 20866 ms as 3-run medians). Where does it go?

**Answer: there is no 4.7 s.** Measured fresh at the Part B head (`5d11d9e9`), the pool's own overhead on this open is
about 0.1 s, of which nearly all is starting the worker. The difference Part A saw was run-to-run variation of the open
itself (the same open varies by about 4 s between runs here). Nothing in the pool is waste; no production code changed.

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

The median `Pool.open` minus the median `DocumentHost.open` is +308 ms over all 17 (and -24 ms over the 13 runs that
were plain host and pool pairs): inside the run-to-run spread, not a pool cost. Adjacent runs differ by more than the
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
constructed, so in the server this cost is paid once at startup, before any open; a `Pool.open` on a running pool does
not include it. The remaining cost, the clone, is 1.9 ms for `structuredClone` of the same bytes in isolation, plus
scheduling.

Worker `host.open` against the in-process one: medians 13106 and 12905, ranges overlapping (11659 to 15654 and 11867 to
15661). Two checks that the worker does not make the open itself slower:

- A cold worker against a warm one, and heap pressure: opening a second, different document in the same process (4 runs
  each). In-process: 12969, 12696, 12323, 12386 for the first and 15722, 14754, 12896, 16666 for the second. In the
  pool's worker: 12938, 13773, 12461, 11744 for the first and 15876, 20121, 13955, 12776 for the second. A warm second
  open is not faster in either (two million-row documents resident; the process held about 3.5 GB after the first), and
  the worker and the in-process runs are the same within the spread.
- Worker versus main thread startup of the module graph: the in-process run's import of `render.ts` took 106 to 143 ms
  (outside its timing); the worker's 90 to 130 ms is the same load.

### Candidate pieces, one by one

| candidate | measured | verdict |
| --- | --- | --- |
| copying or transferring the bytes to the worker | 3 to 8 ms (structured clone of 8 MB); transferring would save about 5 ms but detaches the buffer the pool keeps in `sources` for a re-open after recycle, so it is not a free change | not worth it |
| worker start and module load | 90 to 130 ms, once, at pool construction | real but small; paid at server start |
| admit or hash done on both sides | `ws.ts` runs `admit` (0.4 ms) and `docRefOf` (2.9 ms) on the pool thread, and `host.open` runs `admit` again in the worker (0.4 ms); the doc ref is a SHA-256 plus HMAC and is not repeated | about 0.4 ms of duplication; not worth a change |
| the reply | 0 to 1 ms (the `OpenResult` is small) | nothing |
| worker-side GC pressure and a cold worker | the worker's `host.open` matches the in-process one (above) | nothing |

### Why Part A saw 4.7 s

Part A compared 3-run medians: `Pool.open` 24297 against `DocumentHost.open` 20866 at the head (and 23220 against 23661
at the base, where the pool open was the faster). The same open, run alone at this head, spans 11.9 to 15.7 s here, and
the host's raw values in Part A span 20.1 to 22.6 s; the sign of the pool-minus-host difference changed between base and
head in Part A and changes between adjacent pairs here. The difference was noise from a busy shared Mac, not a cost the
pool adds. (At this head the in-process open has a median of 12.9 s here, against 20.9 s in Part A's record; Part B's
Tasks 1 to 5 account for some of that, and the Mac was less loaded.)

### Conclusion

The pool adds about 0.1 s to a million-row visible-only open, of 13 s: 98 ms of worker start (once, at construction), 5 ms
to copy the bytes, 1 ms to reply. No piece is plain waste, so there is no fix and no new test. **Brought back to the
owner:** the 4.7 s in the Part A report is a measurement artifact, and the cost of a million-row open is the parse and
projection inside `host.open` (the same in a worker and in-process). The next lever is inside `host.open`, not the pool.

Not verified: x86_64 (the container is arm64); the `full` policy and other sizes (the pool's fixed costs do not depend on
either); a pool with more than one worker or with media on (a worker's init then also carries the media config).
