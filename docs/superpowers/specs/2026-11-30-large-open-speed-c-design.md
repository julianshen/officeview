# Faster large-sheet open, Part C (skip discarded work): short design

Status: approved approach, 2026-11-30 (owner: "ok, go" to the small tier). Follows Parts A and B (PRs #116, #117, #118).

## Intent
After Parts A and B, a protected (`visible-only`) open of the million-row fixture (`oneMillionSort`) takes 11.2 s in-process and 11.4 s through the pool in the Linux container. That is about 26 s at CI speed against the unchanged 30 s open deadline, 0.6 s under the 12 s container target, and a busier session measured the same code at 13.2 s. Part C widens that margin by removing work on the open path whose result is thrown away. It is not a parser rewrite.

**Success (reported, not a merge gate):** about 2 s off the container `visible-only` open, so about 9.5 s in the container and about 22 s at CI speed. Measure it as Part B did.

## Where the time goes
From the recon (macOS, load 7–8, ±20%; the scratchpad report `cached-parse-recon/report.md`):

| Step on the tiles open | ms | Source |
|---|---|---|
| `parseXml` of the 56 MB sheet (validate 0.8, parse 2.2, normalize 0.9) | ~3,850 | src/core/xml.ts:293 |
| `parseSheet` row and cell conversion | ~1,000 | src/xlsx/parse.ts:593 |
| `initializeSavedSpills` | 680–970 | src/xlsx/formula/saved-spills.ts:17, called at parse.ts:554 |
| `computeMetrics`, through `staticSheetSpec` at open | ~1,220 | src/xlsx/render.ts:343, server/src/render.ts:286 |

The retained parse is about 612 MB. Each cell has its own `style` and `borders` objects, because `resolveXfStyle` runs per cell (parse.ts:229).

## Goals
- **C1. `initializeSavedSpills` does no per-sheet sorting when the sheet has no multi-cell dynamic-array anchor.** Today it builds a sorted copy of every row, and a Map of sorted cell copies, before it looks for an anchor. Build them only when the first qualifying anchor appears in that sheet. The followers it records must be identical: the same cells in the same order, with the same `written` snapshot taken at the same moment (before callers can edit, per its comment).
- **C2. `computeMetrics` does less work for the same result.** It walks every row and cell several times and builds a 1M-entry `Map` for hidden rows. Profile it and remove the waste, such as merging passes or avoiding the Map when no row is hidden, without changing any field of `GridMetrics` or its diagnostics. Also check whether the open computes the same metrics again later (for example `servableSheet` or `buildSheetGeometry`). If it does, a reuse that provably sees the same sheet is in scope.
- **C3, conditional. One `style` object per stylesheet xf, shared by cells.** Only if an audit shows nothing mutates a parsed cell's `style` or `borders` (or nested objects) in place, in `src/` or `server/`. The builder shows the audit: a source scan written as a guard test in the style of `policy-edit-guard.test.ts`, listing the access patterns it checks. If anything does mutate, drop C3 and say so; don't copy-on-write it. The expected gain is about -200 MB retained, not speed. Report it either way.

## Non-goals
- Reading the sheet's XML once: sharing the strip's tree with `parseXlsx`, or a SAX reader for the `cached` parse. That is the bigger tier, about 3–4 s more, and its own decision later.
- Lazy or range parsing of rows. Snapshots, text, find, copy and sort read all rows after open.
- Changing any deadline, limit, budget or existing test.

## Anti-goals (failure even if it is faster)
- Any change in what `parseXlsx` returns, for any input, in the browser or on the server: the same values, the same structure, the same diagnostics. Object identity may change only under C3.
- Any change in `staticSheetSpec` or `computeMetrics` output, or in served tiles, text and answers.
- Any change in saved-spill follower behaviour, including which cells are leased and the `written` snapshot.

## Proof (hard gates)
- **Parse equality.** Capture an oracle at the start of C, before any change: a canonical serialization (deep, key-sorted) of `parseXlsx` output under `cached` and under the default policy. Cover every corpus XLSX and the server sheet fixtures, including `oneMillionSort`, or a hash of it if it is too big. C must reproduce it exactly. Under C3, compare by structure; identity sharing is allowed only for `style` and `borders`.
- **Metrics equality.** Capture `computeMetrics` (full `GridMetrics` and diagnostics) for every sheet of the same inputs at the start, as a second oracle.
- **Saved-spill followers.** Add a test over fixtures that contain multi-cell dynamic arrays (the formula-spill fixtures; the builder finds them): the followers list, in order, with `written`, equals the old algorithm's. Use a frozen copy in test code, as Part B's `visibility-scan-equivalence`.
- **The existing oracles still pass:** `projection-oracle` and `projection-oracle-million`, plus the full server suite. Run the client vitest suite too, since `src/` changes.

## Measurement
Repeat Part B's method: phase table and whole `DocumentHost.open` and `Pool.open`, `visible-only` and `full`, base against head, interleaved, on macOS and in the Linux container. Record it in `docs/validation/large-open-speed-c.md`. Report heap too, for C3.

## Constraints
- Bun 1.4.5. No new dependencies.
- Existing test files are append-only.
- Commits by path; never force-push or amend.
- `src/` is shared with the browser, so C1, C2 and C3 apply there too.

## Left to the builder
- How C2 is restructured.
- The guard's patterns for C3.
- The oracle's serialization format.
- Task split, which should be about 4 tasks: oracles, C1, C2, C3 plus measurement.
