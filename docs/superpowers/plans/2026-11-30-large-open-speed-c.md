# Faster large-sheet open, Part C: implementation plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Take about 2 s off the protected million-row open by removing work on the open path whose result is thrown away. Parse output, metrics and served content must not change.

**Architecture:**
1. Freeze two oracles first, before any change:
   - the parse oracle: a hash of a canonical serialization of `parseXlsx` output, per input and value policy;
   - the metrics oracle: a hash of `computeMetrics` output, per sheet.
2. Then three independent edits in shared `src/`, each proven against those oracles:
   - C1, `initializeSavedSpills`;
   - C2, `computeMetrics`;
   - C3, shared styles, only if the audit allows it.
3. Finally, measure as Part B did.

**Tech Stack:** TypeScript, Bun 1.4.5 (`server/test`, `bun test`), vitest (`tests/`, client), fast-xml-parser, JSZip 3.10.2.

**Spec:** `docs/superpowers/specs/2026-11-30-large-open-speed-c-design.md`

## Global Constraints
- No change in what `parseXlsx` returns, for any input, in the browser or on the server: the same values, the same structure, the same diagnostics. Object identity may change only under C3, and only for `style` and `borders`.
- No change in `staticSheetSpec` or `computeMetrics` output, or in served tiles, text and answers.
- No change in saved-spill follower behaviour: which cells are leased, their order, and the `written` snapshot.
- Don't change any deadline, limit, budget or existing test. Existing test files are append-only.
- Bun 1.4.5. No new dependencies.
- Commits are by path: `git commit -F msgfile -- <paths>`. Never force-push or amend.
- `src/` is shared with the browser, so run both `cd server && bun test` and `npx vitest run` for any task that changes `src/`.

## Review Focus
1. **Rows out of order.** The XML can list rows out of index order, and rows without `r` all parse at index 0. C1's lazy sort must give the same followers as today's sorted walk. Task 2 tests this.
2. **Anchors elsewhere in the workbook.** A dynamic-array anchor might be only in a later sheet, or a sheet might have only single-cell anchors (which are skipped). C1 must still sort, and lease, exactly where today's code would. Task 2 tests this.
3. **Edge cases in `computeMetrics`:** duplicate row records with conflicting `hidden`, a cell whose `ref` names a different row than its row record, drawing sheets with non-safe-integer `max` or index values, and zero rows with CF bounds. C2 must keep each one's output and diagnostics. Task 3 tests these by hand.
4. **A later edit to one cell's style.** CF, sort, a viewer edit, the formula engine or a pivot writing to one cell's `style` would leak to every cell with the same xf under C3. Task 4's guard covers this.
5. **The browser's large-file path.** The paged importer doesn't go through `parseXlsx`. A change in `src/` must not break it. Every task that changes `src/` runs the vitest suite.

---

### Task 1: Freeze the parse and metrics oracles

**Files:**
- Create: `scripts/large-open-speed/capture-parse-oracle.ts`
- Create: `server/test/fixtures/parse-oracle.json`
- Create: `server/test/parse-oracle.test.ts`

**Interfaces:**
- Produces:
  - `canonicalHash(value: unknown): string`, the SHA-256 hex digest of a deterministic serialization;
  - `parseOracleInputs(): Promise<{ id: string; bytes: () => Promise<Uint8Array> }[]>`;
  - `captureEntry(input): Promise<ParseOracleEntry>`, where `ParseOracleEntry = { cached: string; engine: string; metrics: string[]; refused?: string }`;
  - `PARSE_ORACLE_PATH`.

  Later tasks run `parse-oracle.test.ts` unchanged.

- [ ] **Step 1: Write `canonicalHash`.**
  - Walk the value depth-first and stream it into a SHA-256 hash. Don't build one big string, because `oneMillionSort` is 1M rows.
  - Plain-object keys are sorted. Arrays keep their order.
  - `Map` and `Set` are tagged and keep their insertion order. That order is behaviour and must not be sorted.
  - `undefined` properties are kept, distinct from absent ones. `NaN`, `-0` and `Infinity` are tagged.
  - Typed arrays are hashed as their bytes.
  - It throws on a function, symbol or cycle. A repeated, non-cyclic reference is serialized each time, so C3's sharing doesn't change the hash.

  Unit tests in `parse-oracle.test.ts`:
  - `{a:1,b:2}` and `{b:2,a:1}` hash the same;
  - `[1,2]` and `[2,1]` differ;
  - `{a:undefined}` and `{}` differ;
  - `new Map([[1,'x'],[2,'y']])` and `new Map([[2,'y'],[1,'x']])` differ;
  - a cycle throws;
  - `const s={x:1}; {p:s,q:s}` and `{p:{x:1},q:{x:1}}` hash the same.

- [ ] **Step 2: Write `parseOracleInputs()`.** It returns these, sorted by id:
  - every corpus XLSX, from `scripts/stream-s0/corpus` `listCorpus`, the way `capture-projection-oracle.ts` loads it;
  - every exported `async function …(): Promise<Uint8Array>` in `server/test/sheet-fixtures.ts`, `oneMillionSort` included;
  - the `hiddenFixtures` XLSX `withHidden` bytes.

  A zip-load failure gives `refused: 'zip load: <message>'`.

- [ ] **Step 3: Write `captureEntry`.** For each input:
  - `cached` = `canonicalHash(parseXlsx(pkg, { valuePolicy: 'cached' }))`;
  - `engine` = `canonicalHash(parseXlsx(pkg))`;
  - `metrics` = `doc.sheets.map(s => canonicalHash(computeMetrics(s)))`, from the `cached` parse;
  - each parse gets a freshly loaded package, so no cache is shared;
  - a parse that throws records `refused: <message>`.

  The script's `import.meta.main` writes `PARSE_ORACLE_PATH`, with sorted keys, one entry per input.

- [ ] **Step 4: Capture at BASE and commit the oracle.**
  - Run: `bun scripts/large-open-speed/capture-parse-oracle.ts`, then run it a second time into the scratchpad and `cmp` the two.
  - Expected: two identical files, so the capture is deterministic. If they differ, find the nondeterminism (for example a timestamp or `Math.random` in the parse output) and exclude only that field, with a ledgered ruling.

- [ ] **Step 5: Write the oracle test.** `parse-oracle.test.ts` checks:
  - the input set equals the oracle's keys;
  - per input, `captureEntry(input)` `toEqual`s the frozen entry.

  `oneMillionSort` gets a 180_000 ms timeout.
  - Run: `cd server && bun test test/parse-oracle.test.ts`. Expected: PASS.
  - Check that it can fail: with one metrics hash edited, it fails on that input. Revert the edit.

- [ ] **Step 6: Commit** the script, the JSON and the test by path. Message: `test(stream): freeze parseXlsx and computeMetrics output as an oracle (Part C)`.

### Task 2: C1, saved-spill setup only where a sheet has an anchor

**Files:**
- Modify: `src/xlsx/formula/saved-spills.ts:17-43`
- Create: `server/test/saved-spills-equivalence.test.ts`

**Interfaces:**
- Consumes: Task 1's oracle test.
- Produces: `initializeSavedSpills(doc)`, with the same signature and the same `savedSpillFollowers(doc)` result.

- [ ] **Step 1: Freeze the old algorithm.** Copy today's `initializeSavedSpills` body into the test as `frozenFollowers(doc): SavedSpillFollower[]`. It returns the list instead of storing it in the WeakMap. Mark it as the algorithm at the Task 1 head.

- [ ] **Step 2: Write the equivalence test.** `test('savedSpillFollowers equals the frozen algorithm on every oracle input and hand-built doc')`. It compares `savedSpillFollowers(parseXlsx(pkg))` with `frozenFollowers` of a second, independent parse of the same bytes. The comparison maps each follower to `{ sheet: name, ref: cell.ref, anchor: anchor.ref, written }`, in order. The inputs:
  - every Task 1 input;
  - the dynamic-array fixtures in `tests/helpers/xlsx-viewer-fixtures.ts`, the `SEQUENCE(11)` anchor at row 40, col 3, and `tests/helpers/xlsx-structure-fixtures.ts`, if they can be built under Bun; otherwise hand-built XLSX bytes with the same shape;
  - hand-built XLSX bytes (Review Focus 1–2), at least:
    1. rows listed out of order, with a multi-cell anchor whose range covers them;
    2. an anchor only in sheet 2;
    3. a sheet with only single-cell anchors;
    4. two anchors that overlap the same follower, so it is leased by neither (`seen` set to `null`);
    5. a follower that has its own formula, or no cached value, which is skipped.
  - Run: `cd server && bun test test/saved-spills-equivalence.test.ts`. Expected: PASS at BASE, since the code isn't changed yet.

- [ ] **Step 3: Make the sort lazy.** In `initializeSavedSpills`, build `rows` and `sortedCells` for a sheet only on that sheet's first anchor that passes every `continue` check before the range walk. The rest of the loop is unchanged.

- [ ] **Step 4: Verify.**
  - Run: `cd server && bun test test/saved-spills-equivalence.test.ts test/parse-oracle.test.ts`. Expected: PASS.
  - Run: `npx vitest run`. Expected: no new failures against BASE. Compare with a BASE run if anything fails.
  - Time `parseXlsx(cached)` on `oneMillionSort` at BASE and head, 3 runs each, interleaved, and put the figures in the report. Expected: about 0.7–1.0 s less.

- [ ] **Step 5: Commit** by path. Message: `perf(xlsx): saved-spill setup sorts a sheet only when it has a spill anchor`.

### Task 3: C2, `computeMetrics` does less work for the same output

**Files:**
- Modify: `src/xlsx/render.ts:343-…` (`computeMetrics` and any helper it calls for this)
- Create: `server/test/compute-metrics-equivalence.test.ts`
- Possibly modify: `server/src/render.ts` or `src/render/paint.ts`, for a metrics reuse (Step 4 decides)

**Interfaces:**
- Consumes: Task 1's oracle.
- Produces: `computeMetrics(sheet: XlsxSheet): GridMetrics`, with the same signature and output.

- [ ] **Step 1: Profile first.** Profile `computeMetrics` on `oneMillionSort`'s cached parse with `bun --cpu-prof`, plus `performance.now()` per pass in a scratch copy. List each pass and its ms in the report.

- [ ] **Step 2: Write the hand-built metrics test.** `test('computeMetrics matches the frozen copy on hand-built edge sheets')`.
  - Freeze today's `computeMetrics` in the test, with its private helpers imported or copied.
  - Compare it with the live one using `toEqual` on these `XlsxSheet` objects (Review Focus 3):
    1. duplicate row records for one index, one hidden and one visible;
    2. all duplicates hidden;
    3. a cell whose `ref` names another row;
    4. a drawing sheet with a `cols` `max` of `Infinity` and a row index of `-1`;
    5. zero rows with CF bounds;
    6. merges past the data;
    7. style regions and sparklines past the data;
    8. a declared column range much wider than the used range.
  - Run: `cd server && bun test test/compute-metrics-equivalence.test.ts`. Expected: PASS at BASE.

- [ ] **Step 3: Restructure for less work.**
  - Merge the row and cell walks where the result doesn't depend on order.
  - Skip building the per-row `rowHidden` `Map` and `conflicting` `Set` when no row record is hidden. Keep the same diagnostics, including when duplicates exist.
  - Don't change the arithmetic or field order of anything that ends up in `GridMetrics`.

  Stop rule: if no change that keeps the output identical saves ≥ 0.3 s on `oneMillionSort`, don't commit a production change. Record the profile and say so.

- [ ] **Step 4: Check for repeated metrics.** Find out whether the tiles open, or the first snapshot, computes metrics for the same sheet again, through `staticSheetSpec`, `getPaintables` or `buildSheetGeometry`. Add a `testHooks`-gated counter or instrument a scratch copy. If it does, and a reuse can be shown to see the same, unmodified `XlsxSheet`, reuse the result. Otherwise record "not repeated" in the report and change nothing.

- [ ] **Step 5: Verify.**
  - Run: `cd server && bun test test/compute-metrics-equivalence.test.ts test/parse-oracle.test.ts test/projection-oracle-million.test.ts`. Expected: PASS.
  - Run: `npx vitest run`. Expected: no new failures against BASE.
  - Report the BASE and head timing of `computeMetrics` on `oneMillionSort`, 3 interleaved runs each.

- [ ] **Step 6: Commit** by path. Message: `perf(xlsx): computeMetrics walks the rows fewer times`.

### Task 4: C3, one style object per xf, only if nothing mutates it

**Files:**
- Create: `server/test/cell-style-mutation-guard.test.ts`
- Modify, only if the audit passes: `src/xlsx/parse.ts:229` (`resolveXfStyle`) and its per-cell call site in `parseSheet`

**Interfaces:**
- Consumes: Task 1's oracle. `canonicalHash` serializes shared references by value, so the hashes must stay equal.

- [ ] **Step 1: Audit, written as a guard test.**
  - `cell-style-mutation-guard.test.ts` scans `src/**/*.ts(x)` and `server/src/**/*.ts`. It looks for writes into a cell's `style` or `borders`: assignment to `.style.<x>`, `.borders.<x>` or `.style[…]`, `Object.assign(<…>.style`, `delete <…>.style.`, and spreading into the same object.
  - The test lists the patterns, and asserts that its pattern list catches a set of inline sample lines, as `policy-edit-guard.test.ts` does.
  - Assigning a whole new object to `cell.style =` is allowed. It replaces the reference and doesn't mutate the shared object, so the test lists those sites without failing on them.
  - Also read the hits by hand: CF, sort, pivots, the formula engine, viewer edits.
  - Run: `cd server && bun test test/cell-style-mutation-guard.test.ts`.

- [ ] **Step 2: Decide.**
  - If any in-place mutation exists, drop C3. Commit only the guard test, with an allow-list of the hits found and a comment on why C3 was dropped. Record it in the report, and skip to Step 5.
  - If none exists, the guard asserts zero hits.

- [ ] **Step 3: Share styles.** `parseSheet` reuses one `style` object per resolved xf index, from a per-parse cache keyed by xf index. `borders` is shared as part of that object. The cache is local to the parse, never module-level.

- [ ] **Step 4: Verify.**
  - Run: `cd server && bun test test/parse-oracle.test.ts test/projection-oracle-million.test.ts`. Expected: PASS.
  - Run: `npx vitest run`. Expected: no new failures against BASE.
  - Report the retained heap after the open of `oneMillionSort` (`heapUsed` after two forced GCs) at BASE and at head. Expected: about −200 MB.

- [ ] **Step 5: Commit** by path. Message: `perf(xlsx): cells share one style object per xf` if C3 lands, or `test(xlsx): guard cell style objects against in-place edits` if it was dropped.

### Task 5: Measure and record

**Files:**
- Create: `docs/validation/large-open-speed-c.md`

- [ ] **Step 1: Reproduce Part B's measurement.** Follow `docs/validation/large-open-speed-b.md` "B measurement", and reuse its harness the way Part B's Task 7 did.
  - Base is the Task 1 head, so the oracles are present. Head is this branch's head.
  - Measure `visible-only` and `full`, `DocumentHost.open` and `Pool.open`, on macOS and in the Linux container (OrbStack, ubuntu 24.04, Bun 1.4.5, `--privileged --init`, non-root).
  - At least 6 interleaved pairs per case, 16 for the container `visible-only` case. Record the load average.
  - Add the phase table, with the cached parse split into `parseXml`, `parseSheet`, `initializeSavedSpills` and the rest, plus `computeMetrics`.
  - Record heap, the ×2.3 CI estimate, and whether the about-2 s goal was met. If it wasn't, give the gap and the next biggest phase. Change no deadline.

- [ ] **Step 2: Commit** the doc by path. Message: `docs(stream): measure Part C`.
