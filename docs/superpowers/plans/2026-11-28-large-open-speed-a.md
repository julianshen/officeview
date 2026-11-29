# Faster large-sheet open, Part A (tiles opens skip the engine parse) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A tiles-mode XLSX open in `DocumentHost.open` parses the projected package once (saved values), and the engine-values parse moves to the first units use.

**Architecture:** `open` calls `detectAndParse(projected.pkg, cachedParser)` for a tiles XLSX, so the content-type sniff and routing are unchanged and only the XLSX parser differs. `sheets`, `raw` and `savedParse` come from that one parse. The entry keeps the projected `OfficePackage` until a new single-flight `buildParsed(doc)` (the `savedParseBuild` pattern) builds `parsed`, which `buildPaintables` awaits first.

**Tech Stack:** Bun 1.4.5, TypeScript, `bun:test`, server/ workspace.

**Spec:** `docs/superpowers/specs/2026-11-28-large-open-speed-design.md` (Part A, Measurement).

## Global Constraints
- Don't change any deadline, limit or budget: `openDeadlineMs`, render, prep, and the test waits 4c added all stay.
- Existing tests are append-only. Don't edit 4a/4b/4c test files except for additive helpers. New tests go in new files.
- Units-mode opens are unchanged and stay eager. A tiles open joining a units-created entry is unchanged (A3).
- `DocumentHost.parses` keeps its meaning: +1 per entry an open creates (A4). Tests that count it stay unedited.
- A tiles open that fails today must still fail at open, with the same refusal (A1b).
- No new dependencies.
- Commit by path: `git commit -F <msg> -- <paths>`. Never use `-a`, `--amend` or force-push. Commit trailers:
  `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>` and `Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG`.
- Branch: `feature/large-open-speed-a`, cut from `docs/large-open-speed` (it carries the spec and this plan).

## Review Focus
1. **The entry is dropped while the lazy engine parse is in flight.** Expect `unknown-doc`, and a later open re-creates the entry. Test: Task 2, "drop during lazy parse".
2. **The lazy parse fails** (for example, the package read throws). Expect the units use to reject, the next use to retry and succeed, and the package to stay retained until a success. Test: Task 2, "failed lazy parse is retried".
3. **A non-XLSX content type inside an admitted-XLSX package** (the CT says DOCX). Expect the same refusal or error at open as today. Test: Task 1's A1b battery.
4. **`full` vs `visible-only`.** The lazy parse must read the projected package of its own entry's policy, never the original. Test: Task 2, "lazy parse reads the projected package" (a hidden-sheet fixture under `visible-only`: `parsed.sheets` names equal `sheets`).
5. **Memory.** The retained package is released once `parsed` is built, and on `drop`. Test: Task 2 asserts that `entry.projectedPkg` is undefined after the build and after drop.

---

### Task 1: Proof that the cached parse can stand in (A1, A1b)

**Files:**
- Create: `server/test/sheet-open-cached-equivalence.test.ts`
- Create: `docs/validation/large-open-speed-a.md` (the A1b audit section only; Task 3 adds the rest)

**Interfaces:**
- Consumes: `detectAndParse(pkg, xlsx?)` (src/components/loadOfficeSource.ts:56), `parseXlsx(pkg, { valuePolicy })`, `staticSheetSpec` (src/... via render.ts import), `projectPackage`, `OfficePackage.load`, `admit`.
- Produces: the audit list `docs/validation/large-open-speed-a.md#a1b`. Task 2 relies on it: every engine-only refusal it lists has either a kept equivalent or a test here.

- [ ] **Step 1: Write the equivalence test.** For every `corpus/*.xlsx` and every XLSX in `server/test/sheet-fixtures.ts` (excluding `oneMillionSort`, which is measured in Task 3, not tested), under both policies: project, then parse twice, `detectAndParse(projected.pkg)` (engine) and `detectAndParse(projected.pkg, (p) => parseXlsx(p, { valuePolicy: 'cached' }))`. Assert:
  ```ts
  expect(cached.sheets.map((s) => s.name)).toEqual(engine.sheets.map((s) => s.name))
  expect(cached.sheets.map(staticSheetSpec)).toEqual(engine.sheets.map(staticSheetSpec))
  ```
  A file where both parses throw is fine if they throw the same error class and message. Record it in a `refused` list and log it. A file where exactly one parse throws fails the test.
- [ ] **Step 2: Run it.** `cd server && bun test test/sheet-open-cached-equivalence.test.ts`. Expected: PASS. This is a characterization proof, and it passes on today's code by design. **If any file differs, STOP** and report the file, policy and first differing field (spec A1: don't paper over it).
- [ ] **Step 3: The A1b audit.** Read `parseXlsx` (src/xlsx/parse.ts, the `valuePolicy !== 'cached'` branches: `evaluateWorkbookFormulas`, the chart fill, sparklines) and list every way the engine branch can throw where the cached branch does not. Write the list under `## A1b: open-time refusals` in the validation doc, one row per item: the throw site, whether it can fire on admitted input, and either "kept: <equivalent>" or "proved: <test name>". Add to the test file one case per row that can fire. Each case builds the input and asserts the tiles open (after Task 2) refuses with the same code or message as today. Until Task 2 lands, assert the refusal today with `describe` blocks that Task 2 re-runs unchanged.
  - Add the Review Focus 3 case: an admitted XLSX whose `[Content_Types].xml` names `wordprocessingml.document.main`. Assert `host.open(..., { sheetMode: 'tiles' })` rejects as it does on base. Capture today's rejection (class and message, or refusal code) as the expected value.
- [ ] **Step 4: Run.** Same command. Expected: PASS.
- [ ] **Step 5: Commit.** `git commit -F msg -- server/test/sheet-open-cached-equivalence.test.ts docs/validation/large-open-speed-a.md`, with the message "test(stream): the cached parse yields the engine parse's sheet names and specs".

### Task 2: Tiles open parses once; the engine parse is lazy (A1, A2, A3, A4)

**Files:**
- Modify: `server/src/render.ts`: `OpenDoc` (~142), `DocumentHost` fields (~251), `open` (~259-321), `buildPaintables` (~343), `drop` (~752)
- Test: `server/test/sheet-open-lazy-parse.test.ts` (new)

**Interfaces:**
- Consumes: Task 1's audit (A1b rows marked "kept").
- Produces:
  - `OpenDoc.projectedPkg?: OfficePackage`: the projected package, held only while `parsed` is unbuilt on an XLSX entry a tiles open created.
  - `OpenDoc.parsedBuild?: Promise<XlsxDocument>`: the single in-flight build.
  - `DocumentHost.engineParses: number`: TEST-visible. Counts every engine-values `parseXlsx`/`detectAndParse` run (eager or lazy). It is a plain public field like `paintablesBuilt`.
  - `private buildParsed(doc: OpenDoc): Promise<XlsxDocument>`.

- [ ] **Step 1: Write the failing tests** in the new file, with fixtures from `sheet-fixtures.ts` (`grid500x100` and a hidden-sheet fixture):
  - `tiles open does no engine parse`: after `open(..., { sheetMode: 'tiles' })`, `h.engineParses === 0`, `h.parses === 1`, `entry.parsed === undefined`, `entry.projectedPkg !== undefined`, and `o.sheets` and `o.units` equal those from a base-equivalent units open on a second host.
  - `first units use builds it once`: `await Promise.all([h.ensurePaintables(k), h.ensurePaintables(k)])`. Then `engineParses === 1`, `paintablesBuilt === 1`, `entry.projectedPkg === undefined`, and `parses === 1`.
  - `units open joining a tiles entry`: tiles, then units on the same bytes. Then `engineParses === 1` and `parses === 1`.
  - `units open stays eager`: a units open gives `engineParses === 1` straight away, and `projectedPkg === undefined`.
  - `drop during lazy parse`: start `ensurePaintables`, `drop(k)` before it settles. It rejects `unknown-doc`, and `docCount === 0`.
  - `failed lazy parse is retried`: make the first build throw by swapping `entry.projectedPkg` for a stub whose read throws. The use rejects, and `projectedPkg` is still set. Restore it, and the next use succeeds with `engineParses === 1`.
  - `lazy parse reads the projected package`: the hidden-sheet fixture under `visible-only`, tiles then `ensurePaintables`. `entry.parsed.sheets` names equal `o.sheets`.
  - Re-run Task 1's A1b cases against the tiles path.
- [ ] **Step 2: Run them.** `cd server && bun test test/sheet-open-lazy-parse.test.ts`. Expected: FAIL. `engineParses` is undefined, or it is 1 on the tiles open.
- [ ] **Step 3: Implement.**
  - In `open`, when `lazy`: `const parsedDoc = await detectAndParse(projected.pkg, (p) => parseXlsx(p, { valuePolicy: 'cached' }))`. That becomes `savedParse`. `xlsx` for `sheets`/`raw` is that document. `parsed` is not set, `projectedPkg = projected.pkg`, and `engineParses` is not incremented.
  - Otherwise, keep today's code and do `engineParses++`.
  - If the routed result isn't an XLSX document (a DOCX CT), it must fail exactly as today. Task 1's case pins it.
  - `buildParsed(doc)`: if `doc.parsed`, resolve it. Otherwise `doc.parsedBuild ??=` `detectAndParse(doc.projectedPkg!)`, then: `engineParses++`, clear `parsedBuild`, and if `this.docs.get(doc.key) !== doc` throw `RenderRefusal('unknown-doc')`. Then set `doc.parsed`, clear `projectedPkg`, and return it. On reject, clear `parsedBuild` and rethrow.
  - `buildPaintables` awaits `buildParsed(doc)` before `getPaintables`, inside the same single `paintablesBuild` promise.
  - `drop` clears `projectedPkg`.
  - Update the `OpenDoc` doc comments for `parsed`, `projectedPkg` and `parsedBuild`.
- [ ] **Step 4: Run.** Run the new file, then `bun test test/sheet-open.test.ts test/sheet-snapshot.test.ts test/render.test.ts test/pool.test.ts test/sheet-corpus.test.ts test/sheet-open-cached-equivalence.test.ts`. Expected: all PASS, with no existing test edited.
- [ ] **Step 5: Run the full server suite.** `cd server && bun test`, run alone, with no agent editing. Expected: 0 fail. Then `npx tsc --noEmit -p . && npm run -s typecheck:server && npm run -s lint`. Expected: clean.
- [ ] **Step 6: Commit.** By path, with the message "perf(stream): a tiles open skips the engine-values parse until a units use".

### Task 3: Measure A and record it

**Files:**
- Modify: `docs/validation/large-open-speed-a.md`
- Scripts: copy `/private/tmp/claude-501/-Users-julianshen-prj-officeview/dc98f3a9-cd56-475c-b13a-365a9ed0478e/scratchpad/linux-open/phases.ts` and its `Pool.open` timing into the same scratchpad (not the repo), adjusted to the new open.

**Interfaces:**
- Consumes: Task 2's `engineParses`. The scripts assert it is 0 after the tiles open, so the measurement proves the skip.

- [ ] **Step 1: Run on macOS.** Run the phase table and a whole `Pool.open` (`sheetMode: 'tiles'`, the way the server opens a streamed sheet) for `oneMillionSort`, under `visible-only` and `full`, 3 runs each, at the base `0487d0d6` and at the head. Expected: the `detectAndParse` phase is gone from the tiles open, and the total drops by about 7 s.
- [ ] **Step 2: Repeat in the Linux container.** Use OrbStack ubuntu 24.04 arm64, Bun 1.4.5, `--privileged --init`, non-root, as in 4c.
- [ ] **Step 3: Write it up.** Record a table of medians per phase, base vs head, per platform, plus the CI-speed estimate (×2.3) against the 30 s deadline. State plainly that Part A alone isn't expected to reach the ≤ 12 s target (spec), and that B follows.
- [ ] **Step 4: Commit.** Commit the validation doc by path, with the message "docs(stream): measure the tiles open without the engine parse".

### Task 4: The first units use is prepared under the open deadline (owner decision, 2026-11-28)

Why: Task 3's M3 found that the lazy engine parse runs inside the first units job (`render-worker.ts` `unitsPath`), under `renderDeadlineMs`, which is 2000 ms. On macOS at the head it takes about 1.0 s at 50k rows, 4.2 s at 200k and 6–7 s at 1M rows, against 0.05 s, 0.23 s and 0.5–1.1 s at the base. The paths that reach it are a units render or text job on a tiles-created XLSX entry:
- any job after a worker recycle, since `ensureOpen` re-opens as `'tiles'`;
- an older units client;
- print.

Owner decision: before such a job, the pool runs a separate **units prepare** step under `openDeadlineMs`, the same way 4c's sheet prep has its own deadline. No deadline changes.

**Files:**
- Modify: `server/src/pool.ts` (`renderOn` ~997, `text` ~937, and the wire type for the new request) and `server/src/worker/render-worker.ts` (the new message calls `host.ensurePaintables(docKey)`).
- Test: `server/test/pool-units-prepare.test.ts` (new).

**Interfaces:**
- Consumes: `DocumentHost.ensurePaintables(docKey)` and `engineParses` (Task 2).
- Produces: a worker request `{ type: 'units-prepare', id, docKey }`. Its reply is ok, or an error with today's refusal codes. The pool posts it with `openDeadlineMs` on the owning slot, inside the same exclusive section as the job, before a units `render`/`text` job. It is skipped when the pool knows the entry's paintables are built.
  - The builder picks how the pool knows. One way is a per-slot set of prepared docKeys, cleared on recycle together with `slot.docs`.
  - A prepare timeout retires the worker exactly like an open timeout, and the job then fails as an open timeout fails today.

- [ ] **Step 1: Write the failing tests.**
  - `a units job on a tiles-created entry is prepared under the open deadline`: use a pool with `testHooks`, a small `renderDeadlineMs` and a large `openDeadlineMs`. Use a fixture whose lazy build exceeds the render deadline but fits the open deadline. The builder may use a test-only hang on the prepare, honoured with `testHooks`, as with `prepHangMsForTests`. Open as tiles, then run a units render. It succeeds, with no worker retired.
  - `prepare runs once per entry`: two units jobs mean one prepare. Prove it with a test-visible counter.
  - `after a recycle the next units job is prepared again`.
  - `a prepare timeout retires the worker and refuses the job like an open timeout`.
  - `units-created entries are not prepared` (a no-op skip is fine), and `tiles jobs never prepare`.
- [ ] **Step 2: Run them.** `cd server && bun test test/pool-units-prepare.test.ts`. Expected: FAIL.
- [ ] **Step 3: Implement** as in Interfaces.
- [ ] **Step 4: Run.** The new file, then `test/pool.test.ts test/sheet-open-lazy-parse.test.ts test/sheet-view-prep.test.ts`, then the full server suite, alone. Expected: 0 fail. Then tsc, typecheck:server and lint.
- [ ] **Step 5: Re-measure M3 through the pool** (a scratchpad script, macOS): tiles open, recycle, then a units render at 200k rows. It succeeds. Record the prepare time in `docs/validation/large-open-speed-a.md`.
- [ ] **Step 6: Commit by path.** Message: "fix(stream): a units job on a tiles entry is prepared under the open deadline".
