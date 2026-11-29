# Faster large-sheet open (server streaming): design

Status: approved approach, 2026-11-28. Follows Stage 4c (PR #115, merge 0487d0d6), whose validation record (`docs/validation/streaming-s4c.md`, "Linux CI and the million-row open") measured the problem.

## Intent

A protected (`visible-only`) XLSX with a million rows is refused today on a server as slow as the CI runner. Its open takes about 50 s there, and the pool's open deadline is 30 s (`openDeadlineMs`). On this Mac it takes 19–24 s and only just fits. The unprotected (`full`) open of the same sheet takes about 18 s on CI. This is a real product limit, not only a test problem: a large protected workbook should open on an ordinary server.

**Success:** the million-row fixture (`oneMillionSort`) opens under `visible-only` in **≤ 12 s in the Linux container** that 4c measured in. That is about 25–28 s at CI speed (about 2.3× the container), under the unchanged 30 s deadline. The `full` open gets faster too.

## Where the time goes today

From the 4c diagnosis, measured in-process on macOS, `visible-only`, total ≈ 19.3 s:

| Step (`DocumentHost.open`, server/src/render.ts) | ms |
|---|---|
| `projectPackage` (hidden-content strip, server/src/policy.ts) | 10,507 |
| ↳ `writeTree` run twice on every part (≈ 3.3 s per run on the big sheet) | ≈ 6,600 |
| ↳ `Object.entries` in `readTree`'s convert and in `attr()` (self time) | ≈ 1,900 |
| ↳ `scanVisibility` | ≈ 2,500 |
| ↳ fast-xml-parser + the separate `parseXml` validation pass | rest |
| `detectAndParse` (engine-values parse) | 6,932 |
| `parseXlsx({valuePolicy:'cached'})` (saved-values parse, F1) | 1,882 |

## Goals
- G1. Make the tiles-mode open stop doing the engine-values parse it doesn't use (part A).
- G2. Make the hidden-content strip stop serializing untouched XML twice and parsing every part twice (part B).
- G3. Hit the success target above, measured the same way 4c measured: `phases.ts`-style in-process timings and a whole `Pool.open`, on macOS and in the Linux container.

## Non-goals
- A streaming (SAX) rewrite of the strip (approach C below).
- Changing any deadline, limit or budget: `openDeadlineMs`, render, prep and the test waits 4c added all stay.
- Units-mode (non-tiles) open speed, except as a side effect.
- Memory work beyond "no worse".

## Anti-goals (failure even if it is faster)
- **Any hidden content in a protected payload.** In particular, an edited part must never go out as its original bytes. Today that rule is enforced by comparing two serializations, and whatever replaces the comparison must be at least as fail-closed.
- Any change in served content. The projected package's parts must be byte-identical to today's for every fixture and corpus file. The served tiles, text and answers must be identical.
- Accepting XML that today's `readTree` rejects. That covers well-formedness, the `DOCTYPE`/`ENTITY` refusal, and the root shape.

## Approaches considered
- **A. Skip the unused engine parse in tiles opens.** Small and low risk; saves about 7 s here.
- **B. Remove the waste in the strip.** Medium size and security-sensitive; saves about 5–9 s here.
- **C. A streaming rewrite of the strip.** The biggest gain, but a rewrite of security-critical code. Rejected for now.

**Picked: A, then B, as two PRs** (owner, 2026-11-28). A alone leaves `visible-only` at about 29 s at CI speed, which is too thin a margin, so B is needed too.

## Part A: tiles opens skip the engine-values parse

Today `open` always runs `detectAndParse(projected.pkg)`. A tiles-mode XLSX open (`lazy`) uses that result only for three things:
- `sheets`, the sheet names;
- `raw = xlsx.sheets.map(staticSheetSpec)`, the unit sizes;
- `parsed`, kept for a later units use (`buildPaintables`). That use is the lazy-paintables path, R5.

Tiles read only `savedParse`, under F1.

Decided:
- **A1.** A tiles XLSX open parses once, with `valuePolicy: 'cached'`. `sheets` and `raw` come from that parse.
  - The builder must show that, for every fixture and corpus XLSX, the names and `staticSheetSpec` from the cached parse equal those from the engine parse. That is the proof the swap changes nothing.
  - If they can differ for some input, stop and bring it back. Don't paper over it. `computeMetrics` reads cell positions, merges, region styles, sparklines and CF bounds, not values, so a difference would most likely come from the saved-values parse dropping a cell. The proof is what would catch it.
- **A1b. Open-time refusals stay at open** (my call). A tiles open that today fails in `detectAndParse` must still fail at open with the same refusal. It must not open and then fail on the first units use. The builder lists what `detectAndParse` checks beyond `parseXlsx({valuePolicy:'cached'})` for an XLSX. For each check, the tiles path keeps a cheap equivalent, such as the content-type sniff, or shows with a test that the cached parse refuses the same input.
- **A2.** The engine-values parse becomes lazy, like `savedParseBuild`. The first units use on a tiles-created entry builds it through a single in-flight promise. It is discarded if the entry was dropped, and a failed build is retried by the next use.
  - It parses the **projected package retained on the entry**. The entry keeps the projected `OfficePackage` (its compressed bytes) only while `parsed` is unbuilt, and releases it once built.
  - That is my call. It means no second projection on that path, and it costs about the package's size per large tiles entry. It replaces a whole parsed workbook, so memory goes down.
- **A3.** Units-mode opens are unchanged and stay eager. The "tiles open joining a units-created entry" path is unchanged.
- **A4.** `this.parses` and any test counters keep their meaning. If a counter's meaning has to change, say so in the PR. The existing tests that count parses stay unedited, so add new counters rather than redefine old ones.

Tests for A:
- A tiles open does no engine parse. Use a test-only counter, honoured with `testHooks`, in the style of `replaysForTests`.
- The first units use after a tiles open builds it exactly once, including two concurrent first uses.
- The proof of names and specs over the corpus (A1).
- The full server suite, unchanged.

## Part B: the strip without the waste

Every part is read into a `Node` tree (`server/src/policy/tree.ts`) and edited in place by `policy/xlsx.ts`, `docx.ts` and `pptx.ts`. The edits are direct: `n.attrs[...]`, `children = …filter`, `delete`, about ten sites.

`projectPackage` serializes each tree once right after reading (`initial`) and again at the end. A part whose two strings match ships its original bytes, and any other part ships its new serialization.

Decided:
- **B1. One parse per part.** The separate `parseXml` validation pass goes, *only if* the remaining parse rejects everything it rejects today.
  - The builder must show this with a test battery: malformed XML, `DOCTYPE`/`ENTITY`, a bad root shape, the empty self-closing root, invalid UTF-8, and entities.
  - If fast-xml-parser can't match the validator exactly, keep a validation step and make it cheaper. Never accept more than today.
- **B2. `attr()` and `readTree`'s convert stop allocating `Object.entries` arrays.** Look up keys directly, keeping the namespace-prefix-agnostic `local()` match.
- **B3. No double serialization.** Every edit to a tree goes through a small set of helpers in `tree.ts`, for example `setAttr`, `removeAttr`, `removeChild`, `setChildren` and `setText`. Each helper marks its part changed. At the end:
  - an unmarked part ships its original bytes and is never serialized;
  - a marked part is serialized once and shipped.

  **A helper marks only on an effective change** (my call, after the builder check):
  - `setAttr` marks only when the value differs;
  - `removeAttr` marks only when the key was present;
  - a children filter or replacement marks only when the child list actually changes, by length or by identity at any index;
  - `setText` marks only when the text differs.

  Today's code reassigns without changing anything: `row.children = row.children.filter(...)` on every row in `xlsx.ts`, the same in `scanVisibility` and in `policy.ts` `prune`. Under "mark on any call" the big sheet would always be serialized, and parts edited without effect would ship normalized text, breaking byte-identity. "Effective change" keeps today's behaviour exactly: a no-op edit gives today's equal serializations, which ship the original bytes. The differential test is what proves it.

  `oneMillionSort` has no hidden rows or columns, so its sheet part stays unmarked and is never serialized.

  Two guards keep this fail-closed:
  - **A guard test**, in the style of the repo's `no-expect-rejects` guards, fails if any file under `server/src/policy*` other than `tree.ts` assigns to or mutates `attrs`, `children` or `text` of a `Node` directly. It is a source scan; the builder picks the patterns and must show that it catches each edit site the code has today.
  - **A differential test** runs today's two-serialization comparison as an oracle beside the marks, over every fixture and corpus file (DOCX, PPTX, XLSX) under `visible-only`. It fails if any part the oracle calls changed is unmarked. Marked-but-equal is allowed. The oracle lives in test code only.
- **B4. `scanVisibility`** (about 2.5 s) is in scope only for waste found by profiling, such as repeated `all()` walks. It must not change what it flags.

- **B5. Find the pool overhead** (added 2026-11-29, owner). After A, a whole `Pool.open` takes about 4.7 s longer than the same open in-process in the container: 25.6 s (M1 median) against 20.9 s (`DocumentHost.open`). Measure where it goes before changing anything. Candidates include the copy of the bytes to the worker, worker start, the reply, and GC or memory pressure in the worker. Then:
  - fix it only if the cause is plain waste that changes no behaviour, limit or deadline;
  - otherwise record it and bring it back to the owner.

  B5 is measurement-first, and its result is reported whether or not anything is fixed.

- **B6. Untouched parts keep their compressed bytes** (added 2026-11-29). Today `projectPackage` builds a new JSZip from every part's uncompressed bytes and DEFLATEs all of them again (`generateAsync({compression:'DEFLATE'})`), including an unmarked 100 MB-plus sheet that the cached parse then inflates again. Measure that cost first. If it is significant, carry an unmarked part's original compressed entry into the output without recompressing it. The part's uncompressed bytes must stay identical, which the B oracle proves. If JSZip can't do this safely, record that and leave it.

Tests for B:
- The guard and the differential test above.
- The XML-rejection battery for B1.
- The projected package byte-identical to the pre-change output for every fixture and corpus file. Capture the old output as an oracle at the start of B.
- The full server suite and the hidden-content suites, unchanged.

## Revised estimate after A (2026-11-29)
Part A's record (`docs/validation/large-open-speed-a.md`, M1–M4) changed the picture. The container figures after A, `visible-only`, are:
- the strip, 13.0 s;
- the cold cached parse, 7.6 s, against 5.9 s on the original package, because the projected sheet is rewritten even though nothing in it changed;
- the pool overhead, about 4.7 s.

The engine parse's own work was only about 0.3 s on this fixture. Most of each parse's cost is reading and decoding the sheet.

B3 leaves an unmarked part's original bytes in place, which would cut both the strip and the cached parse. The estimate is about 10–11 s in-process and, unless B5 finds the overhead, about 15 s through the pool. Approach C, and a conservative fast path that skips parts with nothing to strip, stay out of B. They come back to the owner only if B leaves the target missed.

## Measurement (both PRs)
- Repeat the 4c phase table: macOS and the Linux container (OrbStack, ubuntu 24.04, Bun 1.4.5, `--privileged --init`, non-root), at the base and at the head of each PR.
- Measure a whole `Pool.open` under `visible-only` and `full`.
- Record the results in a validation doc for this work.
- A's PR reports its own gain. B's PR reports whether the target (≤ 12 s in the container) is met. If it isn't, report the gap and the next biggest phase; don't change any deadline.
- **The target is reported, not a merge gate** (my call). B is the fixed list B1–B4. If B lands and the container figure is still above 12 s, the next step (more of `scanVisibility`, or approach C) comes back to the owner as its own decision. B's correctness gates (byte-identity, the guard, the differential test, the rejection battery) are hard gates.

## Constraints
- Bun 1.4.5 (CI pin) and the existing `server/` structure.
- No new dependencies unless the parser swap needs one, and then only with the owner's OK.
- Existing tests are append-only: no edits to 4a/4b/4c test files except additive helpers.
- Commits are by path; never force-push or amend.

## Left to the builder
- The exact helper names in B3, and the guard's scan patterns.
- How the lazy parse is wired through `buildPaintables`.
- Whether B1 is fast-xml-parser's own validation or a trimmed validator.
- Profiling-led tweaks inside `scanVisibility` (B4).
- How to split each part into tasks.
