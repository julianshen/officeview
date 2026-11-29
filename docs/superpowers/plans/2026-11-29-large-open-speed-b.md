# Faster large-sheet open, Part B (the strip without the waste) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `projectPackage` (server/src/policy.ts) parses each part once, serializes only parts an edit actually changed, keeps untouched parts' bytes (and if possible their compressed entries), and wastes less in `scanVisibility`. The pool overhead is measured. Every projected part stays byte-identical to today's.

**Architecture:**
- **Today.** Every XML part is read into a `Node` tree (`server/src/policy/tree.ts`: `readTree` validates with `parseXml`, then parses with fast-xml-parser) and serialized at once (`initial`). Policy code edits trees directly. At the end every tree is serialized again and compared with `initial`, and all parts are re-DEFLATEd into a new JSZip.
- **After B.**
  - One parse per part.
  - Edits go through helpers in `tree.ts` that mark the part only on an effective change.
  - Only marked parts are serialized.
  - Untouched parts keep their bytes.
- **Proof.** A frozen per-part oracle captured before any change (Task 1) and a differential test against today's double-serialization comparison (Task 3) prove nothing changed.

**Tech Stack:** Bun 1.4.5, TypeScript, `bun:test`, fast-xml-parser, JSZip, server/ workspace.

**Spec:** `docs/superpowers/specs/2026-11-28-large-open-speed-design.md` (Part B: B1–B6, "Revised estimate after A", Measurement, Anti-goals).

## Global Constraints
- **Anti-goals (spec):**
  - No hidden content in a protected payload. An edited part never goes out as its original bytes.
  - The projected package's parts are byte-identical to today's for every fixture and corpus file.
  - Never accept XML that today's `readTree` rejects (well-formedness, `DOCTYPE`/`ENTITY`, root shape).
- Don't change any deadline, limit or budget, including the 96 MiB `remaining` read budget in `projectPackage`.
- No new dependencies.
- Existing tests are append-only: no edits to existing test files. New tests go in new files.
- `scanVisibility` must flag exactly what it flags today (B4).
- **Branch** `feature/large-open-speed-b`, stacked on `feature/large-open-speed-a` (PR #116). Its PR opens after #116 merges.
- **Commits.** Commit by path: `git commit -F <msg> -- <paths>`. Never use `-a`, `--amend` or force-push. Trailers:
  - `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`
  - `Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG`
- **Corpus.** Enumerate with `scripts/stream-s0/corpus` `listCorpus()`, the pattern in `server/test/policy-identity.test.ts`. Hidden-content fixtures come from `server/test/fixtures.ts` `hiddenFixtures()`. Both are used under `visible-only`.

## Review Focus
1. **A no-op edit next to a real one in the same part,** for example a row filter that drops nothing in a sheet whose drawing anchor is removed. The part is marked and serialized once, and its bytes equal today's. Covered by Task 3's differential test over the hidden-content fixtures.
2. **A part changed only by `remove()`'s recursive reassignment.** `tree.ts` `remove` reassigns `children` on every node it visits. Only the node that actually lost a child may count as a change. Task 3 test: `remove on an absent target marks nothing`.
3. **XML that is well-formed for fast-xml-parser but rejected by `parseXml` today,** such as an unbound prefix, a duplicate attribute, a mismatched or unclosed tag, or bad characters. It must still be refused. This is Task 2's rejection battery.
4. **A part dropped by `dropPart` after it was marked.** It is absent from the output, exactly as today. Task 3 test: `a dropped part is not written even if marked`.
5. **Compressed-entry reuse (B6) on a part whose original entry is STORED, or has a data descriptor.** The uncompressed bytes are identical either way. Task 4 covers it with the oracle, plus a hand-built STORED-entry fixture.

---

### Task 1: Freeze today's projection as an oracle

**Files:**
- Create: `server/test/projection-oracle.test.ts`
- Create: `server/test/fixtures/projection-oracle.json` (generated, committed)
- Create: `scripts/large-open-speed/capture-projection-oracle.ts`

**Interfaces:**
- Produces: `projection-oracle.json` with entries `{ [fileId]: { refused?: string; parts: { [path]: sha256hex }; diagnostics: string[] } }`.
  - `diagnostics` is each diagnostic as `code|part|element|attr|value`, in order.
  - Hashes are over each output part's **uncompressed** bytes.
  - Scope: every corpus file (DOCX, PPTX, XLSX) and every `hiddenFixtures()` entry, under `visible-only`.
  - Later tasks run the same test unchanged.

- [ ] **Step 1: Write the capture script.** Run it with `bun scripts/large-open-speed/capture-projection-oracle.ts`, at this task's BASE (code unchanged), to generate the JSON. A file that `projectPackage` refuses records `refused: <message>`. Use sorted keys so the output is deterministic.
- [ ] **Step 2: Write `projection-oracle.test.ts`.** For each entry, project again and assert that the part set, every hash, the diagnostics, and any refusal message equal the oracle's. Name each test after its file.
- [ ] **Step 3: Run it.** `cd server && bun test test/projection-oracle.test.ts`. Expected: PASS. This is the baseline. Also run the capture twice and `diff` the outputs. Expected: identical, which proves the capture is deterministic.
- [ ] **Step 4: Commit** the three files: "test(stream): freeze today's visible-only projection as a per-part oracle".

### Task 2: One parse per part, no `Object.entries` arrays (B1, B2)

**Files:**
- Modify: `server/src/policy/tree.ts` (`readTree`, `attr`, `convert`)
- Test: `server/test/policy-tree-rejection.test.ts` (new)

**Interfaces:**
- `readTree(xml: string): Node` and `attr(n: Node, name: string): string | undefined` keep their signatures and results.

- [ ] **Step 1: Write the rejection battery first.** For each input, assert what today's `readTree` does, captured by running it:
  - malformed XML: unclosed, mismatched and stray `</a>`;
  - a duplicate attribute;
  - an unbound prefix, if `parseXml` rejects it today;
  - `<!DOCTYPE`, `<!ENTITY`, and a lower-case `<!doctype`;
  - zero roots, two roots, text-only;
  - an empty self-closing root `<a/>` (accepted today);
  - invalid characters (control characters, `\u0000`);
  - numeric entities `&#x0;` and `&#xD800;`;
  - an undefined named entity `&foo;`;
  - `&amp;`, `&lt;` and CDATA;
  - a comment before the root;
  - an XML declaration;
  - a BOM.

  Each case gets one assertion: rejected with today's message prefix, or accepted with today's tree, compared with `toEqual` against `readTree` output captured at BASE. Also add `invalid UTF-8 is refused by projectPackage` (the `TextDecoder` fatal path in policy.ts). Use `rejection`/`rejectionMessage` from `fixtures/rejection.ts`, never `.rejects`.
- [ ] **Step 2: Run it.** `cd server && bun test test/policy-tree-rejection.test.ts`. Expected: PASS at BASE (it pins today's behaviour).
- [ ] **Step 3: Remove the separate `parseXml` pass.** Use fast-xml-parser's own validation, for example `XMLValidator.validate` or the parser's own strictness, or a trimmed validator. Keep the `DOCTYPE`/`ENTITY` regex and the root-count check.
  - **If any battery case changes, restore an equivalent check for it.** Never accept more.
  - If only `parseXml` catches some class (for example, names or characters), keep a check for that class and say so in the report.
  - Then replace `Object.entries(...)` in `attr` and in `convert` with direct key loops. Keep the prefix-agnostic `local()` match and the first-match order.
- [ ] **Step 4: Run.** The battery, `projection-oracle.test.ts`, `policy*.test.ts`, `forensic-policy.test.ts`, `text-policy.test.ts`, `print-policy.test.ts` and `present-policy.test.ts`. Expected: all PASS, with no edits to existing tests.
- [ ] **Step 5: Measure** `readTree` on the oneMillionSort sheet part (scratchpad script, macOS, 3 runs) at BASE and after. Put it in the report.
- [ ] **Step 6: Commit** by path: "perf(stream): the strip parses each part once".

### Task 3: Mark on effective change; serialize once (B3)

**Files:**
- Modify: `server/src/policy/tree.ts` (helpers and the mark set), `server/src/policy.ts` (`projectPackage`'s `initial` and end loop; its two inline `children = filter` sites), `server/src/policy/xlsx.ts`, `docx.ts`, `pptx.ts` and `visibility-scan.ts` (every direct edit goes through the helpers)
- Test: `server/test/policy-marks.test.ts` (new), `server/test/policy-edit-guard.test.ts` (new)

**Interfaces:**
- Produces, in `tree.ts`:
  - `setAttr(ctx, part, n, key, value)`
  - `removeAttr(ctx, part, n, key)`
  - `setChildren(ctx, part, n, children)`
  - `filterChildren(ctx, part, n, keep)`
  - `removeDeep(ctx, part, root, target)`
  - `setText(ctx, part, n, text | undefined)`

  The `Context` gains `changed: Set<string>`. The builder may pass a part handle instead of `(ctx, part)` if that reads better, but must keep the semantics below.
- **Semantics (spec B3, verbatim intent):**
  - `setAttr` marks only when the value differs;
  - `removeAttr` marks only when the key was present;
  - a children filter or replacement marks only when the list changes, by length or by identity at any index;
  - `setText` marks only when the text differs.
  - `remove`/`removeDeep` marks only if some node actually lost a child.
- **End of `projectPackage`:**
  - an unmarked part ships its original bytes and is never serialized;
  - a marked part is serialized once and shipped;
  - `initial` is gone.

- [ ] **Step 1: Write the failing tests.**
  - `policy-marks.test.ts`, one test per helper:
    - a no-op call marks nothing;
    - an effective call marks the part;
    - `remove on an absent target marks nothing`;
    - `a dropped part is not written even if marked`.
  - **The differential oracle,** in the same file: for every corpus file and hidden fixture under `visible-only`, run the projection with a test-only spy that serializes each surviving tree at the end the old way and compares it with its read-time serialization. Assert that every part the spy calls changed is in `ctx.changed`. Marked-but-equal is allowed, and the test counts and logs such parts. The spy lives in test code only. Expose the minimum seam from policy.ts under a test-only export, for example `projectPackageForTests(pkg, format, { onTrees })`, and the builder documents it.
  - `policy-edit-guard.test.ts`: a source scan of `server/src/policy.ts` and `server/src/policy/*.ts` except `tree.ts`. It fails on any assignment to or mutation of a Node's `attrs`, `children` or `text`, for example the patterns `.attrs[`, `.attrs.x =`, `delete x.attrs`, `.children =`, `.children.push|splice|pop|shift|unshift|sort|reverse`, `.text =` and `delete x.text`.
    - Allow reads.
    - Prove the scan catches every edit site today. At BASE, assert the list of hits equals the known list, which the builder enumerates. Then flip the test to expect zero hits in Step 3.
    - The builder picks the exact patterns.
- [ ] **Step 2: Run them.** Expected: the helper tests fail (no helpers yet), and the guard lists today's sites.
- [ ] **Step 3: Implement.** Route every edit site through the helpers. Make the guard expect zero hits. Replace the `initial`/end-loop logic.
- [ ] **Step 4: Run.** The new files, `projection-oracle.test.ts`, the Task 2 battery, `policy*.test.ts`, `forensic-policy.test.ts`, `text-policy.test.ts`, `print-policy.test.ts` and `present-policy.test.ts`. Expected: all PASS. Then the full server suite, alone. Expected: 0 fail, or only the known flakes, each re-run alone. Then tsc, `typecheck:server` and lint.
- [ ] **Step 5: Commit** by path: "perf(stream): the strip serializes only parts an edit changed".

### Task 4: Untouched parts keep their compressed entries (B6)

**Files:**
- Modify: `server/src/policy.ts` (the output zip build), and `src/core/zip.ts` only if a read-only accessor for an entry's compressed data is needed. That is a shared client module, so keep it additive.
- Test: `server/test/policy-zip-reuse.test.ts` (new)

**Interfaces:**
- Consumes: Task 3's `ctx.changed`.

- [ ] **Step 1: Measure first** (scratchpad script, macOS). Time `zip.generateAsync({type:'uint8array',compression:'DEFLATE'})` and the following `OfficePackage.load` for oneMillionSort under `visible-only`, at this task's BASE. If together they are under 0.5 s, record it, skip Steps 2–4, and report it as "measured, not worth it".
- [ ] **Step 2: Write the failing test.** `an unmarked part is not recompressed`: a test seam counts parts DEFLATEd during projection. On a fixture with one changed part, assert that only the marked parts and `[Content_Types].xml`/rels, if they are marked, are compressed. Add the Review Focus 5 case: a hand-built package with a STORED entry and one with a data descriptor. Assert that their projected parts' uncompressed bytes are identical.
- [ ] **Step 3: Implement.** Carry each unmarked part's original compressed entry through. The builder picks the JSZip mechanism, for example adding the source file object's compressed data with its method. If JSZip can't do this safely, write that down in the report, revert, and record it. The oracle must stay green either way.
- [ ] **Step 4: Run.** The new file, `projection-oracle.test.ts`, the policy tests, and then the full server suite, alone. Then tsc, `typecheck:server` and lint.
- [ ] **Step 5: Commit** by path: "perf(stream): untouched parts keep their compressed bytes".

### Task 5: `scanVisibility` waste (B4)

**Files:**
- Modify: `server/src/policy/visibility-scan.ts`
- Test: `server/test/visibility-scan-equivalence.test.ts` (new)

- [ ] **Step 1: Profile** `scanVisibility` on oneMillionSort (`bun --cpu-prof`, or timers, in the scratchpad). List the waste found. Likely candidates:
  - `[...ancestors, n]` copied for every child;
  - `Object.entries(n.attrs).filter` on every node;
  - `prune`'s full-tree `children` reassignment when there are no removals.
- [ ] **Step 2: Write the equivalence test.** For every corpus file and hidden fixture, copy the trees before the scan and run today's algorithm, kept as a frozen copy in the test file, against the new one. Assert the same diagnostics in order, the same removals, and the same thrown message. It passes at BASE trivially.
- [ ] **Step 3: Implement** only the waste found in profiling. The flags must stay exactly the same.
- [ ] **Step 4: Run.** The new file, `projection-oracle.test.ts` and the policy tests. Expected: PASS. Commit by path: "perf(stream): scanVisibility stops copying per node".

### Task 6: Find the pool overhead (B5)

**Files:**
- Modify: `docs/validation/large-open-speed-b.md` (new). Production code only if the cause is plain waste. If so, add a test in a new file and use a separate commit.

- [ ] **Step 1: Measure** in the container. Use the 4c/A recipe: OrbStack ubuntu 24.04 arm64, Bun 1.4.5, `--privileged --init`, non-root. Scripts are under `/private/tmp/claude-501/-Users-julianshen-prj-officeview/dc98f3a9-cd56-475c-b13a-365a9ed0478e/scratchpad/` (`linux-run.sh`, `linux-open/phases.ts`); Part A's measuring agent rebuilt them, see `docs/validation/large-open-speed-a.md` "Setup".
  - Split a `visible-only` million-row `Pool.open` into: bytes copy and post, worker-side `host.open`, and reply. Use timestamps on both sides, in a scratch copy, with no repo change.
  - Compare against an in-process `DocumentHost.open`.
  - Use 5 or more interleaved runs.
- [ ] **Step 2: Report** where the roughly 4.7 s goes.
  - If one piece is plain waste that changes no behaviour, limit or deadline, fix it test-first in its own commit.
  - Otherwise, record it as "brought back to the owner".

### Task 7: Measure B and record it

**Files:**
- Modify: `docs/validation/large-open-speed-b.md`

- [ ] **Step 1: Measure.** Repeat Part A's tables (phases, `DocumentHost.open`, `Pool.open`, retained heap) at B's base (the Part A head, 8af8530f) and at B's head. Do it on macOS and in the container, under `visible-only` and `full`, with 5 or more interleaved runs and the spread reported.
- [ ] **Step 2: Write it up.** Say whether the target is met: ≤ 12 s in the container for the `visible-only` open. If not, give the gap and the next biggest phase, with no deadline changed. Add the CI estimate (×2.3) against the 30 s deadline.
- [ ] **Step 3: Commit** by path: "docs(stream): measure the strip without the waste".
