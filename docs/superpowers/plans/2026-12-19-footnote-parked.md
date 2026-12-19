# Parked Footnote Items Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Each of the six parked footnote and endnote items is matched to Word 16.115, closed with a test, or left
documented with Word's capture.

**Architecture:**
- **The reference.** A new Word fixture, `word-footnotes-edge`, is built the same way as `word-footnotes`. It holds one
  case per item, captured once from Word.
- **The test.** A fixture test checks our layout against it. Cases not yet fixed sit in an `OPEN` list, and the test
  checks that each of them still differs from Word.
- **The fixes.** Each fix task removes its case from `OPEN`. Every fix is in `src/docx/layout.ts`.

**Tech Stack:** TypeScript, vitest, JSZip, node-canvas, Word 16.115 for Mac (AppleScript), and PDFKit through
`scripts/word-page-breaks/lines.swift`.

**Spec:** `docs/superpowers/specs/2026-12-18-footnote-parked-design.md`

## Global Constraints

- **Frozen files.** Existing test files are append-only. `tests/fixtures/word-footnotes/docs.ts` and its
  `measurements.json` are not edited.
- **Nothing that passes today may change.** After every task, these pass unchanged:
  - `tests/docx-word-footnotes-fixture.test.ts` (1,609 lines);
  - the page-break, float-wrap, line-metrics and OMML Word fixtures;
  - `npx vitest run tests/docx`;
  - the goldens.
- **Tolerances.** Body and footnote lines must be within 0.5 pt of Word's height (`TOLERANCE_PT = 0.5`), using the
  inset constants from `tests/docx-word-footnotes-fixture.test.ts`:
  - `INSET_PT = -0.35`;
  - `MARK_INSET_PT = 0.1`.

  A new inset needs its own measured constant, with its derivation in a comment.
- **Endnote lines are checked by page only** (owner, 2026-12-18). Endnotes stay stacked above the footnotes (#184).
  Endnotes that don't fit continue on the next page, stacked there the same way.
- **Unmatchable items.** An item that can only be matched by moving a line in an existing fixture, or where Word drops
  or overlaps text, stays in `OPEN`, documented. It is not forced.
- **No special cases.** A fix states Word's rule. It never tests case labels or sizes.
- **Documents without footnotes and endnotes take exactly today's path.**
- **Git.** Commit by path: `git commit -F <msg> -- <paths>`. New files need `git add -- <path>` first. Never `git add .`.
  Commit trailers:
  - `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>`
  - `Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG`
- **Word capture rules** (memory `word-capture-scripting`):
  - Before scripting, take a screenshot to check the user isn't typing.
  - Never close a document by caption or index.
  - Use `open file name "<posix path>"`.
  - Never grant Word's file-access dialog yourself. Copy the new content over an already-granted file in
    `.worktrees/omml-word-compare/compare-tmp/fw/`, such as `gap-18.docx`.
  - Never kill Word.

## Review Focus

1. **Endnotes continuing onto a page that also continues a footnote.** Both are shown on that page. The endnotes are
   stacked above the footnote area, and nothing is lost. Test in Task 4.
2. **A document whose endnote overflow adds a page, with a NUMPAGES field in its footer.** Every page shows the new
   total. Test in Task 4.
3. **Endnotes that don't fit, in a document without footnotes.** They continue on a new page, as they do with
   footnotes. Test in Task 4.
4. **A continuous section with footnotes before the break and none after it** (and the reverse). The footnotes stay on
   their page; this matches today's behaviour. Test in Task 5.
5. **A title-page section with no first-page header.** The room is the same as today. Test in Task 7.

---

### Task 1: Fixture builder, capture script and a layout sanity test

**Files:**
- Create:
  - `tests/fixtures/word-footnotes-edge/docs.ts`
  - `scripts/word-footnotes-edge/capture.ts`
  - `tests/docx-word-footnotes-edge-fixture.test.ts`

**Interfaces:**
- **Produces, in `docs.ts`:**
  ```ts
  export interface EdgeSection {
    /** How the section starts; the case's first section always starts a new page. */
    start: 'nextPage' | 'continuous'
    lines: number
    /** Body line (1-based, counted across the case) → footnote line count. */
    notes?: Record<number, number>
    /** Body line → endnote line count (labelled `e`). */
    endnotes?: Record<number, number>
    /** Bottom margin in twips (default 1440). */
    bottomTwips?: number
    /** Lines in the default header (12 pt; 0 or absent = none). */
    headerLines?: number
    /** A title page whose first-page header has this many lines. */
    titlePgHeaderLines?: number
  }
  export interface EdgeCase { letter: string; sections: EdgeSection[] }
  export type EdgeDoc = 'main' | 'endnote-fit' | 'endnote-over' | 'contsep'
  export const DOCS: Record<EdgeDoc, EdgeCase[]>
  /** `contsepHalfPoints`: the continuation separator paragraph's size; used only by 'contsep' (default 24). */
  export function edgeDocx(doc: EdgeDoc, contsepHalfPoints?: number): Promise<Uint8Array>
  ```
- **Labels.** They follow `word-footnotes`:
  - body lines are `<letter><nn>`, numbered across all of a case's sections;
  - footnote lines are `n<letter><nn>.<mm>`;
  - endnote lines are `e<letter><nn>.<mm>`.
- **Endnotes part.** It has the endnote separators at ids -1 and 0. Endnote text is 10 pt Times New Roman.
- **Body and note formatting.** It is copied from `word-footnotes/docs.ts`: the font, `PPR_REST`, `PG` and
  `SETTINGS`. Add `<w:endnotePr>` for the endnote separators.

**Steps:**

- [ ] **Step 1: Fill `DOCS`.** Each case gets a comment saying which item it shows and why its sizes do.
  - **`main`:**
    - `C` (item 3): 30 lines with a 1-line note at line 25, then a `continuous` section with `bottomTwips: 2880`
      and 25 lines with a 3-line note at line 40.
    - `H` (item 4): 50 lines with a 25-line note at line 40, then a `nextPage` section with `headerLines: 12` and
      30 lines with a 1-line note at line 55.
    - `T` (item 5a): a one-page section, `titlePgHeaderLines: 10`, 30 lines with a 20-line note at line 20.
    - `U` (item 5b): `headerLines: 8` and `titlePgHeaderLines: 2`, 120 lines with a 30-line note at line 45.
    - Adjust these sizes if the layout sanity test shows a case doesn't put its item on the page boundary.
      Record why in the comment.
  - **`endnote-fit`:** `E`, 40 lines with a 2-line note at line 5 and a 3-line endnote at line 10. They fit.
  - **`endnote-over`:** `F`, 46 lines with a 2-line note at line 5, and endnotes of 3 and 20 lines at lines 10
    and 20. They don't fit.
  - **`contsep`:** filled by Task 2, or left empty.
- [ ] **Step 2: Write `capture.ts`.** Copy the shape of `scripts/word-footnotes/capture.ts`:
  - `docx <doc> <out.docx> [contsepHalfPoints]` writes a document;
  - `measure <doc> <lines.txt> <word version>` prints `{ word, date, pages, lines }` for that doc.

  `measurements.json` maps each `EdgeDoc` to one of those objects.
- [ ] **Step 3: Write the sanity test** in `tests/docx-word-footnotes-edge-fixture.test.ts`. For each doc in `DOCS`
  that has cases, lay it out with `layoutDocx`, as `layoutFixture` does in the old test. Then check:
  - every body, footnote and endnote label appears exactly once in our pages (body, `page.footnotes`, and the
    endnote lines);
  - none of them is missing.

  Name the test `'<doc>: every labelled line is laid out once'`.
- [ ] **Step 4: Run** `npx vitest run tests/docx-word-footnotes-edge-fixture.test.ts`. Expected: pass for `main` and
  `endnote-fit`. `endnote-over` fails, because its endnotes are reported and not drawn (item 1). Mark that one case
  `it.fails` with a comment naming item 1; Task 4 turns it back into `it`.
- [ ] **Step 5: Commit** the three files: "test(docx): edge-case footnote fixture builder".

### Task 2: Item 2 sweep (tall continuation separator)

**Files:**
- Create: `tests/docx-footnote-parked.test.ts`
- Modify: `tests/fixtures/word-footnotes-edge/docs.ts`, only if the sweep reaches the case.

**Interfaces:** consumes the private builder helpers of `docs.ts`. Export a
`sweepDocx(contsepHalfPoints: number, refLine: number, noteLines: number): Promise<Uint8Array>` from `docs.ts`: one
50-line page with a note at `refLine`, plus a second note at `refLine + 1`.

**Steps:**

- [ ] **Step 1: Write the test** `'a taller continuation separator never loses footnote text'`. For every combination
  below, lay the document out and expect no page's `diagnostics` to contain `'footnote-overflow'`:
  - `contsepHalfPoints` in `[24, 36, 48, 60, 72, 84, 96]` (12–48 pt);
  - `refLine` in 30..49;
  - `noteLines` in 1..60.

  Every note fits one page's note room, so any overflow is lost text. That is items 2a and 2b. The run must take
  under 30 s; if it is slower, measure, and step `noteLines` by 2 with a comment saying so.
- [ ] **Step 2: Run** `npx vitest run tests/docx-footnote-parked.test.ts`.
  - **It passes:** both items are closed. Add a comment that the test is the evidence. Commit
    "test(docx): sweep shows a taller continuation separator loses no text".
  - **It fails:** record the first failing combinations in the ledger. Add a `contsep` case `S` to `DOCS` with the
    smallest one, mark the sweep `it.fails` with a comment naming item 2, and commit. Task 8 fixes it.

### Task 3: Word capture and the fixture test

**Files:**
- Create: `tests/fixtures/word-footnotes-edge/measurements.json`
- Modify: `tests/docx-word-footnotes-edge-fixture.test.ts` (created on this branch, so it may be edited)

**Steps:**

- [ ] **Step 1: Write each document** with `bun scripts/word-footnotes-edge/capture.ts docx <doc> <path>`. Write
  `contsep` with Task 2's separator size, and only if it has cases.
- [ ] **Step 2: Export each document to PDF in Word**, following the capture rules in Global Constraints:
  1. Take a screenshot.
  2. Copy the document over `.worktrees/omml-word-compare/compare-tmp/fw/gap-18.docx`.
  3. Open it with `open file name`, and check that `full name of active document` is that path.
  4. Save it as PDF next to it, as `gap-36.pdf`, which is already granted.
  5. Run `./lines <pdf> > <doc>.txt`.

  If Word asks for file access, cancel and stop: ask the user to grant it.
- [ ] **Step 3: Write the measurements.** Run `capture.ts measure` for each document and assemble `measurements.json`.
  Spot-check one page per case against the PDF.
- [ ] **Step 4: Add the fixture checks** to the test file, mirroring `tests/docx-word-footnotes-fixture.test.ts`:
  - page count per doc;
  - for body and `n` lines, the page within the case and the top within 0.5 pt;
  - for `e` lines, the page within the case only.

  Add `const OPEN = new Set<string>([...])` with every case letter that differs from Word today, and add the
  ratchet test `'<letter> still differs from Word (remove from OPEN when fixed)'`, which passes only while at least
  one of its lines mismatches. Cases in `OPEN` skip the per-line checks.
- [ ] **Step 5: Run the file.** Expected: everything passes, and `OPEN` lists exactly the cases that differ. Write in
  the ledger which items Word handles as we already do. Those items are matched and need no fix.
- [ ] **Step 6: Commit** "test(docx): Word 16.115 capture of the parked footnote cases".

### Task 4: Item 1 — endnotes that don't fit continue on the next page

**Files:**
- Modify: `src/docx/layout.ts`, at `attachEndnotes` (~2184) and the end-of-layout block (~1553–1590).
- Test:
  - `tests/docx-word-footnotes-edge-fixture.test.ts` (case `F` leaves `OPEN`, and Task 1's `it.fails` becomes `it`);
  - append to `tests/docx-endnote-page.test.ts`.

**Interfaces:** endnote lines that don't fit above the endnote page's footnotes (or above its content bottom) go on
new pages added after it. On those pages they are stacked the same way, bottom-anchored. `endnote-overflow` is
reported only for a single endnote line taller than a whole page.

**Steps:**

- [ ] **Step 1: Write the failing tests**, appended to `tests/docx-endnote-page.test.ts`:
  - `'endnotes that do not fit continue on the next page'`: every endnote label appears, and the last page holds the
    rest;
  - `'continued endnotes share a page with a continued footnote'` (Review Focus 1);
  - `'a NUMPAGES footer counts the endnote page'` (Review Focus 2): every footer shows the final count;
  - `'endnotes continue without footnotes'` (Review Focus 3).

  Expect no `'endnote-overflow'` in any of them.
- [ ] **Step 2: Run them** and watch them fail on `endnote-overflow` and on the missing labels.
- [ ] **Step 3: Implement.** The new page is made inside the layout pass, so that page numbers and the page count
  settle like any other page.
- [ ] **Step 4: Run** the edge fixture, the endnote-page tests and the Global Constraints suites. Expected: all pass,
  and `F` is out of `OPEN`.
- [ ] **Step 5: Commit** "fix(docx): endnotes that do not fit continue on the next page".

### Task 5: Item 3 — a continuous section that raises the content bottom

**Files:**
- Modify: `src/docx/layout.ts`, at `setArea` (~1812) and its call (~1308).
- Test: the edge fixture (case `C`), and append to `tests/docx-footnote-room.test.ts`.

**Steps:**

- [ ] **Step 1: Write the Review Focus 4 tests.** Footnotes before a continuous break with none after it, and the
  reverse: the notes stay on their page. Run them; they should pass today, and they guard the fix.
- [ ] **Step 2: Make case `C` match Word.** Change `setArea` so the footnotes on a page whose section changes mid-page
  follow Word's rule, as the capture shows it. If a whole footnote still moves to the next page in Word, add the
  missing warning instead.
- [ ] **Step 3: Run** the edge fixture and the Global Constraints suites. Expected: all pass, and `C` is out of `OPEN`.
  If an existing fixture line would move, revert, keep `C` in `OPEN` with a comment giving the reason, and write it
  in the ledger.
- [ ] **Step 4: Commit** "fix(docx): footnotes across a continuous section with a raised bottom".

### Task 6: Item 4 — a later section's tall header

**Files:**
- Modify: `src/docx/layout.ts`, at `roomAfter` (~1249–1258).
- Test: the edge fixture (case `H`).

**Steps:**

- [ ] **Step 1: Replace the margin-based room.** The room counts a later section's header and footer where they are
  taller than its margins, so a footnote that doesn't fit under that header is reported when Word reports it, or
  placed where Word places it.
- [ ] **Step 2: Run** the edge fixture and the Global Constraints suites. Expected: `H` is out of `OPEN`, and
  everything else is unchanged.
- [ ] **Step 3: Commit** "fix(docx): later sections' room counts their headers".

### Task 7: Item 5 — the title-page room estimate

**Files:**
- Modify: `src/docx/layout.ts`, at `makePage` (~1311).
- Test: the edge fixture (cases `T` and `U`), and append to `tests/docx-footnote-room.test.ts`.

**Steps:**

- [ ] **Step 1: Write the Review Focus 5 test.** A title-page section with no first-page header gets the same room as
  today. Run it; it passes, and it guards the fix.
- [ ] **Step 2: Replace the estimate.** A title page's later room is the room under the section's default header and
  footer, and there is none when the section has only one page.
- [ ] **Step 3: Run** the edge fixture and the Global Constraints suites. Expected: `T` and `U` are out of `OPEN`.
- [ ] **Step 4: Commit** "fix(docx): title-page sections estimate later room from their default header".

### Task 8: Item 2 fix (only if Task 2's sweep failed)

**Files:**
- Modify: `src/docx/layout.ts`, at the continuation room (`continuedBandPx`, ~1894).
- Test: Task 2's sweep goes back from `it.fails` to `it`, and case `S` leaves `OPEN`.

**Steps:**

- [ ] **Step 1: Fix.** Where moving the reference line would keep the note whole, the line moves instead of the note
  being dropped; and a page is not closed to body for a part that cannot be placed on the next page.
- [ ] **Step 2: Run** the sweep, the edge fixture and the Global Constraints suites. Expected: all pass.
- [ ] **Step 3: Commit** "fix(docx): a taller continuation separator loses no footnote text".

### Task 9: Item 6 — the zero-width column warning goes on the right page

**Files:**
- Modify: `src/docx/layout.ts`, where the zero-width note column reports (search for the `'footnote-overflow'`
  pushes in `createFootnoteFlow`).
- Test: append to `tests/docx-footnote-parked.test.ts`.

**Steps:**

- [ ] **Step 1: Write the test** `'a zero-width column reports its note on the page the line lands on'`. Use the
  zero-width-column document from the existing `tests/docx-footnote-room.test.ts` cases, with the reference line set
  to move to page 2. Expect `pages[1].diagnostics` to contain `'footnote-overflow'`, and `pages[0].diagnostics` not
  to.
- [ ] **Step 2: Run it** and watch it fail.
- [ ] **Step 3: Implement.** The report happens when the line is placed, not when it is first tried.
- [ ] **Step 4: Run** the file and the Global Constraints suites. Expected: all pass.
- [ ] **Step 5: Commit** "fix(docx): a zero-width column warns on the page its line lands on".

### Finish

At the end, `OPEN` holds only the items left documented. Each one is in the ledger with its reason, for the PR's
"Not verified" section. Then run evidence-pr. The runtime evidence is the `endnote-over` document in the viewer: its
endnotes continued on the last page, found by searching.
