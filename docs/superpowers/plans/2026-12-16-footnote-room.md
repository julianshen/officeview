# Footnote Room Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** The body page cut leaves room for each page's footnotes, by Word's measured rules, so page breaks and footnote positions match Word.

**Architecture:** One footnote flow object, created once per layout pass in `layoutDocxPass` (`src/docx/layout.ts`), keeps the current page's footnote room and the units still to continue. The body flow asks it before placing each line or row that holds references, and tells it when a page starts and is committed. The page's notes are placed bottom-anchored at the page's content bottom when the page is committed. `attachFootnotesToPages` goes away.

**Tech Stack:** TypeScript, vitest (node environment, `canvas` measurer), bun for probes.

**Spec:** `docs/superpowers/specs/2026-12-16-footnote-room-design.md` (approved by the owner 2026-12-16).

## Global Constraints

- Documents without footnotes lay out exactly as on main. No suite without footnotes may change.
- Word fixture tolerance: 0.5 pt. Line top = Word's selection top − 0.35 pt, or + 0.10 pt on a line that holds a superscript mark (a body line with a reference, a note's first line).
- Units that cannot be placed are reported as `footnote-overflow`, never dropped silently.
- The pass loop (`layoutDocxPasses`, at most 8 passes) is unchanged and must settle.
- Existing test files are append-only. A changed expectation in an existing test needs the owner's approval with old and new values (Task 6 stops for it). New test files created on this branch may be edited.
- Do not change limits, timeouts or baselines. Do not skip tests.
- Commit by path: `git commit -F <msgfile> -- <paths>`; new files need `git add -- <path>` first. Never `git add .`/`-A` (`.claude/` is untracked and stays so). No push without the owner's yes.
- Full suite: root `npx vitest run` and `cd server && bun test` (about 35 minutes, run in the background, no source edits while it runs).

## Review Focus

1. **A reference on the first line of an empty page whose note is taller than any page.** The line is placed, the note takes what fits, the rest continues; layout ends and nothing loops. Test in Task 3.
2. **Endnotes when the document ends with footnote-only pages.** Endnotes go on the last page that holds body, above its footnotes. Test in Task 5.
3. **A reference in a row beside a float.** The row's pieces roll together, with all their notes. Test in Task 4.
4. **A continuous section with a different column while a note is still continuing.** The page keeps its room; the rest of the note is wrapped again in the new column. Test in Task 5.
5. **The pass loop with a PAGE field and footnote-only pages.** No `field-layout-nonconvergence`. Test in Task 6.

---

## File Structure

- Modify `src/docx/layout.ts`: the footnote flow (`createFootnoteFlow`), the separator height, the page-start helper and two content predicates in `layoutDocxPass`, the endnote bound; remove `attachFootnotesToPages`.
- Create `tests/docx-word-footnotes-fixture.test.ts`: the Word fixture test (acceptance).
- Create `tests/docx-footnote-room.test.ts`: the separator height and the Review Focus cases.

## Task 1: Word fixture test, with the cases not yet met marked as failing

**Files:**
- Create: `tests/docx-word-footnotes-fixture.test.ts`

**Interfaces:**
- Produces: `DONE: Set<string>`, the case letters expected to match Word. Every later task adds its letters; Task 6 removes the set.

- [ ] **Step 1: Write the test.** Model it on `tests/docx-word-page-breaks-fixture.test.ts`. Lay out `footnoteDocx()` (from `tests/fixtures/word-footnotes/docs.ts`) once in `beforeAll`. For each case in `CASES` and each line in `measurements.lines` that belongs to the case, a test named `${letter}: ${text}`:
  - Our line: the line on any page whose text (segments joined) contains the Word line's label. Labels are the body label (`/^[A-Z]\d\d/`) or the note label (`/[nm][A-Z]\d\d\.\d+/`). Search `page.lines` and `page.footnotes?.lines`.
  - Page: relative to the case's first page. Word's first page is the page of its line `${letter}01`, and ours is the page of our line `${letter}01`. Assert `ours.page − ourStart === word.page − wordStart`.
  - Top: `|line.yPx * 0.75 − (word.topPt + inset)| ≤ 0.5`. `inset` is `+0.10` when the line holds a mark, else `−0.35`. A mark is on a body line `i` where `c.notes[i]` or `c.second?.[i]` is set, and on a note line whose label ends `.01`.
  - Run it with `it` when `DONE.has(letter)`, else with `it.fails`, so cases not yet met still run and must fail.
- [ ] **Step 2: Find the cases that pass today.** Run with `DONE` empty: `npx vitest run tests/docx-word-footnotes-fixture.test.ts`. Read which cases have no failing line. Expected: A and X. If others also pass, ledger them.
- [ ] **Step 3: Set `DONE` to those letters** and run again. Expected: PASS (every `it.fails` fails, every `it` passes).
- [ ] **Step 4: Commit** `test(docx): Word footnote fixture test, cases not yet met marked failing`.

## Task 2: Separator height

**Files:**
- Modify: `src/docx/layout.ts` (near `layoutNoteBlocks`)
- Create: `tests/docx-footnote-room.test.ts`

**Interfaces:**
- Produces: `export function footnoteSeparatorHeightPx(document: DocxDocument, measure: MeasureFn, defaults: { fontFamily: string; fontSizePt: number }, continued: boolean): number`

- [ ] **Step 1: Failing tests** in the new file:
  - `separator band is one line of the separator paragraph`: for `footnoteDocx(24)`, `(false)` and `(true)` give 18.4 px (13.8 pt) within 0.05 px. For `footnoteDocx(48)`, both give 36.8 px (27.6 pt).
  - `without a separator note the band is one default line`: a document whose footnotes part has no separator note gives `singleLineHeightPx` of the document default style. Build it by filtering the parsed `document.footnotes`.
- [ ] **Step 2: Run** `npx vitest run tests/docx-footnote-room.test.ts`. Expected: FAIL (`footnoteSeparatorHeightPx` is not exported).
- [ ] **Step 3: Implement.** Take the note of type `continued ? 'continuationSeparator' : 'separator'`. Lay out its paragraphs with `layoutParagraph` at the document defaults (not the 0.85 note defaults); the empty run carries the mark's size. Sum the line heights. If there is no such note or it has no line, return `singleLineHeightPx(defaultRunStyle(defaults), measure)`.
- [ ] **Step 4: Run** the same command. Expected: PASS.
- [ ] **Step 5: Commit** `feat(docx): footnote separator height from its note paragraph`.

## Task 3: The footnote flow for paragraphs (rules 1–7)

**Files:**
- Modify: `src/docx/layout.ts`: `layoutDocxPass` (lines ~1233–1476), `attachFootnotesToPages` (removed), `PageLayout` (one field)
- Test: `tests/docx-word-footnotes-fixture.test.ts` (`DONE`), `tests/docx-footnote-room.test.ts`

**Interfaces:**
- Consumes: `footnoteSeparatorHeightPx` (Task 2); `layoutNoteBlocks`, `noteParagraphEntries`, `NoteEntry`, `NoteColumn` (existing).
- Produces, all in `layout.ts`:

```ts
/** The note area of a page: its text column and its content top and bottom (px). */
interface NoteArea { xPx: number; widthPx: number; topPx: number; bottomPx: number }
interface FootnoteFlow {
  /** A page starts: carried units take room at the top of its note area first (rule 6). True: units remain, so the page is closed to body. */
  startPage(page: PageLayout, area: NoteArea, roomFromHerePx: number): boolean
  /** A continuous section goes on on the current page: new column and bottom, same room. */
  setArea(area: NoteArea): void
  /** The y a body line or row on the current page must end at or above. */
  bodyBottomPx(): number
  /** Rules 3 and 5, without side effects: may a line ending at bottomPx, with references `ids` in order, stay on the page. */
  fits(ids: number[], bottomPx: number): boolean
  /** Assign the notes of `ids` to the page, in order. True: the last one was split, so the page is closed to body (rule 4). */
  place(ids: number[], bottomPx: number): boolean
  /** The page holds footnote units (counts as content for rule 3, not for pageBreakBefore). */
  hasUnits(): boolean
  /** Units wait to continue. */
  pending(): boolean
  /** The page is committed: lay out its units bottom-anchored at area.bottomPx under the separator band, write page.footnotes, images and tables. */
  finishPage(page: PageLayout): void
  /** Report units never placed (footnote-overflow on the page that referenced them). */
  end(pages: PageLayout[]): void
}
function createFootnoteFlow(document: DocxDocument, measure: MeasureFn, defaults: { fontFamily: string; fontSizePt: number }, imageIndex: Map<CollectedDocImage, number>, math: DocxMathContext | undefined): FootnoteFlow | undefined
```

- `createFootnoteFlow` returns `undefined` when the document has no normal footnote. Every call site is then skipped, so documents without footnotes take today's path unchanged.
- `PageLayout` gains `contentBottomPx?: number`, set by `makePage` on pages of a document with footnotes. The endnote bound in Task 5 uses it.

- [ ] **Step 1: Failing tests** in `tests/docx-footnote-room.test.ts` (Review Focus 1):
  - `a first-line reference to a note taller than any page continues it and ends`: a one-paragraph document whose footnote has 200 lines. It lays out within the test timeout. Page 1 holds the body line. Every note line is on some page, in order. There is no `footnote-overflow`.
  - `a footnote line taller than every page is reported, not looped on`: a footnote whose only paragraph is a 2000-pt inline picture. It reports `footnote-overflow`, and the body is laid out.
- [ ] **Step 2: Add B–V and Z to `DONE`** (every case but X, which passes already, and Y, which is Task 4). Run both test files. Expected: FAIL for those cases and for the two new tests.
- [ ] **Step 3: Implement the flow.** Follow design items 1–4, 6, 7 and 9–13. The decisions not in the design:
  - **Units** are made as `unitsOf` makes them today (a line, or a whole table). A note is laid out in the page's column at `fits` time and kept for the `place` that follows with the same ids.
  - **Room** = separator band (continuation band when the page's first unit continues a note already shown) + the units' heights. `bodyBottomPx() = area.bottomPx − room` (`area.bottomPx` with no units).
  - **`fits`**: each id before the last fits whole; the last gets its first unit. All of it with `bottomPx ≤ area.bottomPx − (room + the added band and units)`.
  - **`place`** takes as many units of the last note as fit. The rest is carried, and the call returns true.
  - **`roomFromHerePx`**: precompute it per section index in `layoutDocxPass`, before the section loop, as the max over this and later sections of `pageHeight − top margin − bottom margin − separator band`. A unit taller than that is reported and dropped (design item 11).
- [ ] **Step 4: Wire it into `layoutDocxPass`.**
  - Create the flow before the section loop, so it survives `pages.pop()` for a continuous section. Call `setArea` for a continuous page, and `startPage` in `makePage` for a new page.
  - **Two predicates:**
    - `pageHasBody()`, today's `pageHasContent`, used for `pageBreakBefore`, `dropsSpacingBefore`, `rowBreaksBefore` and the section-end push;
    - `pageHasAny() = pageHasBody() || flow?.hasUnits()`, used for the roll check (line ~1368, which today inlines the predicate), `allowFirstRowOverflow`, the `consumedRows === 0` check and `commitPage`'s push.
  - **One page-start helper** replaces each `commitPage()`. It calls `flow.finishPage` on the page it commits, then makes pages while `startPage` returns true (footnote-only pages, each committed). Callers compute `shift = contentTop − line.yPx` only after it returns.
  - **The roll check** for each row of lines:
    - The bound is `flow.bodyBottomPx()` instead of `contentBottom`.
    - When the row holds `footnoteReference` ids, it rolls if `!flow.fits(ids, rowBottom + shift) && pageHasAny()`.
    - After placing the row, if `flow.place(...)` returns true, call the page-start helper before the next row.
  - **End of the document:** after the section loop, while `flow.pending()`, add footnote-only pages with the last section's geometry, through `makePage`. Then `flow.end(pages)`. Call `finishPage` for the last page before `attachEndnotesToPages`.
  - Remove `attachFootnotesToPages` and its call. Endnotes keep their code here; their bound moves in Task 5.
- [ ] **Step 5: Run** `npx vitest run tests/docx-word-footnotes-fixture.test.ts tests/docx-footnote-room.test.ts`. Expected: PASS (B–V and Z match Word; A and X are unchanged).
- [ ] **Step 6: Run the other footnote suites:** `npx vitest run tests/docx-footnote-continuation.test.ts tests/docx-word-compatibility.test.ts tests/docx-search-across-lines.test.ts tests/search-across-pages.test.ts tests/paged-word-count.test.ts`. Write every failing test, with its old expectation and our new value, to `<workspace>/approval.md`, then commit. Do not edit those tests: they wait for Task 6.
- [ ] **Step 7: Run the Word fixture suites without footnotes:** `npx vitest run tests/docx-word-page-breaks-fixture.test.ts tests/docx-word-float-wrap-fixture.test.ts tests/docx-word-line-metrics-fixture.test.ts tests/docx-omml-word-fixture.test.ts`. Expected: PASS, unchanged.
- [ ] **Step 8: Commit** `feat(docx): body leaves room for footnotes during the page cut`.

## Task 4: Table rows and rows beside a float (rule 8)

**Files:**
- Modify: `src/docx/layout.ts` (the table branch of `layoutDocxPass`)
- Test: `tests/docx-word-footnotes-fixture.test.ts` (`DONE`), `tests/docx-footnote-room.test.ts`

**Interfaces:**
- Consumes: `FootnoteFlow` (Task 3); `layoutTableRows`'s existing `stopBeforeRow`.

- [ ] **Step 1: Failing tests:**
  - Add Y to `DONE`.
  - `a reference beside a float rolls with its row and keeps its note` (Review Focus 3): a page that ends with a paragraph beside a square-wrapped float, and a reference in the last row. The note must be on the same page as the reference, and every piece of that row must be on one page.
- [ ] **Step 2: Run** both files. Expected: FAIL (Y; the float test only if the row check misses the pieces).
- [ ] **Step 3: Implement.**
  - A body table is laid out in chunks that end before the next row holding a footnote reference (`stopBeforeRow` = the lesser of that row and the existing page-break row).
  - The chunk's `maxHeightPx` is `flow.bodyBottomPx() − y`.
  - A row with references is laid out alone, then checked with `fits(ids, y + rowHeight)` as a line is. If it does not fit and `pageHasAny()`, start a page and lay it out again there. Otherwise place it and `place` its notes.
  - A row that does not fit even alone follows today's row rules (design non-goal).
- [ ] **Step 4: Run** both files and the Step 6 and 7 suites of Task 3. Expected: fixture and room tests PASS; suites without footnotes unchanged. Append new failures to `approval.md`.
- [ ] **Step 5: Commit** `feat(docx): table rows leave room for their footnotes`.

## Task 5: Sections and endnotes

**Files:**
- Modify: `src/docx/layout.ts` (`attachEndnotesToPages`, `setArea` use)
- Test: `tests/docx-footnote-room.test.ts`

- [ ] **Step 1: Failing tests:**
  - `endnotes go on the last page with body, above its footnotes` (Review Focus 2): the document ends with a reference to a 150-line footnote and an endnote reference. The endnote lines are on the last page whose `lines` are not empty, ending above its footnote separator band. There is no `endnote-overflow`.
  - `a continuous section with a narrower column keeps the page's room and rewraps the continuing note` (Review Focus 4): the note continues into a page shared by a continuous section with larger side margins. The continued lines are within the new column's x range, and no body line overlaps a note line.
  - `the note area ends at the content bottom with a footer`: a section whose footer is taller than the bottom margin. The last note line ends at the page's `contentBottomPx` within 0.5 px.
- [ ] **Step 2: Run** `npx vitest run tests/docx-footnote-room.test.ts`. Expected: the endnote and footer tests FAIL; the section test may pass from Task 3 (ledger it if so).
- [ ] **Step 3: Implement.**
  - Endnotes target the last page with body lines, not `pages.at(-1)`.
  - Their bottom is the page's `contentBottomPx`, falling back to today's `footer.yPx − 20` / `heightPx − 96` when unset. Above footnotes, it is the footnote separator band's top. The PR #184 measure-first logic stays.
  - Fix whatever the section test shows.
- [ ] **Step 4: Run** the room tests and the Task 3 Step 6 and 7 suites. Expected: room tests PASS, suites without footnotes unchanged. Append to `approval.md`.
- [ ] **Step 5: Commit** `feat(docx): endnotes and sections with footnote room`.

## Task 6: Whole-document acceptance, then STOP for the owner

**Files:**
- Modify: `tests/docx-word-footnotes-fixture.test.ts`, `tests/docx-footnote-room.test.ts`
- Modify after approval only: `tests/docx-footnote-continuation.test.ts` and the other suites listed in `approval.md`

- [ ] **Step 1: Failing tests:**
  - `has as many pages as Word`: 52 pages.
  - `separator48`: lay out `footnoteDocx(48)`. Each line in `measurements.separator48.lines` has the same absolute page and its top within 0.5 pt (same inset rule).
  - `the pass loop settles with a PAGE field and footnote-only pages` (Review Focus 5): case Q's body with a footer holding a PAGE field. No page has `field-layout-nonconvergence`, and the footer numbers run 1..n.
  - Remove `DONE` and `it.fails`: every case runs with `it`.
- [ ] **Step 2: Run** `npx vitest run tests/docx-word-footnotes-fixture.test.ts tests/docx-footnote-room.test.ts`. Fix the causes until PASS. Do not change the tolerance or the insets.
- [ ] **Step 3: Commit** `test(docx): whole Word footnote fixture and separator48`.
- [ ] **Step 4: STOP.** Send the owner `approval.md` as a table: test, old value, new value, and the rule that changes it (or "retired: the scenario no longer exists"). Wait for a yes on each. This is a stop for the executor, not a ruling.
- [ ] **Step 5: After approval:** edit only the approved expectations. Run the full suite in the background (root `npx vitest run`, then `cd server && bun test`), plus `npx tsc --noEmit`, `npx tsc -p tsconfig.scripts.json --noEmit`, server tsc and `~/.claude/trust-kit/hooks/stop-gate.sh --all`. Expected: green, except any failure that also fails on main (name it).
- [ ] **Step 6: Commit** `test(docx): footnote expectations for room in the body (owner-approved)`. Then run runtime-verify on the fixture document in the viewer: a page with a note, a split note and its continuation, a footnote-only page, 0 console errors. Then use evidence-pr. Ask before pushing.
