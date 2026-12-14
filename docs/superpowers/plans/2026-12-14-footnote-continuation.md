# Footnote Continuation Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Word footnotes are laid out at their measured height, and lines that don't fit continue on the next page instead of being dropped.

**Architecture:**
- `attachFootnotesToPages` (`src/docx/layout.ts`) becomes a page-by-page pass with a carry-over list.
- Each page lays out its notes at a provisional position. It then places the whole list (carried lines first) bottom-up from the measured total height. It keeps the lines that fit and carries the rest, shifted, to the next page.
- The body layout is untouched.

**Tech Stack:** TypeScript, vitest (node environment, `canvas` measurer).

**Spec:** `docs/superpowers/specs/2026-12-14-footnote-continuation-design.md`

## Global Constraints

- **Body layout untouched:** no change to body text layout or to any page without footnotes. Word fixture tests and goldens pass unchanged.
- **Placement rule:** area top = `max(bottom − H, lowest body line + 12)`, where `H` is the measured total height and `bottom` is today's `bottomY` (`footer.yPx − 20`, or `heightPx − 96` when there is no footer).
- **Separator:**
  - Normal: `{ xPx: margin, yPx: firstLine.yPx − 6, widthPx: 144 }`.
  - When the area starts with carried lines, `widthPx` = the text column width (`contentWidth`).
- **Out of scope:** endnotes (`attachEndnotesToPages`) keep today's behaviour.
- **Last page:** lines still carried past it are dropped, and the last page gets the `footnote-overflow` diagnostic.
- **Images:** an image moves with its line and is pushed only onto the page that keeps that line.
- **Existing tests:** existing test files are append-only. New tests go in the new file `tests/docx-footnote-continuation.test.ts`.
- **Full suite:** root `npx vitest run` AND `cd server && bun test`.

## Review Focus

1. **A carried line whose paragraph also has lines kept on the earlier page.** Find must still match a phrase across the continuation (one paragraph source). Covered by the test in Task 2.
2. **A page with no references of its own that receives carried lines.** It must still get a footnote area (today such pages `continue` early). Covered in Task 2.
3. **A footnote containing a table that does not fit.** It must not be drawn on the wrong page or carried in pieces. Rule: a table block is placed only when it fits whole; otherwise it is dropped and the page reports `footnote-overflow`, as today. Covered in Task 2.
4. **An inline picture on a carried line.** It paints on the page that keeps the line, at the shifted y. Covered in Task 2.
5. **Single-page documents that overflow today**, such as the existing `P1-pagination` tests in `tests/docx-word-compatibility.test.ts`. They still clamp with the diagnostic, because there is no later page. Run them in every task.

---

### Task 1: Footnotes at their measured height

**Files:**
- Modify: `src/docx/layout.ts`, function `attachFootnotesToPages`
- Test: `tests/docx-footnote-continuation.test.ts` (new)

**Interfaces:**
- Produces: `shiftNoteLine(line: LineBox, dy: number): LineBox`, a module-private helper in `src/docx/layout.ts`.
  - It returns a copy with `yPx`, `baselinePx` and each `seg.transform.f` shifted by `dy`.
  - It also shifts each `inlineImages[].yPx` and its `clip` (via `shiftedImageClip`).

**Test setup.** Build documents the way `tests/docx-search-across-lines.test.ts` does:
- `load(body, columnPx)` builds a JSZip document.
- `doc.footnotes = [{ id, paragraphs, blocks }]` is assigned after parsing.
- Body references use `<w:footnoteReference w:id="1"/>`.
- The measurer is `createMeasurer(createCanvas(10,10).getContext('2d'))`.

Copy the small helpers you need into the new file; don't import from the other test file.

- [ ] **Step 1: Write the failing test** `a wrapped footnote on a half-empty page shows every line`.
  - Setup:
    - one short body paragraph with a reference to note 1;
    - note 1 is one paragraph of `words('f', 40)`;
    - the column is 300 px, so the note wraps to 3 or more lines.
  - Assert:
    - `pages[0].footnotes!.lines` has as many lines as `layoutParagraph` gives the note alone;
    - the joined words of those lines equal all 40 words;
    - `pages[0].diagnostics ?? []` does not contain `'footnote-overflow'`;
    - the last line's `yPx + heightPx` ≤ the page's note bottom (`heightPx − 96`, since there is no footer).
- [ ] **Step 2: Run it.**
  - Command: `npx vitest run tests/docx-footnote-continuation.test.ts`
  - Expected: FAIL, with fewer lines than expected and the `footnote-overflow` diagnostic present.
- [ ] **Step 3: Implement.**
  - Lay the notes out with `layoutNoteBlocks` at a provisional `startY` of `lowestBodyY + 12`.
  - Set `H` = the sum of the entries' `line.heightPx`.
  - Set top = `max(bottomY − H, lowestBodyY + 12)`.
  - Shift every entry with `shiftNoteLine` by `top − provisionalStart`, and shift its image boxes and the table records `layoutNoteBlocks` pushed by the same `dy`.
  - Then clamp as today.

  Drop the one-line-per-paragraph estimate (`estUnits`, `neededHeight`). Endnotes keep their own code path unchanged.
- [ ] **Step 4: Run it.**
  - Command: `npx vitest run tests/docx-footnote-continuation.test.ts tests/docx-word-compatibility.test.ts tests/docx-search-across-lines.test.ts`
  - Expected: PASS.
- [ ] **Step 5: Check the anti-goal.**
  - Run the Word fixture and golden tests: `npx vitest run tests/ -t "fixture|golden|float-wrap|line-metrics|page-break"`.
  - Then run the full suite (vitest and server bun).
  - Expected: no new failures. Any change in a footnote position on an existing golden is a finding for the owner, not something to re-baseline.
- [ ] **Step 6: Commit** `fix(docx): lay footnotes out at their measured height`.

### Task 2: Continue footnotes onto the next page

**Files:**
- Modify: `src/docx/layout.ts`, function `attachFootnotesToPages`
- Test: `tests/docx-footnote-continuation.test.ts` (append)

**Interfaces:**
- Consumes: `shiftNoteLine` from Task 1.
- Produces: no new exports. `PageLayout.footnotes` keeps its shape. `separator.widthPx` becomes the column width on a page whose area starts with carried lines.

**The pass.** Walk the pages in order, holding `carry: Array<{ line: LineBox; images: ImageBox[] }>`.

For each page:
- Entries = `carry`, then this page's own notes laid out by `layoutNoteBlocks`. A page with an empty `carry` and no references is skipped, as today.
- Compute `H` and top as in Task 1.
- Walk the entries from top. Keep an entry while `y + heightPx ≤ bottomY`. At the first entry that doesn't fit, it and every later entry go to the new `carry`, in order.
- Kept entries are shifted to their slot and their images pushed onto this page.
- Table rule:
  - A table block's lines are kept only if all of them fit.
  - Otherwise they and the table record are dropped, and the page reports `footnote-overflow`. They are never carried.
  - To do this, `layoutNoteBlocks` must return each table record with its entries instead of pushing it onto `page.tables`. Change only the footnote caller's handling; `attachEndnotesToPages` pushes its table records as before.
- After the last page, a non-empty `carry` adds `footnote-overflow` to the last page.

- [ ] **Step 1: Write the failing tests** (append to `tests/docx-footnote-continuation.test.ts`):
  - **`a footnote on a full page continues at the top of the next page`.**
    - Setup:
      - fill page 1 with body lines;
      - the last body paragraph on page 1 references note 1;
      - note 1 = `words('f', 120)`;
      - page 2 has more body text and no references.
    - Assert:
      - page 1 and page 2 both have `footnotes`;
      - their lines' words, joined in order, equal all 120 words;
      - page 2's first footnote line starts with the word after page 1's last;
      - `pages[1].footnotes!.separator!.widthPx` equals the column width;
      - `pages[0].footnotes!.separator!.widthPx === 144`;
      - neither page reports `footnote-overflow`.
  - **`the next page's own footnote follows the continued lines`.** As above, but page 2 references note 2 = `'second note'`. Its line comes after every continued line, with a greater `yPx`.
  - **`a footnote with no room moves wholly to the next page`.** Page 1's body ends within one note line of `bottomY`. Assert:
    - page 1 has no `footnotes`;
    - page 2's footnote lines hold every word of note 1.
  - **`a continuation off the last page reports overflow`.** This is a one-page document whose note can't fit. `pages[0].diagnostics` contains `'footnote-overflow'`.
  - **`a picture on a continued line paints on the next page`.**
    - Note 1 ends with an inline picture paragraph that gets carried. Build it with the `picPara` pattern from `tests/docx-word-compatibility.test.ts` (`P1-pagination ... endnotes` test).
    - Assert:
      - `pages[0].images` has none;
      - `pages[1].images` has one, whose `yPx` lies within page 2's footnote area.
  - **`a footnote table that does not fit is dropped, not split`.** Page 1 has a note with a 6-row table that cannot fit. Assert:
    - no table record from the note is on page 2;
    - page 1 reports `footnote-overflow`.
  - **`body lines are unchanged by footnote continuation`.** For the full-page document above, every page's `lines` (`yPx` and joined text) equal those of the same document with the reference removed.
  - **`find matches a phrase across the footnote continuation`.** Using the full-page document, take the last word of page 1's notes and the first of page 2's. Build the index the way `tests/docx-search-across-lines.test.ts` does (`buildTextIndex` over `renderPages`). Assert:
    - `findMatches(index, `${a} ${b}`)` has length 1;
    - its `pages` cover pages 0 and 1.
- [ ] **Step 2: Run them.**
  - Command: `npx vitest run tests/docx-footnote-continuation.test.ts`
  - Expected: the new tests FAIL. The body-unchanged test may already pass, which is fine; it guards the anti-goal.
- [ ] **Step 3: Implement the pass** as described above.
- [ ] **Step 4: Run the tests.**
  - Command: `npx vitest run tests/docx-footnote-continuation.test.ts tests/docx-word-compatibility.test.ts tests/docx-search-across-lines.test.ts`
  - Expected: PASS.
- [ ] **Step 5: Run the full suite** (vitest and server bun), `npx tsc --noEmit` and `~/.claude/trust-kit/hooks/stop-gate.sh --all`. Expected: no new failures; the known `slideshow-screens` drag hint fails on main too.
- [ ] **Step 6: Commit** `feat(docx): footnotes continue onto the next page`.
- [ ] **Step 7: Collect runtime evidence.**
  - Open a 2-page document with a continued footnote in the viewer (`src/debug/viewer-e2e.html`).
  - Screenshot both pages and check that the continued lines and the long separator are visible.
  - Search a phrase across the continuation.
  - Save to `.claude/evidence/footnote-continuation/`. Expected: 0 console errors.
