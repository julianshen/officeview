# Parked footnote items (design)

Owner's pick, 2026-12-18: clear the footnote and endnote items parked by PRs #188 and #193. Approach A: one Word
capture session, one PR.

## Why

The owner wants the list cleared, not a particular document fixed. "Cleared" means each item below ends in one of
two states:

- **Matches Word:** our layout puts the lines where Word 16.115 does, and a fixture test pins it.
- **Closed:** a test shows that no document reaches the case, or that its only effect is a diagnostic that Word doesn't
  have. The PR says which items were closed and why.
- **Left documented** (owner, 2026-12-18): this applies when matching Word would move a line in an existing Word
  fixture, or when Word itself drops or overlaps text in the case. The item stays open. Word's capture is committed
  as evidence, and the PR gives the reason. The PR still merges with the other items done.

## The items

They are listed most harmful first. "Lost" means text is not drawn, with a warning.

1. **Endnotes with no room above the footnotes** (#193, decision 2). Today they are reported as `endnote-overflow`
   and not drawn. Word puts endnotes after the last body line. When there is no room, Word continues them on the next
   page. **Lost.**

   Owner, 2026-12-18: keep stacking. Endnotes that don't fit continue on the next page, stacked there the same way:
   bottom-anchored above that page's footnotes, if it has any. They are checked by page only.
2. **A continuation separator taller than the normal one** (#188, after `2b29eeb6`). Both cases need a note line in
   a narrow height range:
   - (a) a later part of a note is dropped where moving its reference line would have saved it;
   - (b) a page is closed to body text for a part that is then dropped on the next page. This was found by reading
     the code, not reproduced.

   **Lost** in both, and rare.
3. **A continuous section that raises the page's content bottom** can move a whole footnote to the next page without
   a warning. Nothing is lost; the footnote's page may be wrong.
4. **A later section with a tall header** is judged by its margins (`roomAfter`). A footnote that fits the margins but
   not the room under that header holds up later footnotes until that section. Nothing is lost.
5. **The title-page room estimate** (`first ? heightPx - m.top - m.bottom`) can count room that doesn't exist:
   - a one-page section;
   - a default header taller than the margin.

   The footnote then waits one page before it is reported.
6. **A zero-width footnote column's warning lands on the page where its line was first tried**, not the page the line
   moved to. This is a diagnostic only.

## Goals

1. **One capture document (or a few, see below)** in a new fixture, `tests/fixtures/word-footnotes-edge/`, with:
   - a case builder `docs.ts`;
   - Word's lines in `measurements.json`;
   - a capture script `scripts/word-footnotes-edge/capture.ts`.

   It is built the way `tests/fixtures/word-footnotes` is: labelled single-line body paragraphs (12 pt Times New
   Roman), labelled footnote lines (10 pt), widow control off, no paragraph spacing. Each case starts on a new page
   with a next-page section break, so cases don't affect each other. A case may contain its own continuous and
   title-page sections.
2. **A new fixture test**, `tests/docx-word-footnotes-edge-fixture.test.ts`. It uses the same checks as
   `tests/docx-word-footnotes-fixture.test.ts`: every line Word printed is on Word's page counted from its case's
   first page, within 0.5 pt of Word's height, and the document has Word's page count. Endnote lines are labelled
   and checked by page only. Our stacked placement differs from Word's top-down one by design (#184), so their
   heights are not compared.
3. **Cases**, at least one per item:
   - **Item 1:** a last page whose body and footnotes leave too little room for the endnotes. Two endnotes, one long
     enough to continue. Plus a control where they just fit.
   - **Item 2:** a continuation separator paragraph of 24 pt, with the reference line and note lengths set to land in
     each case's height range. The builder finds the ranges with a probe against our layout first. If Word places
     every line, the case pins Word's placement. If a case can't be reached, it is closed (see Why).
   - **Item 3:** a page with a footnote, then a continuous section with a larger bottom margin on the same page,
     with footnotes on both sides of the break.
   - **Item 4:** a long footnote just before a next-page section whose header is taller than its top margin.
   - **Item 5:** a title-page section with a taller first-page header in both forms: a one-page section, and a
     section whose default header is taller than the margin.
   - **Item 6:** no Word case. A zero-width column cannot be made in Word's UI, and Word has no warning to compare
     with. It is fixed against our own rule: the warning goes on the page where the note is finally reported. It is
     covered by a new unit test in a new test file.
4. **Each item's fix in `src/docx/layout.ts`**, matching the capture. Behaviour outside these cases is unchanged:
   - all existing fixture suites pass unchanged (word-footnotes 1,609 lines, page breaks, float wrap, line metrics,
     OMML);
   - the docx suites and the goldens pass unchanged.
5. **The capture is made by me**, by scripting Word 16.115 on this Mac. It follows the rules in the Word capture
   notes:
   - one document per capture, exported to PDF;
   - never close a window by caption or index;
   - check that the user isn't typing, and that Word is in front, before sending keys.

   Lines come out of the PDF with `scripts/word-page-breaks/lines.swift`, as in #188.

## Non-goals

- **The other #188 follow-ups:**
  - the `continuedArea`/`report()` tidy-ups;
  - the dropped-picture test gap;
  - the separator capture's page count;
  - tables in separator notes.

  These stay listed as follow-ups.
- **Word's endnote placement as a whole.** The owner chose "stack" in #184: endnotes go above the footnotes on the
  last page with body. Item 1 only changes what happens when they don't fit there.
- **Endnotes at the end of each section** (`w:endnotePr/w:pos sectEnd`).
- **Editing the existing test files.** They are append-only, and `tests/fixtures/word-footnotes/docs.ts` must stay
  byte-for-byte, since its measurements depend on it.

## Anti-goals

- **Any change in where a line lands in the existing Word fixtures.** They are the reference. A fix that moves one of
  their lines is wrong, even if it matches a new case.
- **Fitting the new cases by special-casing them**, for example by their labels or sizes. Each fix states the rule
  Word follows, in Word's terms.
- **A capture that needs the user at the keyboard,** beyond approving Word's file-access dialog if it appears.

## Constraints

- The existing test files and the existing fixture are append-only and frozen (see above).
- The 0.5 pt tolerance and the inset constants come from #188. They are used unchanged. A case whose lines need a
  different inset (as case T did) gets a measured constant with its derivation in a comment, and the PR lists it as
  a decision.
- Documents without footnotes and endnotes take exactly today's path.
- The PR goes through evidence-pr, with runtime evidence (a case page in the viewer) and a "Not verified" section.

## Approaches

- **A (chosen):** one capture session for all cases, one fixture, one PR. All items are judged against the same
  reference, and Word is scripted once.
- **B:** two PRs split by harm (items 1–2, then 3–6). Smaller reviews, but two capture sessions and two fixtures for
  one area.
- **C:** capture only items 1–2 and reason about the rest. Quickest, but items 3–5 would rest on a guess about Word,
  which is why they were parked.

## Left to the builder

- **How many documents.** Endnotes go at the end of a document, so item 1's cases and their control may need one
  small document each. The rest share one document. The fixture can hold several measured documents, as
  `separator48` does.
- **Exact case sizes** (line counts, note lengths, header heights). Choose them so that each case shows its item, and
  record the reason for each in the case's comment, as `docs.ts` does today.
- **The order of the fixes, and whether a fix for one item also settles another.**
- **Items 2a and 2b may be unreachable.** "Unreachable" means a bounded sweep, committed as a test, finds no reach.
  The sweep runs over the continuation separator height (12–48 pt), the reference line's position on the page, and
  the note length (1–60 lines). If the sweep finds none, the item is closed with that test, and the PR says so. A
  one-off probe is not enough. (My call: a sweep is stronger evidence for a small extra cost.)
