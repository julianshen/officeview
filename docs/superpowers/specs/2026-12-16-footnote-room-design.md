# Footnote room in the body layout (approach B)

Owner's pick, 2026-12-16: make the body leave room for footnotes while pages are cut, measured against Word, by
deciding it during the page cut (approach 1 below). This is the fidelity follow-up named in PR #182 and PR #184.

## Why

Today the body is cut into pages first and footnotes are added afterwards. A full page has no room for its footnote,
so the note is pushed onto the next page (PR #182), and page breaks differ from Word's in every document with
footnotes. On the Word capture for this work, ours has the same first and last body line as Word on 3 of 52 pages
(and 46 pages where Word has 52).

## Word's rules (measured)

Source: `tests/fixtures/word-footnotes` (Word 16.115.3 for Mac, 25 cases, 52 pages). `docs.ts` builds the document,
`measurements.json` holds every line Word printed with its page and top. `scripts/word-footnotes/capture.ts` documents
the capture. A second capture of the same document with 24 pt separator paragraphs is kept as `separator48` (its
first eight pages).

1. **Where the area is.** The footnote area ends at the bottom margin, on a short page too (case L). It is not placed
   under the last body line.
2. **What it takes.** Its height is the footnote lines plus the separator paragraph's line. Body lines stop above it:
   46 lines fit a page without notes, 45 with a 1-line note, 43 with a 3-line note, 44 with two 1-line notes
   (cases A–D). The separator is not printed, so its height is bounded, not read: (13.2, 15.5] pt with a 12 pt
   separator paragraph (one 13.8 pt line), and (27, 29.3] pt with a 24 pt one (one 27.6 pt line; `separator48`:
   44, 42 and 43 lines). The continuation separator's bounds agree with the same rule (case S: 36 body lines above
   11 continued lines; 34 above 13 in `separator48`).
3. **A reference stays with its note.** A body line with a reference stays on the page only if at least one line of
   that footnote fits below it. One line is enough (case N). Otherwise the line moves to the next page, with the note
   (cases H, O).
4. **A split closes the page.** After the reference line is placed, its footnote takes as many lines as fit. If the
   note is split, no more body goes on that page, even when a body line would still fit (case T: 17.8 pt left under
   the split note, and the next 13.8 pt body line is on the next page). If the note fits whole, the body carries on.
5. **Several references on one line.** The line stays only if every note before the last fits whole and the last
   gets at least one line. Two 3-line notes with room for two lines move the line to the next page (case V); so do
   two 1-line notes with room for one (case U). This is rule 3 and rule 4 applied to the notes in order.
6. **Continuation.** The rest of a split note goes at the top of the next page's footnote area, under a
   continuation separator, before that page's own notes (case R). It takes its room before any body line of that
   page (case S). A page can hold footnote text only (cases Q and Z: a page of 55 footnote lines and no body), and
   the body carries on after it.
7. **Line by line.** The rules apply to each line of a paragraph, not to whole paragraphs (case K, widow control
   off).
8. **Table rows.** A one-cell table row with a reference behaves as a body line does (cases X, Y: 46 rows-and-lines
   without a note, 45 with a 1-line note). No case moves a row.

## Goals

1. Body page breaks in documents with footnotes follow rules 1–8.
2. The fixture test passes: every line Word printed (body and footnote) is on the same page in ours, and at the same
   height within 0.5 pt, as the existing Word fixture tests require. Word's text selection starts 0.35 pt below the
   line top, and 0.10 pt above it on a line that holds a superscript mark (a reference, or a note's own number); the
   test uses the inset that applies to each line.
3. Documents without footnotes lay out exactly as today.

## Non-goals

- **Widow and orphan control.** The body has none today, and the capture turns it off. None is added.
- **Splitting a table row for its note.** No capture shows Word moving or splitting such a row. Built (owner told,
  2026-12-17): a row with references moves to the next page with its note when the note gets no room, as a line does
  (rule 8). A row inside a vertical merge is not moved, so the merged cell stays whole; its note follows rules 4–6.
- **Endnotes.** Their placement stays as PR #184 left it (above the footnotes), on the last page that holds body
  text. Built (owner told, 2026-12-17; not captured): on that page, a footnote split there gives up its last lines,
  keeping its first, so the endnotes fit; those lines continue on the next page.
- **Multi-column sections, and footnote placement "below text".** Not captured, not changed.
- **The footnote text's own formatting** (style inheritance from a FootnoteText style): unchanged.

## Anti-goals

- Any change to a document without footnotes. The existing Word fixtures and goldens for those stay as they are.
- A layout that does not settle. The page pass already repeats until stable; footnote room must not make it
  oscillate.
- Losing footnote text silently. Whatever cannot be placed is still reported as `footnote-overflow`.

## Approaches

1. **Decide during the page cut (chosen).** The body flow already checks each line against the page's content bottom
   before placing it (`layoutDocxPass`, the roll-to-next-page check). That check takes the page's footnote room into
   account, by rules 3–6. The flow keeps the footnote lines it has assigned to each page and the lines still to
   continue. Trade-off: the footnote logic moves into the flow, so the flow and the footnote placement share one
   decision; more plumbing than approach 2.
2. **Reserve and re-run.** Lay out as today, measure each page's footnotes, shrink those pages, repeat until stable.
   Less plumbing, but it cannot express rule 3 (the line moves with its note), and moving a line changes two pages,
   so it may not settle. Rejected by the owner for approach 1.
3. **Keep approach A only.** No change to page breaks. Rejected: it is what we have, and it matches Word on 3 pages
   of 36.

## Design

1. **Room on a page.** A page's footnote room starts empty. It grows by the separator's height when the first
   footnote unit is assigned to the page, and by each assigned unit's height. A body line (or table row) fits when
   its bottom is at or above `contentBottom − room`. A unit is a footnote line, or a whole footnote table, as in
   PR #182.
2. **Carried units first.** A new page first takes the units still to continue, as many as fit between the page's
   content top and bottom, before any body line (rule 6). If units remain after that, the page is closed to body: it
   holds footnote text only and the flow moves on.
3. **A line with references.** Before placing a body line that holds footnote references, the flow lays out those
   notes in the page's column (as `layoutNoteBlocks` does today) and tries them in order by rules 3–5: each note
   before the last must fit whole, the last must get at least its first unit. If that fails and the page already has
   content (body or footnote), the page is committed and the line is tried on the next page. On a page with no
   content the line is placed anyway and its notes take what fits, so a line is never left without a page.
4. **After placing it.** The notes take their units. If the last one is split, the rest joins the units to continue
   and the page is closed to body (rule 4).
5. **Rows beside a float, and table rows.** The pieces of one row beside a float roll together today; the check in 3
   covers the references of all of them. A body table row is checked the same way with the references in its cells.
6. **Separator.** Its height is the line height of the document's separator footnote paragraph (`w:type="separator"`;
   `continuationSeparator` when the area starts with continued units), laid out with that paragraph's own
   formatting and the document defaults. Without such a note: one line at the document default. The rule is drawn
   in the middle of that band.
7. **Placement.** The area is bottom-anchored: it ends at the page's content bottom, as the flow computes it (the
   bottom margin, or higher when the footer needs more room). This replaces today's `footer.yPx − 20` /
   `heightPx − 96` bound and the 12 px gap under the body. The endnote placement from PR #184 uses the same bottom,
   and ends above the footnote separator band.
8. **Pages with footnote text only.** Such a page is a page: it is committed, numbered and gets its header and
   footer. It does not count as content for `pageBreakBefore` or for dropping the spacing before a paragraph: a
   paragraph that starts a page starts the next page with body room the same way.
9. **The end of the document.** Units still to continue when the body ends get further pages of footnote text, as
   rule 6 gives mid-document. No capture ends this way; this is the builder's reading of cases Q and Z. With it,
   nothing is dropped for lack of a later page, and the last-page partial table from PR #182 is no longer needed.
10. **Sections.** The units to continue and the current page's room live across sections. A continuous section that
    shares a page keeps that page's room; the content bottom and the column are those of the section the page
    belongs to in the flow at that moment. Units carried into a different column are wrapped again there, as in
    PR #182.
11. **Units that can never fit.** A unit taller than the footnote room of every page from here on is dropped and
    reported (`footnote-overflow`), and takes no room. The flow knows the page sizes and margins of this and every
    later section from the document, so it does not need the finished pages for this. A footnote table taller than
    that shows the rows that fit one page and is reported, as today.
12. **What stays from PR #182 and #184.** Wrapping again in a different column, tables as whole units, the
    full-width continuation separator, the overflow diagnostic, endnotes above footnotes. What goes: the "own first
    unit may overhang" rule and the stall limit (rules 3 and 6 replace them), and the last-page special cases
    (item 9).
13. **The repeat-until-stable loop** is unchanged in kind. Footnote room is decided inside one pass from that pass's
    own lines. Footnote-only pages take a page number and a reservation key like any page, so the page count the
    loop settles on includes them.

## What changes for existing tests

- **`tests/docx-footnote-continuation.test.ts`** (PR #182/#184): many cases build "a full page with a footnote
  squeezed in". Their page breaks and footnote positions will change, and some scenarios (a note moved whole to the
  next page while its reference stays) no longer exist. Each changed or retired expectation goes to the owner for
  approval, listed with old and new values.
- **Other suites** with footnote documents (`docx-word-compatibility`, corpus goldens): footnote positions move to the
  bottom margin. Same approval rule.
- **Suites without footnotes:** must not change.

## Acceptance

- New fixture test `tests/docx-word-footnotes-fixture.test.ts`: page count equals Word's 52; every measured line is
  on Word's page and within 0.5 pt of Word's top (goal 2). The `separator48` capture's lines are checked the same
  way for its first eight pages.
- A document without footnotes lays out byte-for-byte as on main (existing suites).
- Full suite: root `npx vitest run` and `cd server && bun test`; `npx tsc --noEmit`; the stop gate.
- Runtime evidence in the viewer for the fixture document: a page with a note, a split note and its continuation,
  0 console errors.

## Left to the builder

- How the flow and the footnote placement share code (one helper used by the flow, with `attachFootnotesToPages`
  reduced to what the flow has not already decided, or removed).
- The data the flow keeps per page for its assigned footnote lines.
- Whether the work lands as one PR or as stages (for example: placement and separator height first, then the
  reservation rules). Each stage must leave the suite green.

## Not known

- Word's behaviour with widow control on, in multi-column sections, and with a footer taller than the bottom margin.
  None is captured.
- What Word does when the document ends with footnote text still to continue (design item 9 is a reading of two
  mid-document cases).
- Whether Word moves or splits a table row whose note does not fit.
- Whether a page whose continued units do not all fit could still take a body line under them. In cases Q and Z
  such a page is full; design item 2 closes it to body.
