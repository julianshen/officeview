# Footnote room in the body layout (approach B)

Owner's pick, 2026-12-16: make the body leave room for footnotes while pages are cut, measured against Word, by
deciding it during the page cut (approach 1 below). This is the fidelity follow-up named in PR #182 and PR #184.

## Why

Today the body is cut into pages first and footnotes are added afterwards. A full page has no room for its footnote,
so the note is pushed onto the next page (PR #182), and page breaks differ from Word's in every document with
footnotes. On the Word capture for this work, ours has the same first and last body line as Word on 3 of 36 pages.

## Word's rules (measured)

Source: `tests/fixtures/word-footnotes` (Word 16.115.3 for Mac, 18 cases, 36 pages). `docs.ts` builds the document,
`measurements.json` holds every line Word printed with its page and top. `scripts/word-footnotes/capture.ts` documents
the capture.

1. **Where the area is.** The footnote area ends at the bottom margin, on a short page too (case L). It is not placed
   under the last body line.
2. **What it takes.** Its height is the footnote lines plus one separator paragraph. In the capture the separator
   takes 13.8 pt (one line of its own paragraph) and each 10 pt footnote line 11.5 pt. Body lines stop above it:
   46 lines fit a page without notes, 45 with a 1-line note, 43 with a 3-line note, 44 with two 1-line notes
   (cases A–D).
3. **A reference stays with its note.** A body line with a reference stays on the page only if at least one line of
   that footnote fits below it. One line is enough (case N). Otherwise the line moves to the next page, with the note
   (cases H, O).
4. **A note takes the rest of the page.** After the reference line is placed, its footnote takes as many lines as fit
   in the room left. Body lines after it get what remains; when the note does not fit whole, they go to the next page
   (cases I, J, P).
5. **Continuation.** The rest of a split note goes at the top of the next page's footnote area, under a
   continuation separator of the same height, before that page's own notes (case R). It takes its room before any
   body line of that page. A page can hold footnote text only (case Q, page 33).
6. **Line by line.** The rules apply to each line of a paragraph, not to whole paragraphs (case K, widow control
   off).

## Goals

1. Body page breaks in documents with footnotes follow rules 1–6.
2. The fixture test passes: every line Word printed (body and footnote) is on the same page in ours, and at the same
   height within 0.5 pt, as the existing Word fixture tests require.
3. Documents without footnotes lay out exactly as today.

## Non-goals

- **Widow and orphan control** together with footnotes. The capture turns widow control off. Whatever the body does
  today for widows stays.
- **References inside body tables.** Today a table cell's reference is not collected at all (only `page.lines` are
  scanned). That stays; it is a separate gap.
- **Endnotes.** Their placement stays as PR #184 left it (above the footnotes on the last page).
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
   account, by rules 3–5. The flow keeps the footnote lines it has assigned to each page and the lines still to
   continue. Trade-off: the footnote logic moves into the flow, so the flow and the footnote placement share one
   decision; more plumbing than approach 2.
2. **Reserve and re-run.** Lay out as today, measure each page's footnotes, shrink those pages, repeat until stable.
   Less plumbing, but it cannot express rule 3 (the line moves with its note), and moving a line changes two pages,
   so it may not settle. Rejected by the owner for approach 1.
3. **Keep approach A only.** No change to page breaks. Rejected: it is what we have, and it matches Word on 3 pages
   of 36.

## Design

1. **Room on a page.** A page's footnote room starts empty. It grows by the separator's height when the first
   footnote line is assigned to the page, and by each assigned line's height. A body line fits when its bottom is at
   or above `contentBottom − room`.
2. **Carried lines first.** A new page first takes the lines still to continue, as many as fit under the page's
   content top, before any body line (rule 5). If they fill the page, the page has no body lines and the flow moves
   on to the next page.
3. **A line with references.** Before placing a body line that holds footnote references, the flow lays out each of
   those notes in the page's column (as `layoutNoteBlocks` does today) and asks: does the line fit together with the
   first unit of each of its notes? A unit is a line, or a whole table, as in PR #182. If not, and the page already
   has content, the page is committed and the line is tried on the next page (rule 3).
4. **After placing it.** Each of the line's notes takes as many units as fit in the room left; the rest joins the
   lines to continue (rule 4).
5. **Separator.** Its height is the line height of the document's separator footnote paragraph (`w:type="separator"`,
   or `continuationSeparator` for a continuation), laid out with the note defaults; without one, one line of the
   document default. The rule is drawn inside that band, where it is drawn today relative to the first note line.
6. **Placement.** The area is bottom-anchored: it ends at the page's content bottom (the bottom margin, or above a
   footer that needs more room, as the flow already computes). This replaces today's `footer.yPx − 20` /
   `heightPx − 96` bound and the 12 px gap under the body.
7. **What stays from PR #182 and #184.** Carrying across pages, wrapping again in a different column, tables as whole
   units, the last-page partial table, units too tall for any page, the stall limit, the full-width continuation
   separator, the overflow diagnostic, endnotes above footnotes. They now work on the flow's assignment instead of a
   pass after the fact. The "own first unit may overhang" rule goes: rule 3 replaces it.
8. **Notes that can never fit** (a unit taller than any page's room) are dropped and reported, as today, and take no
   room.
9. **The repeat-until-stable loop** is unchanged. Footnote room is decided inside one pass, from that pass's own
   lines, so it adds no new state between passes.

## What changes for existing tests

- **`tests/docx-footnote-continuation.test.ts`** (PR #182/#184): many cases build "a full page with a footnote
  squeezed in". Their page breaks and footnote positions will change, and some scenarios (a note moved whole to the
  next page while its reference stays) no longer exist. Each changed or retired expectation goes to the owner for
  approval, listed with old and new values.
- **Other suites** with footnote documents (`docx-word-compatibility`, corpus goldens): footnote positions move to the
  bottom margin. Same approval rule.
- **Suites without footnotes:** must not change.

## Acceptance

- New fixture test `tests/docx-word-footnotes-fixture.test.ts`: page count equals Word's 36; every measured line is
  on Word's page and within 0.5 pt of Word's top.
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

- Word's behaviour with widow control on, with references in tables, in multi-column sections, and with a footer
  taller than the bottom margin. None is captured.
- Whether Word's separator height follows the separator paragraph's own font in every document; the capture has one
  separator, at the default size.
