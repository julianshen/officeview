# Endnote page and footnote follow-ups (short design)

Owner's pick, 2026-12-17/18: the follow-ups from PR #188 (approach B). Items that lose no text and need a Word capture
(continuous-section move, tall continuation separator, zero-width warning page, title-page estimate) stay parked.

## Why

On main the endnotes go on the last page that has text lines (`page.lines.length > 0`). A last page that holds only a
picture or a table is skipped, so the endnotes land a page early. Their top is 12 px under the page's lowest text line,
so a picture or table below that line on the chosen page can sit under them. The speed of footnote layout on large
documents was never measured (PR #188, "Not verified").

## Goals

1. The endnotes go on the last page with body content: a text line, a table or a picture (the flow's `pageHasBody`
   test).
2. They start 12 px under the lowest body content on that page: text lines, tables, and pictures that take space in the
   flow. A picture text runs over or under (wrap `none`: behind or in front of the text) does not count, nor one that
   starts below the content bottom (in the bottom margin or the footer: a bottom-aligned logo or signature).
3. The PR #188 rule that a split footnote gives up its last lines so the endnotes fit uses the same page test.
4. Layout time is measured on a large generated document with footnotes (a long table with a reference in every row,
   and many pages of text with notes), against the same document without footnotes. The table cost (O(rows²) row
   setup) is fixed only if the numbers show it is slow; either way the numbers go in the PR.
5. Tidy-ups: rename `attachEndnotesToPages` (it attaches to one page), split the dense `noteRows` line, and add the two missing tests: continued
   footnote text arriving on a page that starts with a table; a repeated table header when a row moves with its note.

## Non-goals

- Word's own endnote placement (after the body text). The owner chose "stack" in PR #184: endnotes above the footnotes.
- The parked follow-ups above.
- Renaming test names that still say "on the last page": existing test files are append-only.

## Anti-goals

- Any change to documents without endnotes, or with endnotes on a page whose lowest content is already a text line.
- A timed test in the suite (it would be flaky on CI runners).

## Approaches

One sensible way: reuse the page-content test the flow already has, and measure the lowest content the way the page
holds it. Rejected: Word-like endnote placement (contradicts the owner's #184 choice); a timed assertion (flaky).

## Left to the builder

- Whether goal 2's overlap also happens without footnotes; a test settles it first. If it does, the same fix covers it
  (documents without footnotes put endnotes on the last page today, which is unchanged).
- How the measurement script is shaped (a scratch script, not committed unless useful as a `scripts/` tool).
