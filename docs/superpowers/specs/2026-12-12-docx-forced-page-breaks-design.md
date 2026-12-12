# Word forced page breaks (`w:pageBreakBefore`, `w:br w:type="page"`)

Owner chose 2026-12-12: support both kinds of forced break in one change ("Both").

## Why
Word documents ignore every forced page break today. `w:pageBreakBefore` (on a paragraph or its style, typical of
chapter headings) is not parsed, and a manual page break (Ctrl+Enter, `<w:br w:type="page"/>`) is read as a line
break. Chapters and title pages run on, so documents show fewer pages than Word and page numbers drift.

## Goals / non-goals
- Goal: break pages where Word does, for both kinds, in the body flow, with Word's spacing-before rule.
- Non-goal: `w:keepNext`, `w:keepLines`, widow control, column breaks (`w:type="column"`), `w:lastRenderedPageBreak`.
- Anti-goal: a blank page Word doesn't show (a break at the top of an already empty page).

## Measured in Word 16.115 for Mac
Fixture: `tests/fixtures/word-page-breaks/` (documents in `docs.ts`, Word's lines in `measurements.json`).
1. `pageBreakBefore` starts a new page, except when the current page holds nothing yet. That covers the document's
   first paragraph, the first paragraph after a section break, and a paragraph after a break-only paragraph.
2. `pageBreakBefore` inherited from a paragraph style behaves the same.
3. A manual break ends the line; the rest of the paragraph starts at the top of the next page.
4. A paragraph holding only a manual break doesn't leave an empty line on the new page.
5. Spacing before at the top of a page after a forced break:
   - After a manual break, it's dropped in every compatibility mode.
   - After `pageBreakBefore`, it's dropped when `w:compatSetting compatibilityMode` ≥ 15 (Word 2013+).
   - After `pageBreakBefore`, it's kept when the mode is older or missing.
6. In a table, a row starts a new page when the first paragraph of its first cell has `pageBreakBefore`. That applies
   to row 1 too, which moves the whole table. Any other cell paragraph's `pageBreakBefore` is ignored.
7. A manual break inside a table cell is ignored completely; it doesn't even start a new line.
8. A manual break at the end of a section (before a next-page section break) or as the document's last content adds
   no blank page.

## Approaches
- **A: Flags in the model, decided in the page-flow loop (chosen).** The parser marks `pageBreakBefore` on the
  paragraph and puts a manual break in the run text as a form feed. `layoutDocxPass`, which already commits a page
  for overflow and sections, breaks before the paragraph. It also splits a body paragraph at its manual breaks and
  lays each part out on its own page, so the text after a break wraps around that page's floats. Cells, headers,
  footers and text boxes drop the form feed.
- B: Split paragraphs at manual breaks in the parser. Rejected: it would duplicate paragraph-level state (list
  markers, numbering, spacing after) and change paragraph counts used by search and accessibility.
- C: Treat each break as a section boundary. Rejected: sections reset headers and footers, and page numbering would
  follow section rules.

## Left to the builder
- Headers, footers, footnotes and text boxes treat a manual break like a cell does (ignored). This isn't measured in
  Word.
- A page break as the paragraph's first run behaves like rule 3 with no text before it (rule 4).
