# Footnotes continue onto the next page

Owner's pick, 2026-12-14: fix the footnote lines that get lost, the follow-up named in PR #179. The owner chose
approach A ("Ok").

## Why
A Word footnote that wraps loses the lines that don't fit, and nothing tells the reader. Two faults cause it
(`attachFootnotesToPages`, `src/docx/layout.ts`):
1. **The area's height is guessed.** It is estimated at one line per footnote paragraph. A 3-line footnote gets
   one line's room, and `clampNoteLines` drops the rest, even on a half-empty page.
2. **The body makes no room for footnotes.** Pages are cut first and footnotes added afterwards, so a full page has
   no room left for them.

## Goals
1. **No lost lines.** Footnote text is never lost while a later page exists to carry it.
2. **Real height.** A footnote on a page with room shows in full, laid out at its measured height.
3. **Continuation.** On a full page, the footnote's first lines go at the bottom of the page. The rest continue at
   the top of the next page's footnote area, above that page's own footnotes, as Word does.
4. **Separator line.** A page whose footnote area starts with continued lines draws Word's continuation separator:
   a rule the full width of the text column. Otherwise it draws the usual short 144 px separator.

## Non-goals
- **Body page breaks.** The body making room for footnotes (approach B) is not in this round, so body page breaks
  stay exactly as they are.
- **Endnotes.** They keep today's behaviour: last page only, clamped.
- **Tables inside footnotes.** They keep today's single-chunk truncation.
- **Continuation notice.** Word's optional "continued on next page" text (`w:continuationNotice`) is not added.

## Anti-goals
- Any change to body text layout, or to any page without footnotes. The Word fixture tests and goldens stay as
  they are.
- A footnote that fits today moving by more than its corrected position. Today's start position is
  `max(bottom − estimate, lowest body line + 12)`. That rule stays, with the measured height in place of the
  estimate.
- Images on a continued line painting on the wrong page.

## Approaches
- **A (chosen).** Measure first, then continue. Body is unchanged, so the risk to existing layout is lowest.
- **B.** The body reserves footnote room while pages are cut. This is the closest match to Word, but it moves page
  breaks in every document with footnotes and is much larger. It is left for a later fidelity project.
- **C.** Fix only the estimate. A full page would still lose lines.

## Design
Footnotes are processed page by page in reading order, with a carry-over list of lines.
1. **Lay out.** Each page lays out its footnote blocks: any carried-over lines first, then its own referenced notes
   in reference order. Blocks are laid out at their measured height.
2. **Place.**
   - Total height `H` = the sum of the line heights.
   - Area top = `max(bottom − H, lowest body line + 12)`.
   - Lines whose bottom stays within `bottom` are kept.
   - Every later line is carried to the next page, with its y shifted to that page's area.
3. **No room at all.** If not even the first line fits, the whole footnote is carried. The page keeps its
   reference, and the note appears on the next page.
4. **Last page.** Lines still carried past the last page are dropped, and the page reports `footnote-overflow`,
   as today.
5. **Images.** Images move with their line.
6. **Data shape.** `page.footnotes` keeps its current shape, `{ lines, separator }`. The separator's `widthPx` is
   the column width when the area starts with continued lines.
7. **Search.** Continued lines keep their paragraph's search source, so after #179 a phrase across the
   continuation is found as one match.

## Tests (each must fail first)
- A 3-line footnote on a half-empty page shows all 3 lines.
- On a full page, a long footnote's first lines are on page 1 and the rest are at the top of page 2's footnote
  area. No line is lost, and page 2 has the long separator.
- Page 2's own footnote comes after the continued lines.
- A footnote that doesn't fit at all moves wholly to the next page.
- A continuation off the last page reports `footnote-overflow`.
- Body lines are unchanged for these documents, and all Word fixture tests pass unchanged.
- Find matches a phrase that crosses the continuation.

## Left to the builder
- Where the carry-over lives: inside `attachFootnotesToPages` or in a small helper.
- How lines are shifted. Reuse the existing table-line shifting pattern.
