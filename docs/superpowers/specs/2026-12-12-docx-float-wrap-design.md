# Word text wrapping around floating pictures

Owner's goal, 2026-12-12: "finish text wrapping around floating images in word", reviewed and merged if clean.

## Why
Word documents already wrapped body text beside square and tight floats, but only roughly:
- every picture got a fixed 12 px gap at the sides and none above or below;
- top-and-bottom wrap and the wrap side (left, right, largest) were ignored;
- text used only the wider side of a centred picture;
- when the gap beside a picture was too narrow, the line fell back to the full column and was painted over the
  picture.

## Measured in Word 16.115.1 for Mac
Fixture: `tests/fixtures/word-float-wrap/` (documents in `docs.ts`, Word's lines in `measurements.json`), one case
per page.
1. Square and tight wraps keep `distL`/`distR` clear at the picture's sides and `distT`/`distB` above and below it.
   A line is beside the picture when any part of it overlaps that extended box.
2. `wrapText` sets the sides text may use:
   - `left` keeps text to the picture's left;
   - `right` keeps text to its right;
   - `largest` keeps text on the wider side;
   - `bothSides` (or no attribute) uses both: each row fills the left gap and goes on in the right gap at the same
     height.
3. A gap holds text only when the next word fits in it. With no gap that fits, the line moves down to the picture's
   bottom plus `distB`:
   - an 18 pt gap stays empty;
   - a 36 pt gap takes one word per line;
   - two 60 pt gaps each take two words per row.
4. Top-and-bottom wrap never puts text beside the picture: the line moves below it plus `distB`, and `distT` is kept
   clear above it.

## Approach (chosen)
Keep the existing per-line bands from `freeBandsFor`. Make them honour each float's distances and wrap side, and add
two checks at the start of every line:
- `clearOfTopAndBottom`: move below top-and-bottom floats;
- `nextWrapEdge`: move below a float whose gaps are all too narrow.

A row with several gaps that fit is laid out as several line pieces at the same height, left to right.

Rejected alternative: wrap polygons for tight/through wrap. Word writes a rectangle for pictures inserted the usual
way, and the measured tight case matches the square rule.

## Left out (follow-ups)
- Text laid out before the anchor paragraph doesn't wrap around a float positioned above it on the same page. This
  single-pass limit is pinned by an existing test.
- Wrap polygons of tight/through wrap, and `wrapThrough` (treated like no wrap, as before).
- Tables beside floats, floats in headers/footers pushing body text, floats inside table cells.
- A paragraph's left indent on a row's second piece (the piece starts at its gap's edge), and paragraph indents
  next to a float in general: unmeasured.
- Windows Word, and older compatibility modes (the fixture declares mode 15).
- Not measured in Word, decided here:
  - a right-to-left paragraph fills a row from its right gap;
  - a line break (`w:br`) beside a centred float goes on in the next gap of the same row;
  - a word wider than every gap waits below the float (Word breaks it by character).
- Lines laid out beside a float keep their narrowed position when they roll onto the next page, where the float
  isn't. This is pre-existing.
