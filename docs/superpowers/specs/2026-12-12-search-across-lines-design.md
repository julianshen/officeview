# Search across line and page breaks

Owner's pick, 2026-12-12: "Search across line breaks" first, from the list of next features. Approach and the
page-break behaviour were the builder's calls, which the owner accepted ("your pick", "yes").

## Why
Find (Ctrl/Cmd+F) misses a phrase whenever the document wraps it onto the next line. In a Word document that is
most multi-word searches: any phrase has a fair chance of straddling a wrap, and beside a floating picture a row is
cut into pieces, so even short phrases split. The user sees "0 results" for text that is plainly on the page.
Word, and every viewer people compare us with, finds it.

## How search works today
- `buildTextIndex` (`src/core/search.ts`) paints each page into a recording context and keeps every drawn text
  piece with its position.
- A painter can record a piece through `ctx[RECORD_TEXT](text, x, y, width, logical)` instead of `fillText`. The
  `logical` range names the piece's paragraph text (`LogicalTextSource`, one object per paragraph) and its
  offsets in it.
- `findMatches` searches each **source's full text** and highlights every piece the match covers, on any line. That
  is how PowerPoint text, drawing text boxes and Word's vertical table cells already find phrases across wraps.
  Pieces without a source are searched one line at a time.
- Word body text is painted with plain `fillText` (`paintLines` in `src/docx/layout.ts`), so it is searched line
  by line. Body paragraphs, table cells, headers, footers and footnotes all go through `layoutParagraph` and
  `paintLines`. ODT and RTF are converted to the Word model and laid out the same way.
- `findMatches` groups sources **per page**: a paragraph that continues on the next page is two halves that never
  meet, in every format.

## Goals
1. In Word, ODT and RTF documents, a phrase that wraps onto the next line is found, and every piece of it is
   highlighted: plain wraps, the pieces of a row beside a floating picture, columns, justified and right-to-left
   text, table cells, headers, footers and footnotes.
2. A phrase that crosses a page boundary is found as **one** match: the paragraph continues on the next page,
   either because its lines ran over or after a manual page break inside it. Its highlight shows on both pages; the
   match counts once; stepping to it scrolls to its first piece. This also applies to any other format whose
   sources span pages.
3. Selection and copy across wrapped lines in Word give the paragraph's text: words joined by the space the wrap
   swallowed, not by a newline. This falls out of goal 1 (the copy path already does this for sources).

## Non-goals
- Excel cells with wrapped text (separate, smaller follow-on; `src/xlsx/render.ts`).
- Search in streamed (server) documents: the server has its own search (`src/stream/remote/`).
- Matching across paragraphs, across a manual line break (`w:br`) or a tab: Word's Find does not match a space
  there either.
- Finding list numbers/bullets as part of the paragraph's text (they stay searchable on their own, as today).
- Phrases that run into or out of an inline picture: it stays a boundary.

## Anti-goals (a failure even if search "works")
- Any change to what is painted or where: layout and pixels must be identical. Every Word fixture (page breaks,
  line metrics, float wrap) and every golden stays as it is.
- Matches that used to be found and are no longer found, or highlights that move.
- A noticeably slower first search on a large document (the large-open work bought every second it has).
- A change in the streamed (server) output: the stream recorder hides `RECORD_TEXT`, so painters fall back to
  `fillText` there; that must stay true.

## Approaches
1. **Chosen: give Word's line breaker paragraph offsets.** `layoutParagraph` records, for each painted piece,
   where it sits in its paragraph's text; `paintLines` records pieces through `RECORD_TEXT` with that range. Reuses
   the search, highlight, selection and copy code PowerPoint already uses. Plus one change in `findMatches` so a
   source's pieces are grouped across pages.
2. Rejected: join lines after the fact in the index, guessing from position which lines are one paragraph and
   whether a wrap swallowed a space. Guesswork on columns, row pieces and hyphens, and no help for copy.
3. Rejected: move Word body text onto the shared text engine that already tracks offsets. It would change Word's
   line layout and put the measured Word fixtures at risk; far too large.

## Design

### The paragraph's source text
One `LogicalTextSource` per Word paragraph, created where the paragraph is laid out, so every line and every page
of it shares the same object. Its `text` is the paragraph's searchable text in reading (logical) order, built from
the same tokens the line breaker uses (`tokenize`):
- text tokens: their characters, **without soft hyphens (U+00AD)**, so "hyphenation" matches a word Word may
  break as "hyphen-ation";
- a tab: `\t`; a manual line break: `\n` (so a space in the query never matches across them);
- field results (hyperlink text, REF, TOC entries, and the page numbers `substituteFields` writes into headers and
  footers): their text as laid out. They are ordinary text today and must stay findable, including in phrases
  that run into them;
- an inline equation: its drawn text (`wordDrawnEquationText`), at its place in the paragraph, and the equation's
  text is recorded **once**, with that range, instead of source-less. So searching for equation text finds it
  once (as today), a phrase may run into it, and copy keeps the equation text inline with the words around it,
  as today. The drawing itself (`PAINT_MATH`, paths) is unchanged;
- an inline picture or other object token: U+FFFC, one character, so nothing matches across it. Copy must not put
  U+FFFC on the clipboard: `textForRange` drops it (today a picture copies as nothing);
- a manual page break inside a paragraph: nothing. The parts that `splitAtPageBreaks` creates are **one** source,
  so a phrase across the break is found (goal 2). Each part's offsets continue from the previous part's end.

### Pieces and offsets
- Each text token carries its start offset in the source. When the line breaker splits a token into words and
  places them (including a word split by a soft hyphen or a word too wide for any gap), each `Segment` gets
  `logical: { source, start, end, run, line }`, where `line` is the visual line counter within the paragraph.
- Spaces painted as their own segments get their own ranges. A space the wrap swallows is not painted; its offset
  is simply skipped, so a match across the wrap covers the pieces on both sides and nothing in between.
- The hyphen painted at a soft-hyphen break is not in the source: it is recorded with an empty range at the break
  offset (or source-less), so it is never highlighted as part of a word and never copied.
- Justification stretches spacing only, never text, so offsets are unaffected.
- Right-to-left paragraphs: offsets are logical, whatever order the pieces are painted in.
- Empty lines and empty paragraphs keep their existing `line.logical` handling.
- Superscript and subscript pieces are recorded at their shifted baseline (`baseline + vertDy`), where they are
  painted, so their highlight doesn't move.
- One source per paragraph across all of its `splitAtPageBreaks` parts; headers and footers are laid out per page
  (`layoutRepeated`), so each page's header has its own sources and never merges with another page's.
- Word's vertical table cells keep their existing sources (built from raw run text). Aligning them with this
  scheme is a follow-up.

### Painting
`paintLines` already reads `RECORD_TEXT` for transformed segments. For ordinary segments it records
`record(seg.text, x, baseline, seg.widthPx, seg.logical)` when both `record` and `seg.logical` exist, and calls
`fillText` otherwise. On a real canvas, and in the stream recorder, `RECORD_TEXT` is absent, so what is painted is
byte-for-byte what is painted today. Text decoration, highlight shading and colour stay where they are.

### Across pages (`findMatches`, all formats)
- Collect each source's pieces across **all pages** before searching, instead of per page.
- `SearchMatch` keeps `pageIndex`, `lineIndex`, `start`, `end` and `rects` for its **first** piece's page, so every
  current consumer keeps working.
- New optional field: `pages?: Array<{ pageIndex: number; rects: HighlightRect[] }>`, present only when a match
  has pieces on more than one page; it lists every page including the first.
- `OfficeDoc` draws a match's highlight on every page in `pages` (and the active-match outline on each of them).
  `PagedChrome` keeps scrolling to the first piece. The match count is unchanged: one per match.
- Order of matches: by page, then top to bottom and left to right by the first piece's first rectangle, in every
  format. Today a page's source matches come first in paint order (for Word: body, footnotes, then header), then
  line matches; this sort gives reading order. It may change the stepping order on some PowerPoint slides; match
  positions and the count do not change.

## Tests (each must fail first)
- Word paragraph that wraps: "end-of-line-word start-of-next-line-word" is found once, with highlight rectangles
  on both lines.
- Row pieces beside a centred float (fixture-style document): a phrase split across the two pieces is found.
- A paragraph whose lines run onto the next page: a phrase across the page boundary is one match with `pages` for
  both pages; stepping lands on the first page.
- A paragraph with a manual page break in it: a phrase across the break is found.
- Soft hyphen: a word with U+00AD broken at the line end is found by its whole spelling; the painted hyphen is
  not in a copy.
- Tab and manual line break: "a b" does not match across either.
- Table cell, header and footnote: a wrapped phrase is found.
- RTL paragraph: a wrapped phrase in logical order is found.
- Copy of a selection across a wrap gives words joined by a space.
- Copy of a selection across an inline equation gives the equation text inline (as today); across an inline
  picture gives no U+FFFC; searching for equation text finds it once.
- A phrase running into hyperlink text is found (it is found today when on one line).
- Superscript highlight rectangle is where the superscript is painted.
- Match order on a Word page with a header, body and footnote is top to bottom.
- Pixels unchanged: paint a representative document with and without a recording context and compare the
  painted operations (or reuse an existing paint-golden test); and all Word fixture tests pass unchanged.
- ODT or RTF: one wrapped-phrase test, to show the conversion path is covered.
- `findMatches` unit test for a source spanning two pages (format-independent).

## Performance
Measure `buildTextIndex` plus one `findMatches` on the largest Word document in the corpus, before and after, and
report both numbers in the PR. Anything beyond run-to-run noise is a finding for the owner, not something to tune
away by changing limits.

## Left to the builder
- How offsets ride on tokens (a field on `Token` is the obvious place) and how `line` is counted.
- Whether the soft-hyphen mark is source-less or an empty range, as long as it is never highlighted or copied.
- The exact overlay change in `OfficeDoc` for `pages`.

## Calls made by the designer (owner can override)
- Page-spanning matches count once and scroll to their first piece (Word behaves this way).
- Manual line breaks and tabs are boundaries; soft hyphens are invisible to search.
- Field results and equation text are part of the paragraph's text; only inline pictures are boundaries.
- Matches step in reading order on each page, in every format.
- Excel wrapped cells and streamed documents are out of this round.
