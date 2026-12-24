# HarfBuzz text shaping

Status: stage 1 implemented (Word documents). Stages 2 to 5 are planned below.

## Problem

officeview has no shaper of its own. It measures with `measureText` and draws with `fillText`, so the browser's
text engine shapes every run. Three things follow.

1. **Word's OpenType settings are ignored.** Word kerns a run only when `w:kern` names a size at or below the
   run's, and sets ligatures, number forms, stylistic sets and contextual alternates only when the `w14` run
   properties ask for them. A browser always kerns and always sets standard ligatures. In Carlito at 12 pt,
   `AVATAR office fi Tj` is 4% narrower in a browser than in a Word document with default settings, so lines break
   in different places.
2. **Output depends on the browser and on installed fonts.** A document font that is not installed is replaced,
   and Chrome, Firefox and Safari do not agree on advances even for the same font.
3. **Canvas has no control over OpenType features**, so none of this can be fixed while the canvas shapes.

## Decision

Add an opt-in HarfBuzz shaper (`harfbuzzjs`, WebAssembly). Text the shaper can set is measured by HarfBuzz and
drawn as glyph outlines; everything else stays exactly as it is.

- **Opt-in, default off.** `PaintOptions.shaping` / `<OfficeDoc shaping>`. Without it nothing loads and no pixel
  moves: the goldens and corpus are untouched.
- **Fonts come from the host and from the document.** A browser cannot read installed font files, so the shaper
  works only with fonts it is handed: `shaping.fonts`, plus the document's embedded fonts. `shaping.aliases` maps
  a document family to a supplied one (`Calibri` to `Carlito`).
- **Per-piece fallback to the canvas.** A piece of text goes to the shaper only when its family has a font and
  every character has a glyph in that font or in a `shaping.fallback` family, and no glyph is a colour glyph.
  Otherwise the canvas measures and draws that piece, as today. Measuring and drawing ask the same shaper the
  same question, so they cannot disagree.
- **Glyphs are drawn as outlines.** `fillText` cannot draw by glyph id, and drawing shaped positions through
  `fillText` would hand shaping back to the browser. Outlines make the drawn text exactly the measured text in
  every browser, without the font being installed. The cost is no hinting and no subpixel anti-aliasing.
- **Lazy.** `src/core/shaping/index.ts` is import-safe; `engine.ts` (HarfBuzz, `bidi-js`) is a separate chunk
  fetched by the first document that asks for shaping. `engine.ts` and `harfbuzzjs` are in `EAGER_FORBIDDEN`.

## Engine (`src/core/shaping`)

`shape(text, style, direction)`:

1. **Direction.** `bidi-js` resolves embedding levels (UAX #9) when the base direction is right-to-left or the
   text holds right-to-left characters or direction controls.
2. **Script and font.** Each grapheme cluster takes the run's font if it has all the cluster's characters, else
   the first fallback family that does. Consecutive clusters of one level, one font and one script form a run;
   common characters (digits, punctuation, spaces) continue the script before them.
3. **Shape.** Each run is shaped by HarfBuzz with the whole text as context (joining across run boundaries), with
   `style.features` on every script and `style.simpleFeatures` on Latin, Greek and Cyrillic only: Word's kerning
   and ligature properties do not govern Arabic or Indic text, whose required forms must stay on.
4. **Place.** Runs are put in visual order (rule L2) and glyph positions accumulate left to right, in em units.

Results are cached per shaper without the size (advances scale linearly), 20,000 pieces. Glyph outlines are
cached per font, 8,192 glyphs. A family that lacks the requested bold or italic uses its nearest font, slanted or
stroked when drawn, as a browser does.

Limits: 128 fonts per shaper, 64 MiB per font file. Anything that does not start with an SFNT tag is refused
before HarfBuzz reads it. Refusals and a failed engine load are reported in `PaintableArray.shapingDiagnostics`;
painting continues on the canvas.

## Word documents (stage 1)

- `readRunProperties` reads `w:kern`, `w14:ligatures`, `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets` and
  `w14:cntxtAlts` into flat run properties, so they cascade through styles and document defaults like the rest.
- `runFeatures(run, size)` turns them into a feature list with Word's defaults: kerning, all four ligature kinds
  and contextual alternates off unless asked for.
- `withShaper(measure, shaper)` wraps the canvas `MeasureFn`: widths, ink metrics and the font box (hhea ascender,
  descender and line gap) come from the shaper where it has a font. `lineMetrics` still prefers its table for
  document-named fonts.
- `renderPages` draws list markers, flow text and direction-rotated text through the shaper when it set them.
- Covered: body text, tables, footnotes and endnotes, headers and footers. Not covered: text boxes and shapes
  (they use the drawing text layout, stage 3).

## What stage 1 does not do

- **Line-level bidi.** Done in stage 2, below.
- **PowerPoint, Excel, charts, text boxes.** They still measure and draw with the canvas.
- **Caret positions inside a shaped piece.** Search and selection place carets in proportion to the piece's
  width, as they do for canvas text.
- **Character spacing, colour fonts, variable-font axes.** Colour glyphs fall back to the canvas.

## Later stages

2. Line-level bidi for Word (done): see "Stage 2" below.
3. Drawing text (`src/drawing/text-layout.ts`): PowerPoint slides, and shapes and text boxes in Word and Excel.
   Replaces `needsContextualShaping` tracking workaround with real per-cluster tracking.
4. Excel cells and the interactive sheet viewer (tile painter, auto-fit).
5. Charts, and exact carets from cluster advances for search and selection.

## Verification

- `tests/shaping-engine.test.ts`: advances against Carlito's tables, feature control, fallback fonts, visual
  order for mixed-direction text, font metrics, outline painting inside the measured box, refusal of non-fonts.
- `tests/docx-shaping.test.ts`: run properties, Word's kerning rule changing a laid-out width, canvas fallback,
  no `fillText` when every piece is shaped, embedded fonts through `getPaintables`, diagnostics.
- Default path: full suite unchanged without `shaping`.

## Stage 2: line-level bidi for Word

UAX #9 resolves levels over a paragraph, breaks lines, then orders each line. The layout follows that order:

1. **Paragraph levels.** `layoutParagraph` asks `measure.levels(text, rtl)` (added by `withShaper`, so present
   only when shaping is on) for the levels of the paragraph's source text. It is undefined when the paragraph is
   left to right and holds no right-to-left character, and then nothing below runs.
2. **Words carry their levels.** A word whose levels are not all zero is measured with
   `RunStyle.levels` (a view into the paragraph's levels), and the engine takes them in place of running the
   bidi algorithm on the word alone. The segment keeps that style, so drawing shapes the word exactly as it
   was measured. This closes the measure/draw difference left open in stage 1.
3. **One level per piece.** Wrapping is still by word, but a word whose characters have more than one level is
   placed as one piece per level stretch (Hebrew letters then Latin ones are two pieces; a bracket at the
   paragraph's level is its own), so ordering works across word boundaries.
4. **Line order.** When a line is finished, each piece takes the level of its source characters; trailing
   white space, and a tab with the white space before it, take the paragraph's level (rule L1); the pieces are
   placed in visual order (rule L2, `visualOrder` in `src/core/shaping/bidi-order.ts`, shared with the engine).
   A left-to-right paragraph keeps each piece's advance, so tabs and justification survive; a right-to-left
   paragraph is packed against its right edge without the justified stretch, as it is without a shaper.

A left-to-right line that holds an inline picture keeps its pens (the picture's place is among them), so only
the pieces inside each word are ordered; a right-to-left one is packed from its text alone and is ordered in
full. Not ordered, and unchanged from stage 1: a display equation's
line, and text in a table cell with a non-default text direction. Without `shaping` nothing changes: a
right-to-left paragraph's pieces are reversed and a mixed one reports `bidi-mixed-run-order`.
