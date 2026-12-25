# HarfBuzz text shaping

Status: stages 1 to 3 implemented (Word documents, line-level bidi, drawing text). Stages 4 and 5 are planned below.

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
  width, as they do for canvas text. (Stage 5 places them by cluster, below.)
- **Character spacing, colour fonts, variable-font axes.** Colour glyphs fall back to the canvas.

## Later stages

2. Line-level bidi for Word (done): see "Stage 2" below.
3. Drawing text (done): see "Stage 3" below.
4. Excel cells (done): the static path is "Stage 4" below, the interactive sheet viewer "Stage 4: interactive
   sheet viewer".
5. Charts, and exact carets from cluster advances for search and selection (both done, below).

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

## Stage 3: drawing text

Drawing text (`src/drawing/text-layout.ts`, `text-paint.ts`) sets PowerPoint slides and the shapes and text boxes of
Word and Excel. With `shaping` it is measured and drawn by the shaper, piece by piece, with the same per-piece
fallback to the canvas as Word text.

- **The shaper travels with the font resolver.** Drawing text is measured in several places (layout, autofit, the
  callers that lay a body out before painting it) and painted in another, and every one of them is handed the
  document's font resolver. `withAttachedShaper(resolve, shaper)` returns a resolver that carries the shaper;
  `createTextBodyMeasurer` and `paintTextBody` look it up (`attachedShaper`). So text is drawn by whatever measured
  it without a shaper parameter on every path, and a path whose resolver carries none (the slideshow
  player) stays on the canvas on both sides.
- **Where it is attached.** `getPaintables`: PowerPoint (one resolver for all slides), Excel (the sheet's drawing
  resolver; cells use their own), Word (the page assets' resolver, which `docx/drawing.ts` carries onto the stack it
  builds for text boxes and shapes).
- **Features.** DrawingML's `kern` attribute is read as `kernFromPt`: pairs are kerned from that size up, and not
  at all when it is absent or 0. Ligatures and contextual alternates are off for Latin, Greek and Cyrillic, as in
  Word. This is assumed from Word's behaviour and the shared text stack; it has not been measured against
  PowerPoint.
- **Character spacing.** `ShapeStyle.letterSpacingPt` adds space after every cluster that advances. The glyphs are
  those of the unspaced shape, so Arabic and Indic text keeps its joined forms and only moves apart. This replaces
  the canvas workaround (`needsContextualShaping`), which drops the spacing for such text where the canvas has no
  native letter spacing; the workaround remains for text the canvas draws.
- **Outline and fills.** `TextShaper.paint(..., 'stroke')` strokes the glyph paths for `textOutline`. Gradient and
  pattern fills, shadows and highlights are canvas state and apply to the filled paths as they did to `fillText`.
- **Bullets** are shaped when the bullet's run style has a font.
- **Word text boxes** carry the Word run's own settings: its `w:kern` threshold as `kernFromPt`, and its ligature,
  number and stylistic settings as `shapingFeatures`, under the document's `enableOpenTypeFeatures` setting.
  Kerning is judged at the size the text is finally set in, since autofit may shrink it.
- **Shaped and canvas text stay separate segments.** The layout joins the pieces of a run into one segment; a piece
  the shaper cannot set (an emoji) would pull the whole segment onto the canvas at a width the wrap check never
  measured. `MeasureText.shapes` tells the layout which is which, and it joins only like with like.
- **Cache budget.** The layout measures ever longer prefixes of a line, so the shape cache is bounded by the glyphs
  it holds (1,000,000) as well as by entries.
- **Warped text is not shaped.** A text warp is drawn from a canvas raster of the run. A body with an effective
  warp is measured by the canvas measurer (`MeasureText.canvas`) and painted by the canvas, both keyed on
  `effectiveTextWarp(body)`.
- **Direction.** Each segment is shaped on its own with a left-to-right base, which orders mixed-direction text
  inside the segment as the canvas did. Drawing text has no paragraph-level right-to-left model yet (`a:pPr rtl`
  is not read), so line-level ordering as in stage 2 is not done here.
- **Tests.** `tests/drawing-shaping.test.ts`: the resolver carrier, advances against Carlito's tables, no
  `fillText` for shaped text, per-piece canvas fallback, `kern`, character spacing measured and drawn, outline
  strokes, bullets, warped bodies on the canvas, and a slide, a Word text box and a sheet shape through
  `getPaintables`.

## Stage 4: Excel cells (static path)

Cell text has two paths in `src/xlsx/render.ts`, and both now take the sheet's shaper.

- **Where the shaper comes from.** `renderSheet` reads it off the sheet's drawing resolver
  (`attachedShaper(prepared.resolveFont)`), which `getPaintables` already attaches for the sheet's shapes. So the
  sheet pages and the print pages (`renderPrintPage` calls `renderSheet`) are shaped, and nothing else is.
- **Plain text** (default alignment, one line) is measured through `textMeasurer(ctx, shaper)` and drawn by
  `paintCellLayout(..., shaper)`. Both are keyed by the cell's canvas font string, so the cached layout record is
  unchanged; `cellShapeStyle` reads the family, size and variant back out of the string `cellFontString` built.
  The measurer carries its shaper (`MeasureCached.shaper`), which is how `layoutCellBody` and conditional
  formatting's `layoutCell` reach it without a new parameter.
- **Laid-out text** (wrapped, aligned, rotated, stacked) is drawing text: its measurer and painter get the cell
  font resolver with the shaper attached, as in stage 3.
- **Features.** Kerning, ligatures and contextual alternates are off for Latin, Greek and Cyrillic on both paths.
  Excel does not kern cell text or set ligatures; this is assumed from its behaviour, not measured.
- **Fit rules.** General number fitting, shrink-to-fit and the `#` fill use the same measurer, so they follow the
  shaper's widths. Excel's own Calibri widths still decide fit for a Calibri cell and for a face nobody has; a face
  the shaper has (`TextShaper.covers`) counts as the cell's own, as one the canvas has does.
- **Search and selection.** A recording context hears only `fillText`, so shaped plain text reports itself through
  `RECORD_TEXT` with its shaped width. Laid-out text records through drawing text as before.
- **Not shaped.** Slicers, and the text-width estimate that decides
  whether a conditional-formatting icon fits beside its cell's text (measured on the canvas before the page paints).
- **Tests.** `tests/xlsx-cell-shaping.test.ts`: the font string round trip, shaper and canvas measurement side by
  side, plain and laid-out cells drawn without `fillText`, canvas fallback, the fit rule in a face only the shaper
  has, and a sheet page through `getPaintables` with its text still recorded.

## Stage 4: interactive sheet viewer

`InteractiveSheetDoc` lays out and paints cell text on the main thread for resident and worker-backed sheets alike
(the worker plans tiles and counts bytes; it measures no text), so one main-thread shaper serves both.

- **One shaper per workbook.** The component loads a `ShaperLease` for (document, `shaping`) and disposes it when
  either changes or the viewer unmounts. A streamed workbook loads none: its tiles are painted by its server.
- **Switching over.** The shaper is published with a serial that is part of the asset key. The sheet lease
  prepared next carries the shaper (`prepareSheetAssets({ shaper })` attaches it to the lease's font resolver) and
  bumps `fontGen`, which already re-keys layout records and tiles. Everything reads the shaper off the committed
  lease, never off the load: the shared measure context (`SharedMeasureContext.setShaper`, which rebuilds its
  hosts), tile frames (`ViewportPaintOptions.shaper`), auto-fit (`createFitMeasure({ shaper })`) and print
  preparation. So a record is always painted by what measured it, and until the lease lands the viewer keeps
  drawing with the canvas.
  A shaper that is replaced (new `shaping`, new document) leaves the asset key at once but is kept, and stays
  charged, until no committed lease carries it, so the records it measured are painted by it to the end. A print
  holds the shaper it was started with the same way, from its preparation until its pages are released.
- **Memory.** The viewer's main-thread ledger (64 MiB desktop, 32 MiB mobile) had no line for a shaper, and the
  engine's default caches (20,000 texts, 1,000,000 glyphs, 8,192 outlines a face) could outgrow it. A viewer
  shaper therefore gets `VIEWER_SHAPER_CACHE` (2,048 texts, 65,536 glyphs, 512 outlines a face) through the new
  `loadShaper(options, embedded, cache)` argument, and is charged once, in full, when it loads:
  `fontBytes + 2048 * 1300 + 65536 * 34 + faces * 512 * 1100` bytes (about 4.9 MB plus 0.56 MB a face plus the
  font files), under the `canvasText` pool. The glyph bound counts each cached key's UTF-16 units as well as the
  glyphs, so long text that no font can set (cached as a miss, with no glyphs) cannot be kept past it. The constants are measured heap deltas, recorded beside them in
  `src/xlsx/view/mainLedger.ts`. Charging the bound up front, instead of metering the cache as it fills, keeps
  the engine free of ledger callbacks and makes admission a single decision.
- **Before loading.** The bytes of the fonts `shaping` names and of the workbook's embedded fonts (unless turned
  off, or their family is taken by a named font or an alias) are known up front: if they and the caches cannot
  fit, nothing is loaded. The check after the load uses what the shaper actually took.
- **Shared ledgers.** Viewers of one worker-backed workbook share a ledger. Each shaper is charged under a
  page-unique owner, and a viewer's unmount sweep of its pools leaves shaper owners to their own cleanup.
- **Refusal.** If the charge does not fit what the budget has left, the lease is disposed, nothing is charged,
  the canvas draws as without `shaping`, and the load notices say "Text shaping needs more memory than this viewer
  has". There is no partial mode. The check runs once, when the shaper loads; later pressure evicts tiles and
  layout records as before, not the shaper.
- **Not charged.** The HarfBuzz module and its WebAssembly heap, shared by every viewer and page on the document.
- **Still on the canvas.** Text measured before any lease exists, and what stage 4 left: slicers and the
  conditional-formatting icon fit estimate. A find highlight inside a plain cell was placed by an even split of the
  cell's text width; stage 5 places it by the shaper's cluster edges.
- **Tests.** `tests/xlsx-viewer-shaping.test.ts` (bounded caches and reported font bytes, the charge, a viewport
  tile, a layout record, the shared measure context, auto-fit, the lease resolver) and
  `tests/xlsx-viewer-shaping-mounted.test.tsx` (one bounded shaper per mount, charged and released; a shaper over
  the budget is disposed and reported).

## Stage 5: charts

A chart measures and draws text in about thirty places (titles, axes, legends, data labels, trendlines, the
chartex kinds), each by setting `ctx.font` and calling `measureText` or `fillText`. Rather than thread a shaper to
each, `paintXlsxChart` paints into a view of its context (`src/charts/shapedText.ts`):

- The shaper reaches the chart on its font resolver (`withAttachedShaper`), as it reaches drawing text. The three
  callers that wrap the resolver into a CSS family function (sheet, slide, Word drawing) carry it on.
- The view remembers the font string the chart assigned and the family each CSS family list was built for.
  `measureText` returns the shaper's width; `fillText` draws the shaped glyphs at the context's `textAlign` and
  `textBaseline` (em-square baselines, as the canvas places them), squeezes to `maxWidth` as the canvas does, and
  tells a recording context what it drew. Text the shaper cannot set goes to the canvas in both calls, so a piece
  is always drawn by what measured it.
- Features are those of cells and of drawing runs with no `kern`: no pair kerning, no ligatures.
- A chart layout is cached per model; the key now names the shaper that measured it, so a layout measured by the
  canvas is not reused for a shaped paint, or the reverse.
- Not covered: the placeholder card of a chart that could not be drawn, and chart metrics other than width (the
  em ascent the layout asks for is still the canvas's).

## Stage 5: exact carets

Search and selection used to place a caret inside a recorded piece in proportion to the piece's width. With a
shaper they use where each cluster was set.

- `TextShaper.carets(shaped)` (optional) returns two numbers for each UTF-16 unit: the x of its leading and of its
  trailing edge, from the text's left edge. A right-to-left unit leads on its right. A cluster of several graphemes
  (a ligature) is split evenly between them; the units of one grapheme share its edges; letter spacing after a
  cluster belongs to it.
- The engine does not keep cluster data in its cache. `carets` shapes the text again, from what the shaped text
  was made of, and keeps nothing: only search indexing and a focused find hit ask, so painting pays nothing and
  the viewer's memory accounting is unchanged.
- `RecordText` takes the edges as a last, optional argument; the recording context keeps them on the span's
  placement (`TextPlacement.edges`) when they cover the text and lie inside its width, and not for a canonical band.
- `rectsForRange` highlights the stretches the range's units cover (`spanRangeStretches`): one for a run of one
  direction, one per run when the range crosses a change of direction. Hit testing picks the unit under the point
  and the nearer of its two edges (`spanOffsetAt`). Without edges both work in proportion, as before.
- Recorded with edges: Word pieces (not justified or soft-hyphenated ones, whose recorded width is not the shaped
  width), drawing text segments (not warped text), plain Excel cells on sheet pages. The interactive viewer's find
  highlight asks its layout host (`CellLayoutHost.carets`) for a plain cell.
- Not covered: laid-out cell text (wrapped, aligned, rotated), which is highlighted by segment as before; chart
  text; justified Word lines.

## Search index and display

`<OfficeDoc>` loads the document twice: once for the pages it shows, once for the search index, which owns its own
paintables. Each load brings up its own shaper, and a failed engine load is not remembered, so the two could end
differently. The index now follows the display:

- the displayed pages report `shaping-unavailable`: the index is built without `shaping`;
- the displayed pages have a shaper and the index's load reports `shaping-unavailable`: the index loads once more;
  if that fails too, it is built unshaped and positions in shaped text are approximate;
- the displayed pages did not load at all: the index asks for `shaping` as before.

A font the shaper refuses is deterministic for a document and options, so both loads refuse the same ones.
