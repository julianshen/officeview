# OMML Stage 4b (PowerPoint and Excel) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** With `officeMath` on, PowerPoint slides and Excel drawings draw equation text boxes natively, with their ordinary text and inline equations, instead of Office's saved picture. A shape keeps the picture whenever any of its equations can't be drawn.

**Architecture:** Parsing still selects the saved picture (the Fallback), exactly as today. Alongside it, parsing keeps the `a14` Choice branch's shapes, parsed with math runs, on the first fallback shape (`mathAlternate`). At paint time, with `officeMath` on and the math font loaded, each such shape is resolved once: if every equation in its Choice lays out, the Choice shapes are painted in place of the fallback; otherwise the fallback is painted and a `math-picture-fallback` diagnostic is reported. The shared DrawingML text layout hosts a math run as one unbreakable inline box, sized by the run's (autofit-scaled) font size, recorded as its linear text, and announced through `PAINT_MATH`.

**Tech Stack:** TypeScript, Bun 1.4.5, vitest, node-canvas goldens, `@officeview/omml` (bundled; stage 4a).

**Spec:** `docs/superpowers/specs/2026-12-02-omml-equations-design.md` (G7, Decided: "PowerPoint and Excel text boxes", Stages 4). Stage 4a plan: `docs/superpowers/plans/2026-12-05-omml-stage4a-word.md`, merged as PR #143 (`2cd93e92`).

## Global Constraints
- **Flag off:** behaviour stays exactly as today, including the saved-picture fallback, its diagnostics, coverage, search text, and every existing test's expectations.
- **Per shape (spec):** "if the package refuses any equation in the shape, the whole shape keeps the saved picture, with a diagnostic."
- **Anti-goals (spec):** no equation disappears without a diagnostic; no wrong equation drawn confidently (refuse and fall back instead); no change to how anything else renders.
- **Lazy loading:** the omml package and the math font load only when `officeMath` is on and the document has an equation alternate. `tests/helpers/eager-graph.ts` `EAGER_FORBIDDEN` already lists omml and `math-font`; the eager graph must not grow.
- **Public types:** nothing reachable from the published declarations names `@officeview/omml` (`tests/omml-public-types.test.ts`).
- **Server (fail closed):** equation text is served only with `PAINT_MATH` evidence for every line of the equation, on the same page (stage 4a rule).
- **Units:** DrawingML font sizes are points; the text layout works in px at 96 dpi, so the equation's `fontSize = pt × 96/72` and `unitsPerPoint = 96/72`, as in 4a.
- Existing test files are append-only. No existing goldens or limits change. Never skip tests. Golden suites are named `tests/golden*.test.ts` (excluded on Linux CI).
- Bun 1.4.5, the repo's lint and `stop-gate.sh --all` rules apply; also run `npx tsc --noEmit` and `bun run typecheck:omml` (stop-gate doesn't cover omml).

## Review Focus
1. **A shape mixing ordinary runs and an equation** (the common PowerPoint case "Area = πr²" typed next to text): the text and the equation share one line on one baseline, in source order, wrapping as a whole. Pinned in Task 4.
2. **Autofit (`a:normAutofit fontScale`)**: the equation shrinks with the text, not stays full size. Pinned in Task 4.
3. **Rotated or flipped shapes and vertical text**: rotation applies to the equation like the text; vertical text (`vert`, `eaVert`, …) and warped text (`prstTxWarp`) are refused for the whole shape, so it keeps its picture. Pinned in Tasks 4 and 5.
4. **A shape whose Choice holds two equations, one refused**: the whole shape keeps its picture, and exactly one diagnostic names the slide or sheet. Pinned in Task 5.
5. **A document opened with the flag on whose math font fails to load**: every equation shape keeps its picture, one diagnostic per unit, nothing throws. Pinned in Task 3.

---

## File Structure
- `tests/fixtures/omml-office/` (new, Task 0): Office-authored slide and drawing XML with equations, their fallback picture, and a provenance note.
- `src/core/math-types.ts` (new): format-neutral math types, moved from `src/docx/math-types.ts`, which re-exports them under the `Docx*` names.
- `src/docx/math-font.ts`: gains `mathContextFor(font, mathPr?)`; `mathContextOf` calls it.
- `src/drawing/text.ts`: `DrawingTextRun.math?: DrawingMathRun`.
- `src/drawing/text-parse.ts`: `parseTextBody` reads `a14:m` into math runs when asked (`{ math: true }`).
- `src/pptx/parse.ts`, `src/pptx/types.ts`, `src/xlsx/drawing.ts`, xlsx drawing types: `mathAlternate` on the first fallback shape.
- `src/drawing/math-alternates.ts` (new): `hasMathAlternates`, `resolveMathAlternate` (the per-shape decision and its memo).
- `src/drawing/text-layout.ts`, `src/drawing/text-paint.ts`: math runs as inline boxes; drawing, recording, `PAINT_MATH`.
- `src/render/paint.ts`, `src/pptx/render.ts`, `src/xlsx/render.ts`, `src/drawing/scene-paint.ts`: load the math context, pass it down, choose the representation, report `mathDiagnostics`.

---

### Task 0: Capture real Office equations (controller, no code)

The spec wants Office's own markup. No repo file has PowerPoint or Excel equations.

**Files:**
- Create: `tests/fixtures/omml-office/slide-equations.xml`, `tests/fixtures/omml-office/drawing-equations.xml`, `tests/fixtures/omml-office/fallback-slide.png`, `tests/fixtures/omml-office/fallback-drawing.png`, `tests/fixtures/omml-office/PROVENANCE.md`

- [ ] **Step 1:** Author one slide and one worksheet with Office on this Mac (desktop PowerPoint and Excel through AppleScript and System Events, as in the Excel captures; if the apps can't insert an equation, stop and ask the owner before using Office for the web, since that creates files in their account). Each has three text boxes: (a) text and an inline equation in one paragraph, `Area = πr²` style; (b) a display equation `x = (−b ± √(b²−4ac))/(2a)` alone; (c) a box with `a:normAutofit` and a long equation that shrinks.
- [ ] **Step 2:** Unzip the saved files. Copy `ppt/slides/slide1.xml` and `xl/drawings/drawing1.xml` verbatim, plus each Fallback picture from `media/`. Write `PROVENANCE.md`: app and version, date, what each box holds, and what PowerPoint wrote for `a:pPr algn` versus `m:jc` in the display box.
- [ ] **Step 3:** Commit: `git commit -F msg -- tests/fixtures/omml-office`

### Task 1: Math runs in the DrawingML text model

**Files:**
- Modify: `src/drawing/text.ts` (after `DrawingTextRun`, line 35), `src/drawing/text-parse.ts:266` (`parseTextBody`) and its paragraph loop (`:371`)
- Test: `tests/drawing-omml-parse.test.ts`

**Interfaces:**
- Consumes: `ommlLinearText(node: XmlNode): string` (`src/docx/math-text.ts:129`).
- Produces:
  - `export interface DrawingMathRun { node: XmlNode; name: 'oMath' | 'oMathPara' }`
  - `DrawingTextRun.math?: DrawingMathRun`: the run's `text` is the equation's linear text.
  - `parseTextBody(txBody, theme?, defaults?, fontDefaults?, inheritedLayers?, options?: { math?: boolean })`: with `math: true`, each `a14:m` child of an `a:p` gives one math run per top-level `m:oMath` or `m:oMathPara`, in source order among the paragraph's `r`/`br`/`fld`. Without the option, output is byte-for-byte unchanged.
  - A math run's style: the first `a:rPr` found under the equation's `m:r` or `m:ctrlPr`, resolved by the same `style()` the paragraph's `a:r` runs use, falling back to the paragraph's `endParaRPr`/defaults like an empty run.

- [ ] **Step 1: Write the failing tests** in `tests/drawing-omml-parse.test.ts`, using a `txBody` built with `xmlOrdered` and the `buildChartDocument` OMML string:
  - `it('reads a14:m as a math run carrying its linear text, only when asked')`: with `{ math: true }`, `runs` has one entry where `run.math.name === 'oMathPara'` and `run.text === ommlLinearText(node)`; without the option, `runs` is the same as on `main` (empty).
  - `it('keeps text and equations in source order')`: `<a:r>Area = </a:r><a14:m>…</a14:m><a:r> cm</a:r>` gives runs `['Area = ', <linear>, ' cm']` with `math` only on the middle one.
  - `it('styles a math run from its own a:rPr')`: `<m:r><a:rPr sz="2400"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><m:t>x</m:t></m:r>` gives `fontSizePt === 24`, `color === '#FF0000'` (match the casing `style()` produces).
  - `it('reads the Office-authored slide equations')`: every `a14:m` in `tests/fixtures/omml-office/slide-equations.xml` becomes a math run whose `parseEquation` result is not refused.
- [ ] **Step 2: Run** `npx vitest run tests/drawing-omml-parse.test.ts`. Expected: FAIL (no `math` field).
- [ ] **Step 3: Implement** the `DrawingMathRun` type and the `options.math` branch in the paragraph loop.
- [ ] **Step 4: Run** the test, plus `npx vitest run tests/drawing-content.test.ts tests/pptx-drawings.test.ts`. Expected: PASS.
- [ ] **Step 5: Commit** by path.

### Task 2: Keep the Choice beside the picture (PowerPoint and Excel parse)

**Files:**
- Modify: `src/pptx/parse.ts` (`selectRepresentation` `:671-711`, `parseShapeTree` `:809-830`), `src/pptx/types.ts:121`, `src/xlsx/drawing.ts` (`selectedAlternative` `:217-251`, `parseObjects` `:640`) and its shape type
- Test: `tests/drawing-omml-alternate.test.ts`

**Interfaces:**
- Consumes: `parseTextBody(..., { math: true })` (Task 1).
- Produces:
  - `export interface MathAlternate<S> { choice: S[]; fallbackCount: number }`
  - `PptxShape.mathAlternate?: MathAlternate<PptxShape>` and the same field on the xlsx drawing shape type: set on the **first** shape parsed from an `mc:AlternateContent` whose Choice holds OMML (the existing `'OMML'` feature) **and** which has a Fallback. `choice` is the Choice branch parsed as ordinary shapes, with math runs in their text bodies. `fallbackCount` is how many consecutive shapes the Fallback produced.
  - Nothing else changes: the selected representation, `shape.source`, `sourceTextBody`, the `fallback-representation` diagnostic, coverage, and the xlsx silent Fallback selection all stay as they are.

- [ ] **Step 1: Write the failing tests:**
  - `it('keeps the parsed Choice on the PowerPoint fallback picture')`: `parsePptx(await buildChartDocument('pptx', [{ …, choice: 'omml', fallback: true }]))`; the slide's first shape is still the picture (`source.representation === 'fallback'`, `feature === 'OMML'`), and `mathAlternate.choice[0]` is a text box whose paragraph has a run with `math`; `fallbackCount === 1`.
  - `it('keeps the parsed Choice on the Excel fallback picture')`: the same through `buildChartDocument('xlsx', …)`.
  - `it('leaves everything else as it was')`: for both formats, the parsed document with `mathAlternate` removed deep-equals what `parsePptx`/`parseXlsx` produced before this task. Compare against a snapshot written at Step 2, from `main`'s code, before implementing.
  - `it('adds nothing without a Fallback')`: `fallback: false` gives no shape and the existing diagnostic, as today.
  - `it('reads the Office-authored files')`: each fixture's alternate gets a `mathAlternate` with one choice shape per authored box.
- [ ] **Step 2: Run** them. Expected: FAIL, except "leaves everything else" and "adds nothing", which pass first and guard the change.
- [ ] **Step 3: Implement.** In PowerPoint, parse the Choice node with the same `parseShapeTree` call used for the Fallback, but with `representation: 'choice'` and text bodies parsed with `{ math: true }`. Thread a `math` flag to `parseTextBody`; don't change other callers. In Excel, parse the Choice the same way `parseObjects` parses a shape.
- [ ] **Step 4: Run** the new tests and `npx vitest run tests/pptx-drawings.test.ts tests/drawing-coverage.test.ts tests/charts-robustness.test.ts tests/drawing-content.test.ts`. Expected: PASS.
- [ ] **Step 5: Commit** by path.

### Task 3: A math context for drawings, loaded lazily

**Files:**
- Create: `src/core/math-types.ts`, `src/drawing/math-alternates.ts` (`hasMathAlternates`)
- Modify: `src/docx/math-types.ts` (re-export), `src/docx/math-font.ts` (`mathContextFor`), `src/render/paint.ts` (`PaintOptions`, the PowerPoint and Excel branches of `getPaintables` `:449-500`)
- Test: `tests/drawing-omml-context.test.ts`

**Interfaces:**
- Produces:
  - `src/core/math-types.ts`: `MathBoxLike`, `MathLayoutLike`, `MathLayoutOptionsLike`, `MathContextLike`, the current `DocxMath*` shapes renamed. `src/docx/math-types.ts` keeps `export type DocxMathBox = MathBoxLike`, and so on, so stage 4a code is untouched.
  - `mathContextFor(font: MathFont, mathPr?: XmlNode): OmmlMathContext`, which `mathContextOf(doc, font)` now delegates to. PowerPoint and Excel have no `m:mathPr`, so they get the package defaults.
  - `hasMathAlternates(shapes: Iterable<{ mathAlternate?: unknown; children?: … }>): boolean` in `src/drawing/math-alternates.ts`. It is type-only with respect to omml and walks groups.
  - `drawingMathContext(shapes, options?: PaintOptions): Promise<{ math?: MathContextLike; mathUnavailable?: string } | undefined>` in `src/render/paint.ts`. It returns `undefined` unless `options.officeMath` is on and `hasMathAlternates` is true; otherwise it dynamically imports `../docx/math-font`, as `mathLayoutOptions` does, and catches a failed load into `mathUnavailable`.
  - The PowerPoint and Excel branches pass `math` down (Task 5 consumes it) and add `mathDiagnostics` to the result. That is one `{ unit, kind: 'math-picture-fallback', message }` per slide or sheet with any equation shape kept as a picture. The message is `Equations shown as Office's saved picture: <reason>` when the font failed, otherwise `An equation could not be drawn as math and is shown as Office's saved picture`.

- [ ] **Step 1: Write the failing tests:**
  - `it('loads nothing without the flag or without an equation')`: a counting `mathFont` reader is called 0 times for a PowerPoint file with an equation and no flag, and for a flag-on file without one.
  - `it('loads the font once for a flag-on slide deck with equations')`: the reader is called once, and `getPaintables` resolves.
  - `it('turns a failed font load into one diagnostic per unit and keeps every picture')`: the reader throws; `mathDiagnostics` has one entry per unit with an equation shape, with the message prefix above; painting doesn't throw. (Review Focus 5. The pixel check that the picture is painted is in Task 5.)
  - `it('keeps the Word math context unchanged')`: `mathContextOf(doc, font).settings` still equals the parsed `doc.mathPr`.
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** the new test plus `tests/docx-omml-*.test.ts tests/omml-public-types.test.ts tests/ui-eager-graph.test.ts`. Expected: PASS, with the eager graph unchanged.
- [ ] **Step 5: Commit** by path.

### Task 4: The DrawingML text layout hosts equations

**Files:**
- Modify: `src/drawing/text-layout.ts` (`layoutTextBody` `:590`, `doLayoutHorizontalTextBody` `:121`, line metrics `:148-170`, autofit `scaleTextBody` `:364-454`), `src/drawing/text-paint.ts` (`paintTextBody` `:974`, recording `:1092-1199`)
- Test: `tests/drawing-omml-layout.test.ts`

**Interfaces:**
- Consumes: `MathContextLike` (Task 3) and `DrawingTextRun.math` (Task 1).
- Produces:
  - `layoutTextBody(body, width, height, measure, theme?, options?: { math?: MathContextLike })` and `paintTextBody(..., options?: { math?: MathContextLike })`. With no `math`, math runs lay out and paint as their linear text: the run is ordinary text. That is the path for any caller that doesn't opt in, such as chart user shapes and the slideshow.
  - With `math`, each math run is one unbreakable inline item: width `box.width`, ascent `box.ascent`, descent `box.descent`, from `math.layoutEquation(run.math.node, run.math.name, { fontSize: run.fontSizePt × 96/72 (after autofit scaling), unitsPerPoint: 96/72, display: false })`. Only a single-line layout counts. A `m:oMathPara` holding several `m:oMath` gives one item per equation, with a forced line break between them.
  - Line metrics: the line's ascent and descent are the maxima of the text's and the items', with no extra clearance, so PowerPoint's own line spacing rules still apply on top. The item's baseline is the line's baseline.
  - Paint: `math.draw(ctx, box, x, baseline, { color: run.color })`. The run's linear text is recorded once, through `RECORD_TEXT`, at the item's box. Then `ctx[PAINT_MATH]?.({ text, x, y: baseline - ascent, width, height: ascent + descent, paint: color, line: 0, lines: 1 })` is called, in the shape of the hook in `src/core/text-recording.ts`.
  - `mathRefusal(body, math): string | undefined` (exported for Task 5) returns a reason when the body can't host its equations: any equation refused, more than one layout line, a vertical `direction`, or a `prstTxWarp`. Otherwise `undefined`.

- [ ] **Step 1: Write the failing tests.** Use a real `MathContextLike` from `mathContextFor(await loadMathFont(read STIX from packages/omml/fonts))`, and the repo's node-canvas measure helper:
  - `it('places text and an equation on one baseline, in source order')`: body `Area = `, then an equation, then ` cm`. One line; the equation item's x lies between the two text segments' ranges; the line's ascent is at least the box's ascent. (Review Focus 1.)
  - `it('wraps the equation as one unit')`: at a width that fits `Area = ` but not the equation too, the equation starts line 2, unsplit.
  - `it('shrinks the equation with normAutofit')`: `fontScale` 0.5 gives a box width within 1 px of the unscaled width × 0.5. (Review Focus 2.)
  - `it('without a math context, draws the linear text as before')`: the layout's text equals the linear text, and it has no items.
  - `it('records the linear text once and announces it to a paint observer')`: a recording context sees the linear text exactly once; a context with a `PAINT_MATH` spy gets one call whose box equals the item's.
  - `it('refuses vertical and warped bodies and refused equations')`: `mathRefusal` returns a reason for `direction: 'vert'`, for a body with `prstTxWarp`, and for an equation the package refuses (an empty `m:oMath`, or one past the package's limits); it returns `undefined` for the plain case. (Review Focus 3, vertical.)
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.** The math layout runs inside the autofit search, so it uses the scaled size. Memoise per (node, font size), because the bisection lays the body out up to 24 times.
- [ ] **Step 4: Run** the new test plus `npx vitest run tests/text-layout*.test.ts tests/pptx-*.test.ts tests/golden.test.ts`. Expected: PASS, with existing goldens untouched.
- [ ] **Step 5: Commit** by path.

### Task 5: Choose the representation per shape at paint time

**Files:**
- Modify: `src/drawing/math-alternates.ts` (adds `resolveMathAlternate` beside Task 3's `hasMathAlternates`)
- Modify: `src/pptx/render.ts:33-77` (`renderSlide` options), `src/drawing/scene-paint.ts`, `src/xlsx/render.ts:1600-1604` (drawings) and `sheetPaintable`
- Test: `tests/drawing-omml-render.test.ts`

**Interfaces:**
- Consumes: `mathAlternate` (Task 2), `drawingMathContext` (Task 3), `mathRefusal` and the `{ math }` layout option (Task 4).
- Produces:
  - `resolveMathAlternate<S>(shape: S & { mathAlternate?: MathAlternate<S> }, math: MathContextLike | undefined): { use: 'choice'; shapes: S[] } | { use: 'fallback'; reason?: string }`. It is memoised per shape in a `WeakMap` keyed by the context. It returns `'choice'` only when `math` exists and `mathRefusal` is `undefined` for every text body in every choice shape.
  - Scene painting, for both PowerPoint and Excel: on a shape with `mathAlternate`, if the resolution is `choice`, paint the choice shapes in its place, with `{ math }` passed to their text, and skip the next `fallbackCount − 1` shapes. Otherwise paint as today. A `fallback` with a `reason` marks the unit for Task 3's `mathDiagnostics`.
  - `renderSlide(..., { …, math? })` and `sheetPaintable(sheet, { …, math? })` accept the context.

- [ ] **Step 1: Write the failing tests** (node-canvas, real font):
  - `it('draws the equation box natively with the flag on')`: with the `buildChartDocument('pptx', omml + fallback)` deck, with the flag on, the slide's pixels inside the shape differ from the fallback picture's. The fallback image is a solid colour from the gallery builder, so with the flag on that colour is absent in the box, and with the flag off the box is that colour exactly as today.
  - `it('draws the equation in an Excel drawing natively with the flag on')`: the same through `buildChartDocument('xlsx', …)`.
  - `it('keeps the whole shape as the picture when one of its equations is refused')`: a Choice with two equations, one refused, paints the fallback colour, and `mathDiagnostics` has exactly one entry for that slide. (Review Focus 4.)
  - `it('keeps the picture for vertical text and a font that failed to load')`: both paint the fallback colour. (Review Focus 3 and 5.)
  - `it('applies the shape rotation to the equation')`: the shape with `rot` of 90° puts the drawn ink inside the rotated bounds. (Review Focus 3, rotation.)
  - `it('makes the equation text searchable')`: the recorded text for the slide contains the linear text once with the flag on; with the flag off it is as on `main`.
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run** the new test, `tests/pptx-*.test.ts`, `tests/xlsx-drawing*.test.ts`, `tests/golden.test.ts`, and Tasks 1–4's tests. Expected: PASS.
- [ ] **Step 5: Commit** by path.

### Task 6: Worker, server and the props

**Files:**
- Modify: whatever is missing in `src/worker/office-worker.ts`, `server/src/render.ts` (the PowerPoint and Excel open paths already get `paintOptions.officeMath`; add `mathDiagnostics` to `OpenResult` for them), `src/react/OfficeDoc.tsx` (the docs comment for the prop: it now covers slides and sheets)
- Test: `server/test/omml-drawing.test.ts`, append to `tests/officemath-prop.test.tsx`

**Interfaces:**
- Consumes: Tasks 3–5.
- Produces: no new API. `OV_OFFICE_MATH=1` now also draws PowerPoint and Excel equations, and their search and copy include the linear text.

- [ ] **Step 1: Write the failing tests:**
  - Server (`bun test`): with the flag on, a PowerPoint deck from `buildChartDocument('pptx', omml + fallback)` opened through the pool serves the linear text to search (1 match) and copy. With the flag off it doesn't, as today. Paint over the box withholds it, as for Word (`PAINT_MATH` evidence).
  - Server: a font that can't be read leaves the picture and gives `mathDiagnostics` with `math-picture-fallback` in `OpenResult`.
  - Prop: `OfficeFile` with `officeMath` passes it through for a `.pptx`, as the Word case does.
- [ ] **Step 2: Run.** Expected: FAIL.
- [ ] **Step 3: Implement** the missing plumbing only. The Excel tiles path (`renderSheetViewport`) stays without `officeMath`; see Rulings.
- [ ] **Step 4: Run** the new tests and the server omml tests. Expected: PASS.
- [ ] **Step 5: Commit** by path.

### Task 7: Goldens, the real files, runtime and docs

**Files:**
- Create: `tests/golden-omml-drawing.test.ts`, `tests/goldens/omml-drawing/*.png`
- Modify: `server/README.md` (`OV_OFFICE_MATH` now covers PowerPoint and Excel), `src/demo/` only if the `?officeMath=1` toggle doesn't already reach slides and sheets

- [ ] **Step 1:** Golden suite, with the conventions of `tests/golden-omml-docx.test.ts` (threshold 8, ratio 0.005; a missing golden is recorded on the first run; `OFFICEVIEW_STRICT_GOLDEN=1` fails instead): `text-and-equation`, `display-equation`, `autofit-equation`. Each is a slide rebuilt from the Task 0 fixture XML, rendered with the flag on.
- [ ] **Step 2:** Controller: build a review sheet of each golden next to Office's fallback picture from Task 0. A codex reviewer approves it before the goldens are locked, as in 4a.
- [ ] **Step 3:** `it('the Office-authored slide and sheet draw every equation natively')`: zero `math-picture-fallback` diagnostics for the Task 0 files.
- [ ] **Step 4:** Runtime check (runtime-verify): open the Task 0 `.pptx` and `.xlsx` in the demo with `?officeMath=1` and without it. Take screenshots, check that Cmd+F finds an equation's linear text, and check that the console has no errors.
- [ ] **Step 5:** Run the full suite and `stop-gate.sh --all`. Commit by path.

## Rulings in this plan (each costs something if wrong)
1. **The Choice is parsed beside the Fallback, not instead of it.** Flag-off behaviour can't change this way. Cost: a heavier parsed model, and coverage still reports `raster-fallback` when the shape is drawn natively.
2. **No Fallback means no native draw.** An equation alternate without a picture keeps today's skip and diagnostic. Office always writes one, so this is rare. Cost: hand-made files lose those equations.
3. **Paragraph alignment governs, and `m:jc` is ignored in text boxes.** Task 0's provenance note checks this against what PowerPoint wrote. Cost: a display equation could be misaligned in Office-authored files.
4. **Equations in text boxes never break across lines.** One that is too wide overflows like a long word. Cost: long equations in narrow boxes overflow, where Office would break them.
5. **Vertical and warped text keep the picture.** Cost: those rare shapes stay pictures.
6. **The slideshow, chart user shapes and the Excel tiles path keep the picture or the linear text.** They don't opt in to `math` in 4b. Cost: equations differ between the viewer and the slideshow until a follow-up.
7. **Line spacing.** An equation line uses the text model's own spacing, with no extra clearance. That differs from 4a's 0.1 em in Word, because PowerPoint's line spacing already adds leading. Cost: a tall equation can touch the line above at 100% spacing.
