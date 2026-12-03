# Office equations (OMML) on canvas: design

Status: approved by the owner, 2026-12-02 ("Go as you suggested"). The owner picked approach A, fidelity option 2, an opt-in flag first, and the scoped package published first.

## Intent
Word, PowerPoint and Excel store equations as Office Math Markup Language (OMML, ECMA-376 Part 1 §22.1). Today officeview does not draw them:
- **Word:** body equations are dropped silently. A paragraph holding `a+b` as an equation renders without it, and nothing is reported. The Word parser (`src/docx/`) never reads `m:oMath` or `m:oMathPara`.
- **PowerPoint and Excel:** an equation object shows the picture Office saved beside it, marked `raster-fallback` (feature `OMML`). Without a saved picture it is skipped with an `unsupported-content` diagnostic (`src/drawing/content.ts:875`, `src/pptx/parse.ts:657`).

The owner wants equations drawn properly, by **a standalone, published package that other canvas-based products can use too**. officeview is its first user.

## Goals
- **G1. A standalone package** (working name `@officeview/omml`; the published name is the owner's to confirm). It takes OMML and draws it on a canvas. It has no React and no runtime dependencies, and does no DOM work beyond the `CanvasRenderingContext2D` it is given. It runs in a worker (`OffscreenCanvas`) and headless.
- **G2. Its API** (shape, not final names):
  - `parse(omml: string | Node-like) → MathTree | refusal`: the tree, or a refusal with a reason.
  - `layout(tree, { font, fontSizePt, style options }) → MathBox`: the box has width, ascent and descent (for placing in a line), a draw list, and optional break points for display equations.
  - `draw(ctx, box, x, baselineY, { color })`: replays the draw list.
  - `toLinearText(tree) → string`: a plain-text form for search, copy and screen readers, close to Word's linear format (UnicodeMath).
- **G3. Coverage:** every OMML construct in §22.1 in the first version:
  - **Structures:** accent, bar, box, border box, delimiter, equation array, fraction (bar, skewed, linear, no-bar), function, group character, lower and upper limit, matrix, n-ary, phantom, radical, pre-sub-superscript, subscript, superscript, sub-superscript.
  - **Runs:** math runs with their run properties (`m:rPr` style and script: roman, script, fraktur, double-struck, sans-serif, monospace; bold and italic; literal and normal text).
  - **Containers:** `m:oMath` and `m:oMathPara` with their justification.
  - **Document settings:** `m:mathPr` (in Word's `settings.xml`): small fractions, n-ary and integral limit placement, binary and subtraction break rules, display defaults, margins and wrap indent.
  - **Embedded Word runs** (`w:r` inside math): drawn as text in the run's font.
- **G4. Layout:** follows the font's OpenType MATH table (constants, italic corrections, top accent attachment, kerning, glyph variants and assemblies for stretchy delimiters, radicals, accents and large operators), plus the OMML properties. Where OMML and TeX differ, OMML wins. Examples are n-ary limit placement and delimiter `grow`/`shp`.
- **G5. Glyphs drawn from their outlines.** Glyph variants and assembly parts usually have no Unicode mapping, so `fillText` cannot reach them. The package reads the font's outlines itself and draws them as paths.
- **G6. A bundled math font: STIX Two Math** (SIL OFL 1.1), as close as a free font gets to Cambria Math. Callers may pass any other font with a MATH table. Cambria Math cannot be bundled, because its licence forbids it.
- **G7. officeview integration:**
  - **Word:** inline equations (`m:oMath` in a paragraph) take part in line layout as inline boxes. Display equations (`m:oMathPara`) are laid out as their own lines, with Word's justification, and long ones break at operators per `m:mathPr`.
  - **PowerPoint and Excel:** equation objects are drawn natively. The saved picture stays the fallback whenever the package refuses.
  - **Search, copy and screen readers:** they use `toLinearText`.
  - **Diagnostics:** each refusal gives one, never a silent drop. The Word case gains one even before the package lands (see stages).
- **G8. Proof:** golden images and layout snapshots per construct and per combination, plus a corpus sweep. Fidelity is "correct math typesetting by the MATH table and the OMML spec", not measured against Word (owner, option 2). A later stage may measure a handful of reference equations against real Word.

## Non-goals
- Pixel equality with Word in this project.
- Editing equations, LaTeX or MathML input or output, and SVG or PDF painters. The draw list makes these easy later.
- Office's older equation formats: Equation Editor 3.0 OLE objects and MathType. These keep their saved picture.
- Rendering through `fillText` or the DOM.

## Anti-goals (failure even if it looks right)
- An equation that disappears without a diagnostic.
- A wrong equation drawn confidently: a misread structure, such as a sub- and superscript swapped, or a missing delimiter. Refusing and falling back is always better.
- Unbounded work or memory on hostile input (deep nesting, huge matrices, giant n-ary chains). The package must have explicit limits and refuse past them.
- Changes to how anything else renders in officeview.

## Approaches (owner picked A)
- **A. Our own engine: OMML → math tree → MATH-table layout → draw list → canvas painter (picked).** No dependencies, deterministic and golden-testable, OMML rules rather than TeX's, and it works in workers and headless. It is the most work.
- **B. Convert to MathML or LaTeX and draw MathJax's SVG paths.** Fastest to a good look, but it adds hundreds of KB, uses TeX spacing, and puts a heavy dependency into a package meant to be small.
- **C. Compile a C++ or Rust math engine to WebAssembly.** A heavy build and hard to debug, and it still needs an OMML front end. Dropped.

## Decided
- Canvas is the target (owner).
- Approach A (owner).
- Fidelity option 2 (owner).
- **Opt-in first (owner):** officeview draws equations only when a new prop is set (working name `officeMath`, on `OfficeFile`, `OfficeDoc` and `useOfficeFile`, like `interactiveSheets`).
  - **Flag off:** behaviour stays exactly as today, including the saved-picture fallback and the existing tests' expectations.
  - **Exception:** stage 0's Word diagnostic and linear text are on regardless, because a silent drop is a bug, not a feature. The tests for it are new.
  - Turning the flag on by default is a later decision.
- **Package name and publishing (owner):**
  - The name is `@officeview/omml`. The owner creates the npm organisation `officeview` before the first publish.
  - The package is published first. officeview lists it as a normal runtime dependency, not bundled into its `dist`, and the two are released together by `publish.yml` in that order.
- **Package home (my call):** a workspace in this repo (`packages/omml`), published separately, sharing CI and test setup. This changes the repo from one published package to two. The `server` workspace already exists, so workspaces are in use.
- **Font (my call):** STIX Two Math bundled, with a pluggable font parameter.
- **Text form (my call):** a linear text close to UnicodeMath, used for search, copy and accessibility.
- **PowerPoint and Excel text boxes (my call, from the builder check):** an equation there is `a14:m` inside an ordinary paragraph, under `mc:AlternateContent`, and the saved Fallback is a picture of the whole text box. Drawing natively therefore means taking the Choice branch for the whole text box. officeview's own text engine then lays out that box's ordinary text, as it already does for every text box without an equation. The DrawingML text layout must host inline math boxes, the same work as Word's `DocxInline`. The choice is per shape: if the package refuses any equation in the shape, the whole shape keeps the saved picture, with a diagnostic.
- **How correctness is checked without Word (my call):** golden images alone only prove stability. Each construct also gets:
  - structural assertions on the laid-out box: which child sits where, above, below or after, so that swapped scripts or a missing delimiter fail a test;
  - a review sheet before goldens are locked: our rendering next to the browser's MathML rendering of the same tree, in Chromium, which implements MathML Core. It is reviewed by a reviewer from a different model family, and offered to the owner.
  - `toMathML(tree)` exists for this, as a test aid; it is not a public promise.
- **Test corpus (my call):** no file in `corpus/` contains OMML today. The project builds its own:
  - hand-built OMML per construct;
  - real files authored in Word, PowerPoint and Excel on this Mac by automation (as with the Excel captures), so the markup is Office's own. This is authoring only; nothing is measured against Office (fidelity option 2).
- **Font delivery (my call):** the package ships STIX Two Math as an OTF file (about 1.3 MB, CFF outlines) behind its own subpath export. It is not WOFF2, which would need a Brotli decoder. `layout` takes font bytes; the package never fetches. A helper resolves the bundled file's URL for callers that want it. officeview fetches it lazily on the first equation, in the main thread or the worker.
- **Server streaming (my call):** in scope. The painter uses only plain context path calls (`moveTo`, `lineTo`, `bezierCurveTo`, `quadraticCurveTo`, `closePath`, `fill`, `fillRect`), not `Path2D`, so it works on node-canvas. The server loads the font from disk.
- **Reflow (my call):** Word documents with equations will reflow. Equations now take up space, and STIX metrics differ from Cambria Math. This is accepted: officeview does not promise Word's page breaks. Stage 0's linear-text placeholder is ordinary text in the paragraph's font.

## Constraints
- Bun 1.4.5, TypeScript, and the repo's existing lint and stop-gate rules apply to the new package.
- **Runtime dependencies:** none for the package. officeview depends on it as a workspace package.
- **Existing tests:** existing test files are append-only. No existing goldens or limits change.
- **Licences:** the font's OFL licence file ships with the package, and provenance is recorded as for `src/core/fonts/vendor`.
- **Size:** the package size and the bundled font's size are reported. The font should be loadable lazily, so officeview users who never meet an equation don't download it.

## Stages (proposed; the builder may re-cut)
0. **Stop the silent drop in Word now.** Emit a diagnostic and draw the equation's linear text in place, with a placeholder style. This is independent of the package, so it ships first.
1. **Package skeleton:** OMML parser to tree, with limits and refusals; font reader (sfnt, the MATH table, outlines for the bundled font's format); `toLinearText`.
2. **Layout and painter for the core constructs:** runs, fraction, scripts, radical, delimiter, n-ary, function, accent and bar. Goldens.
3. **Remaining constructs:** matrix, equation array, box, border box, group character, limits, phantom, pre-scripts, and `m:mathPr` settings. Line breaking for display equations.
4. **officeview integration:** Word inline and display, PowerPoint and Excel objects (native first, then the saved picture), search, copy, accessibility, worker path and lazy font load.
5. **Publish:** README, versioning and the release workflow for the second package.

## Left to the builder
- The internal tree shape, the draw-list format, and how layout is cached.
- The outline format to support first (CFF or glyf). It is whichever format the chosen STIX Two Math file uses; the other is added only if needed.
- Exact limits: nesting depth, node count, matrix size and glyph count.
- How line layout in `src/docx/layout.ts` hosts an inline box (today `DocxInline` is text or image).
- The linear-text details beyond "readable and searchable".
