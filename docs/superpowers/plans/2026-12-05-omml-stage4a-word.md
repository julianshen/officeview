# OMML stage 4a: Word equations drawn natively — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** With the new opt-in `officeMath` prop, Word documents draw their equations with `@officeview/omml` (inline in lines, display equations on their own justified and broken lines), keep them findable and copyable, and fall back to stage 0's linear text with a diagnostic whenever the package refuses.

**Architecture:** Parsing stays flag-independent: each stage 0 linear-text run also keeps its OMML element (`run.math`), and the document keeps `m:mathPr`. Only paint options carry the flag. When it is on and the document has equations, `getPaintables` lazily loads the bundled STIX Two Math font once and hands `layoutDocx` a math context. `layoutParagraph` then turns math runs into segments that carry a laid-out `MathBox`. Line metrics use the box's ascent and descent, and the painter calls the package's `draw` and records the linear text for search and copy.

**Tech Stack:** TypeScript, Bun 1.4.5, vitest, canvas 2D; `@officeview/omml` (workspace package, stages 1–3).

**Spec:** `docs/superpowers/specs/2026-12-02-omml-equations-design.md` (stage 4, goals G7 and G1–G2, "Decided" and "Constraints").

**Re-cut (builder's call, spec "Stages … the builder may re-cut"):** stage 4 is split. **4a (this plan): Word.** **4b (next plan): PowerPoint and Excel text boxes** (taking the `mc:Choice` branch, `a14:m` slots in `src/drawing/text-layout.ts`, slot painting and scaling, XLSX `OMML` marking). The two share nothing but the font loader and the XML adapter built here.

## Global Constraints

- **Flag off:** "behaviour stays exactly as today, including the saved-picture fallback and the existing tests' expectations." With `officeMath` unset, layout output, paint calls and diagnostics are unchanged.
- The prop is named `officeMath`, on `OfficeFile`, `OfficeDoc` and `useOfficeFile`, "like `interactiveSheets`".
- "An equation that disappears without a diagnostic" is a failure. Every refusal (parse, layout, or font load) keeps stage 0's linear text and adds a diagnostic.
- "Changes to how anything else renders in officeview" are a failure: lines without equations lay out identically with the flag on.
- **Font:** STIX Two Math via `@officeview/omml/stix-two-math` (`stixTwoMathUrl()`), fetched lazily on the first equation, and never for a document without one. The package never fetches; officeview does.
- **Server:** loads the font from disk. The painter uses only plain path calls (already true of `draw`).
- **Search, copy and screen readers** use the linear text (stage 0's `ommlLinearText`, already the run's `text`).
- `@officeview/omml` is a normal runtime dependency (`"workspace:*"`), not bundled into officeview's `dist`. **Superseded (owner ruling on PR #143, 2026-12-06):** the package is unpublished, so officeview bundles it (a `devDependency`; the lazy math-font chunk carries it and its font).
- Existing test files are append-only. No existing goldens or limits change. Bun 1.4.5, and the repo's lint and stop-gate rules apply.
- **Units:** docx layout is CSS px at 96 dpi, so `layout` gets `fontSize = pt × 96/72` and `unitsPerPoint = 96/72`.

## Review Focus

1. **Bundled-font URL in a consumer's bundle:** if `fetch(stixTwoMathUrl())` fails (a bundler did not copy the asset, or the network is offline), every equation still shows as linear text with one diagnostic, never blank. Test in Task 3.
2. **Equations outside body text** (table cells, headers and footers, footnotes) draw like the body, because they share `layoutParagraph`. Vertical table cells, which use their own engine, keep linear text. Tests in Task 4.
3. **Find and copy across an equation:** Cmd+F for the linear text still finds it, and copying a range that spans it yields the linear text. Test in Task 4.
4. **Repeated layout** (resizes, the field-convergence passes, headers on every page) parses each OMML element once, not once per pass. Test in Task 4.
5. **Run properties on math:** the run colour paints the equation, and the run size sets its size. A superscripted or subscripted run scales like text (×0.7, floor 6 pt). Test in Task 4.

---

### Task 1: Depend on the package; adapt officeview's XML to it

**Files:**
- Modify: `package.json` (add `"@officeview/omml": "workspace:*"` to `dependencies`), `bun.lock` (via `bun install`)
- Create: `src/docx/omml.ts`
- Test: `tests/docx-omml-adapter.test.ts`

**Interfaces:**
- Produces:
  - `ommlNode(node: XmlNode, name: string): OmmlNodeLike`. Adapts an element from officeview's readers (ordered or namespace-aware) to the package's `OmmlNodeLike` (`nodeType`, `namespaceURI`, `localName`, `nodeValue`, `childNodes`, `getAttributeNS`).
    - The namespace comes from `orderedElementNamespaceUri(node) ?? elementNamespaceUri(node)`, else the OMML namespace for `oMath`/`oMathPara` children (a reader that records none).
    - `getAttributeNS(ns, local)` reads `attrs(node)[local]`.
    - Text children are `nodeType 3`.
  - `parseEquation(node: XmlNode, name: 'oMath' | 'oMathPara'): MathTree | MathRefusal`. It is memoised in a `WeakMap<XmlNode, …>` (the result is never recomputed for the same node) and never throws. Use the package's refusal type as exported (check `packages/omml/src/index.ts`).

- [ ] **Step 1: Write the failing test.** For every `m:oMath` and `m:oMathPara` element of `packages/omml/tests/fixtures/word-equations.document.xml`:
  - Read the document through officeview's ordered reader (`parseXmlOrdered`) and find each element with `orderedChildren`.
  - `expect(parseEquation(node, name)).toEqual(parse(elementString))`. Here `elementString` is that element's source text cut from the file, with the `m:` and `w:` namespace declarations added.
  - Also: `parseEquation` returns the same object for the same node twice. A non-math element refuses and doesn't throw. `package.json` `dependencies['@officeview/omml'] === 'workspace:*'`.
- [ ] **Step 2:** Run `bunx vitest run tests/docx-omml-adapter.test.ts`. Expected: FAIL (module `src/docx/omml.ts` missing).
- [ ] **Step 3:** Add the dependency (`bun install`), then implement `src/docx/omml.ts`.
- [ ] **Step 4:** Run the test. Expected: PASS. Then run `bun run typecheck` and `bun run typecheck:omml`; both should be clean.
- [ ] **Step 5:** Commit `package.json bun.lock src/docx/omml.ts tests/docx-omml-adapter.test.ts`: "feat(docx): depend on @officeview/omml and adapt OMML elements to it".

### Task 2: Keep the equation on the run and `m:mathPr` on the document

**Files:**
- Modify: `src/docx/types.ts` (the `DocxTextRun.math` field, `DocxDocument.mathPr`), `src/docx/parse.ts` (`addMath` at ~421, `loadSettings` at ~1454)
- Test: `tests/docx-omml-model.test.ts`

**Interfaces:**
- Produces:
  - `DocxTextRun.math?: DocxMath`, where `DocxMath = { node: XmlNode; name: 'oMath' | 'oMathPara'; display: boolean; equation: number }`.
    - Inline: `{ node: oMath, name: 'oMath', display: false, equation: 0 }`.
    - In an `oMathPara`, each equation's linear run gets `{ node: the oMathPara, name: 'oMathPara', display: true, equation: i }`, where `i` is that `m:oMath`'s index among the `oMathPara`'s `oMath` children. That index matches `MathBox.equation` from `layout`.
    - The `'\n'` separator runs carry no `math`.
  - `DocxDocument.mathPr?: XmlNode`: the `m:mathPr` element of `settings.xml`, read with a reader whose nodes `ommlNode` accepts.

- [ ] **Step 1: Write the failing tests.**
  - An inline equation's run has `math.display === false`, and `parseEquation(run.math.node, run.math.name)` is not a refusal.
  - A two-equation `oMathPara` gives runs with `equation` 0 and 1 that share one `node`.
  - Runs found through `mathWithin` (`fldSimple`) and a Choice holding only equations also carry `math`.
  - A docx whose `settings.xml` has `<m:mathPr><m:brkBin m:val="after"/></m:mathPr>` gives `parseMathSettings(ommlNode(doc.mathPr!, 'mathPr')).brkBin === 'after'`. A docx without one has `mathPr` undefined.
  - Build docs with the helpers the stage 0 tests use (`tests/docx-omml-paragraph.test.ts`).
- [ ] **Step 2:** Run `bunx vitest run tests/docx-omml-model.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement: `addMath` attaches `math`, and `loadSettings` also returns `mathPr`, which `parseDocx` stores. Text, `mathLinear` and diagnostics are unchanged.
- [ ] **Step 4:** Run the new test plus `tests/docx-omml-*.test.ts`. Expected: all PASS.
- [ ] **Step 5:** Commit: "feat(docx): keep each equation's OMML element and m:mathPr in the model".

### Task 3: The flag, the lazy font and the math context

**Files:**
- Create: `src/docx/math-font.ts`
- Modify: `src/render/paint.ts` (`PaintOptions`, the docx branch of `getPaintables` at ~366), `src/docx/layout.ts` (`layoutDocx` signature at 625)
- Test: `tests/docx-omml-font.test.ts`

**Interfaces:**
- Produces:
  - `loadMathFont(read?: () => Promise<ArrayBuffer | Uint8Array>): Promise<MathFont>`.
    - It is memoised per `read` function. The default reader is `fetch(stixTwoMathUrl())` then `arrayBuffer()`.
    - A rejected load is not cached, so the next document retries.
  - `PaintOptions.officeMath?: boolean` and `PaintOptions.mathFont?: () => Promise<ArrayBuffer | Uint8Array>`. The second is `@internal`, for the server and tests.
  - `docHasMath(doc: DocxDocument): boolean`. True when any run in body, tables, headers, footers or notes has `math`.
  - `DocxMathContext = { font: MathFont; settings: MathSettings }`, with `layoutDocx(document, measure, options?: { math?: DocxMathContext; mathUnavailable?: string })`.
    - Settings are `parseMathSettings(ommlNode(doc.mathPr))`, or `DEFAULT_MATH_SETTINGS` when absent.
    - When the font fails to load, the paint path calls `layoutDocx` with `mathUnavailable: <reason>`, and every page holding an equation gets the diagnostic `'math-linear-fallback'`.
  - `PageLayout.diagnostics` gains the member `'math-linear-fallback'`.

- [ ] **Step 1: Write the failing tests.**
  - With `getPaintables(doc, { mathFont: spy })`:
    - with `officeMath` unset, `spy` is never called;
    - with `officeMath: true` and a doc without equations, `spy` is never called;
    - with `officeMath: true` and a doc with one, `spy` is called once across two `getPaintables` calls.
  - `stixTwoMathUrl().href` ends with `STIXTwoMath-Regular.otf`, and `loadMathFont()` with the default reader resolves under Bun.
  - With `mathFont: () => Promise.reject(new Error('offline'))`, the page lays out the stage 0 linear text and `pages[0].diagnostics` contains `'math-linear-fallback'`. Check this through `layoutDocx`, or through the paintables' diagnostics.
- [ ] **Step 2:** Run `bunx vitest run tests/docx-omml-font.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement. `getPaintables` awaits the font only when `officeMath && docHasMath(doc)`, before `layoutDocx`. Until Task 4 the math context is accepted but unused.
- [ ] **Step 4:** Run the test, then `bun run test`. Expected: PASS with no other changes.
- [ ] **Step 5:** Commit: "feat(render): officeMath paint option with a lazily loaded math font".

### Task 4: Inline equations in Word lines

**Files:**
- Modify: `src/docx/layout.ts`:
  - `Segment` (33): add `math?: MathBox`;
  - `tokenize` (223) and `layoutParagraph` (259), including `flush` (~359–436);
  - the line keep-condition in `layoutDocxPass` (~747–760);
  - `paintLines` in `renderPages` (~1061–1150).
- Test: `tests/docx-omml-inline.test.ts`

**Interfaces:**
- Consumes: `parseEquation` and `ommlNode` (Task 1), `run.math` (Task 2), and `layoutDocx`'s `options.math` (Task 3).
- Produces: a `Segment` with `math` set has `text` = the run's linear text, `widthPx = box.width`, and `logical` as an ordinary text segment has.

**Rules:**
- **Becoming a math segment.** With `options.math` set, a run whose `math.display === false` becomes one unbreakable token. It is laid out with `layout(tree, { font, fontSize: pt × 96/72, unitsPerPoint: 96/72, display: false, settings })`, where `pt` is the run's size after the existing superscript/subscript scaling.
- **Fallback.** If `parseEquation` or `layout` refuses, the run stays its stage 0 linear text and the page gets `'math-linear-fallback'`.
- **Line metrics.** For a line holding math segments, `descent = max(the line's existing text descent, max box.descent)`, `h = max(h, max box.ascent + descent)` and `baselinePx = y + h − descent`. Text on the line keeps that same baseline. Lines without math are computed exactly as today.
- **Keeping lines.** A line whose only content is math segments is kept, not dropped as empty.
- **Painting.** Paint with `draw(ctx, box, x, baseline, { color: <the run colour as text uses it> })`, where `x` is the pen position text would use. When `ctx[RECORD_TEXT]` exists, call `record(seg.text, …)` exactly as a text segment does, and draw no `fillText` for it.
- **Vertical cells.** `layoutVerticalCellParagraphs` (~1884) is unchanged: equations there stay linear text.

- [ ] **Step 1: Write the failing tests.** Lay out with a real `MathFont`, `await loadMathFont()`.
  - **Basic layout.** With the math option, `Area πr^2 m` gives a segment with `math` whose `widthPx` equals `box.width`. Without it, the result `toEqual`s the stage 0 layout: no segment has `math`, same widths.
  - **Line height.** A line holding a built-up fraction is taller than the same paragraph's text-only line. The text segment and the math segment share `line.baselinePx`.
  - **Paint.** Under `createRecordingContext`, painting records the linear text `πr^2` once. `buildTextIndex` finds `πr^2`, and the recorded calls include `bezierCurveTo` or `lineTo` paths with no `fillText('πr^2')`.
  - **Refusal.** A hostile equation (nesting past the package's limit) shows linear text, and its page's diagnostics contain `'math-linear-fallback'`.
  - **Everywhere layoutParagraph runs.** Equations in a table cell, a header and a footnote get math segments.
  - **Parsed once.** Spy on the package `parse` through `parseEquation`'s memo, or count WeakMap misses: across two `layoutDocx` calls on one document, each element is parsed once.
  - **Run properties.** A red run (`w:color FF0000`) paints the equation with `fillStyle` `#ff0000`. A superscripted equation run's box is 0.7× the size of the same run without superscript.
  - **Without equations.** A document without equations lays out `toEqual` with and without the math option.
- [ ] **Step 2:** Run `bunx vitest run tests/docx-omml-inline.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement the rules above.
- [ ] **Step 4:** Run the test, then `bun run test`. Expected: PASS, with no change to other test files' results.
- [ ] **Step 5:** Commit: "feat(docx): draw inline equations natively under officeMath".

### Task 5: Display equations: justification and line breaking

**Files:**
- Modify: `src/docx/layout.ts` (`layoutParagraph`)
- Test: `tests/docx-omml-display.test.ts`

**Interfaces:**
- Consumes: Task 4's math segments, plus `run.math.display/equation` (Task 2).

**Rules:**
- **Laying out the paragraph.** With `options.math` set, a paragraph's display runs, which share one `oMathPara` node, are laid out once with `layout(tree, { …, display: true, width: <the paragraph's usable line width in px> })`.
- **Placing its lines.** Each returned `MathBox` (`equation` = i) becomes one math segment on its own line, at the run for equation `i`.
  - The `'\n'` runs between equations, and the breaks between one equation's lines, become line breaks.
  - The line is placed at the line's start plus `MathBox.x`, and the paragraph's `align` is not applied on top. The package's `jc` placement (left, right, center, centerGroup, margins, `wrapIndent`) wins.
- **Fallback.** If the `oMathPara` refuses, all its runs stay linear text with the paragraph's stage 0 alignment, and the page gets `'math-linear-fallback'`.

- [ ] **Step 1: Write the failing tests.**
  - **Centred.** A single centred display equation's segment centre sits at the content area's centre, within 1e-6.
  - **centerGroup.** Two equations under `centerGroup` start at the same x.
  - **Line breaking.** `a+b+…` long enough to exceed a narrow page breaks into ≥ 2 lines, each `x + width ≤ content width + 1e-6`, except a single-atom overflow line.
  - **Settings applied.** `m:mathPr` `brkBin after` from `settings.xml` changes where the operator goes.
  - **Refused.** A refused `oMathPara` keeps its stage 0 centre alignment.
- [ ] **Step 2:** Run `bunx vitest run tests/docx-omml-display.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run the test, then `bun run test`. Expected: PASS.
- [ ] **Step 5:** Commit: "feat(docx): lay out display equations with justification and line breaking".

### Task 6: The viewer prop, the worker and the server

**Files:**
- Modify: `src/components/OfficeDoc.tsx` (prop at ~120; the `getPaintables` calls at ~346 and ~674 and their effect dependencies), `src/components/OfficeFile.tsx` (the prop type and the `useOfficeFile` options at ~84/101/254), `src/worker/office-worker.ts` (`WorkerRenderOptions.officeMath?: boolean`) and `src/worker/workerMessages.ts`, plus `server/src/render.ts` (a render option, the font from disk, and `layoutFingerprint` at ~123).
- Test: `tests/officemath-prop.test.ts(x)` (follow the existing `OfficeDoc` and worker test patterns), `server/test/omml.test.ts`

**Interfaces:**
- **Viewer prop.** `officeMath?: boolean` on `OfficeDocProps`, `OfficeFileProps` and the `useOfficeFile` options.
  - `OfficeDoc` passes it into `getPaintables`, and changing it re-runs paintables.
  - `useOfficeFile` forwards it wherever it builds paintables or worker requests; if it builds neither, it only passes it through to `OfficeDoc`, and that is ledgered.
- **Server.**
  - A server option enables it, default off.
  - The font bytes are read with `readFile(fileURLToPath(stixTwoMathUrl()))` and passed as `PaintOptions.mathFont`.
  - When it is on, `layoutFingerprint` includes `omml:<font sha256 prefix>`.

- [ ] **Step 1: Write the failing tests.**
  - **Viewer.** Rendering `OfficeDoc` with `officeMath` gives a `getPaintables` call with `officeMath: true`; without it, the call omits the option. Use the existing component test harness, mocking at the same seam other `OfficeDoc` tests use.
  - **Worker.** `handleWorkerRequest` with `options.officeMath` reaches `getPaintables`.
  - **Server.** A docx with an equation rendered with the option records path draw commands and no `fillText` of its linear text. The fingerprint differs between on and off.
- [ ] **Step 2:** Run the tests. Expected: FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run `bun run test`, `bun run test:server`, `bun run typecheck` and `bun run typecheck:server`. Expected: PASS.
- [ ] **Step 5:** Commit: "feat: officeMath prop through OfficeDoc, OfficeFile, the worker and the server".

### Task 7: Goldens, the real Word fixture and runtime evidence

**Files:**
- Create: `tests/docx-omml-golden.test.ts` (follow `tests/golden.test.ts`), new PNGs under `tests/goldens/omml-docx/`
- Modify: `src/demo/main.tsx` (an `officeMath` toggle, e.g. a `?officeMath=1` query parameter), `.claude/feature-map.yaml` if it exists (a `docx.equations` feature)

- [ ] **Step 1: Write the tests.**
  - **Real Word fixture.** A docx built around `packages/omml/tests/fixtures/word-equations.document.xml` lays out with `officeMath` with no `'math-linear-fallback'`, and every equation is a math segment.
  - **Goldens.** Three pages: inline in a sentence; display centred and `centerGroup`; a display equation broken across lines.
- [ ] **Step 2:** Run the tests. Expected: FAIL (no goldens yet).
- [ ] **Step 3: Review the pages before locking them.** Render the three pages, look at each PNG, and fix any defect test-first.
  - Write a review sheet (our page next to the same equations' `toMathML` in Chromium; see `packages/omml/scripts/review-sheet.ts`) to the scratchpad.
  - Have a reviewer from a different model family review it.
  - Then lock the goldens.
- [ ] **Step 4:** Run `bun run test`. Expected: PASS. Then run `runtime-verify` on the demo with `officeMath` on: screenshots of the three cases, Cmd+F for an equation's linear text, zero console errors.
- [ ] **Step 5:** Commit: "test(docx): goldens and the real Word fixture for native equations".
