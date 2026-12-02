# OMML Stage 0: Word equations stop disappearing — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** A Word equation (`m:oMath`, `m:oMathPara`) is no longer dropped silently. It shows as plain linear text in the paragraph's font, and the paragraph records an `unsupported-math` diagnostic.

**Architecture:**
- **New helper:** `ommlLinearText` (src/docx/math-text.ts) turns an OMML node into a linear string close to UnicodeMath.
- **Parser change:** `parseParagraph`'s `walk` (src/docx/parse.ts) adds that string as an ordinary text run wherever it meets `oMath` or `oMathPara`, and pushes one diagnostic per paragraph.
- **What else follows:** search, copy and the accessible text all read `paragraph.runs`, so they pick the text up with no further change.
- **Not in this stage:** the package and the `officeMath` flag. This stage is always on (spec, "Opt-in first", exception).

**Tech Stack:** TypeScript, Bun 1.4.5, vitest (`bunx vitest run`).

**Spec:** `docs/superpowers/specs/2026-12-02-omml-equations-design.md` (stage 0; Goals G7; "Opt-in first" exception; "Reflow").

## Global Constraints
- **No new dependencies.** Existing test files are append-only; no existing golden, limit or test expectation changes.
- **Reflow:** Word documents with equations reflow. The linear text is ordinary text in the paragraph's inherited run font, with no italic or other styling of its own.
- **No silent drop:** every `oMath` with any text produces a run and a diagnostic.
- **Unsupported constructs:** an OMML element the helper doesn't know contributes its descendants' text in document order, never nothing.
- **Commits:** commit by path (`git commit -F <msgfile> -- <paths>`), never `-a`, never amend or force-push. Every commit message ends with:
  ```
  Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
  Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG
  ```

## Review Focus
1. **An equation inside a hyperlink, content control (`w:sdt`), or tracked insertion** should show. One inside a tracked deletion (`w:del`) should stay hidden, like deleted text. Tested in Task 2.
2. **An equation in a table cell** should show, because table cells go through `parseParagraph`. Tested in Task 2 through `parseDocx`.
3. **Hostile nesting** (thousands of nested fractions) must not overflow the stack or run unbounded. Tested in Task 1.
4. **An empty `m:oMath`** gives no run and no diagnostic, since nothing was lost. Tested in Task 1 and Task 2.
5. **A paragraph holding only a display equation** is centred, as in Word, by default. An explicit `m:oMathParaPr/m:jc` of `left` or `right` is honoured. A paragraph with an explicit `w:jc` keeps it. Tested in Task 2.

---

### Task 1: `ommlLinearText`

**Files:**
- Create: `src/docx/math-text.ts`
- Test: `tests/docx-omml-linear-text.test.ts` (new)

**Interfaces:**
- Consumes: `attrs`, `getChild`, `getChildren`, `orderedChildren`, `textOf`, `parseXml`, `XmlNode` from `src/core/xml.ts`. Element names arrive prefix-stripped (`m:f` → `f`, `m:t` → `t`, `w:t` → `t`).
- Produces: `export function ommlLinearText(node: XmlNode): string`. It takes an `oMath` or `oMathPara` node and returns its linear text, `''` when it has none. It also exports `export const OMML_TEXT_DEPTH_LIMIT = 64`.

**Rules** (UnicodeMath-like, written once here). In the table, `X(a)` means the linear text of the child element `a`. A child that is a single run, or a single character, is not wrapped in parentheses; anything longer is wrapped `( … )`.

| Element | Output |
|---|---|
| `r` (math run or embedded `w:r`) | the concatenated text of its `t` children; `tab` → `\t` |
| `f` | `X(num)/X(den)`. `fPr/type val="lin"` gives the same. `noBar` gives `X(num)¦X(den)` |
| `sSup` / `sSub` / `sSubSup` | `X(e)^X(sup)` / `X(e)_X(sub)` / `X(e)_X(sub)^X(sup)` |
| `sPre` | `_X(sub)^X(sup)X(e)` |
| `rad` | `√X(e)`. With a non-empty `deg`: `√(X(deg)&X(e))` |
| `d` (delimiter) | `begChr` (default `(`) + the `e` children joined by `sepChr` (default `|`) + `endChr` (default `)`). An empty `val` means no character |
| `nary` | `chr` (default `∫`) + `_X(sub)` if sub is non-empty + `^X(sup)` if sup is non-empty + a space + `X(e)` |
| `func` | `X(fName)` + a space + `X(e)` |
| `acc` | `X(e)` + `chr` (default U+0302) |
| `bar` | `X(e)` + U+0305 (`pos="bot"`: U+0332) |
| `groupChr` | `chr` (default U+23DF) + `X(e)` |
| `limLow` / `limUpp` | `X(e)┬X(lim)` / `X(e)┴X(lim)` |
| `m` (matrix) | `■(` + rows joined by `@`, cells in a row joined by `&` + `)` |
| `eqArr` | `█(` + `e` children joined by `@` + `)` |
| `phant` | `X(e)`, or `''` when `phantPr/show val` is `0`/`off`/`false` |
| `box`, `borderBox`, and any other element | the concatenation of its children's output, in order; property elements (names ending in `Pr`) are skipped |
| `oMathPara` | its `oMath` children's output, joined by `\n` |

Past `OMML_TEXT_DEPTH_LIMIT` nesting levels, the helper returns `textOf`-style plain concatenation of all descendant `t` text, read iteratively without recursion. The result is never empty when text exists.

- [ ] **Step 1: Write the failing tests** in `tests/docx-omml-linear-text.test.ts`.
  - **Fixture:** each case parses `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">…</m:oMath>` with `parseXml`, takes the root element, and asserts `ommlLinearText(root)`.
  - **Cases (exact strings):**
    - `E=mc^2`: runs `E`, `=`, `m`, then `sSup` with e `c`, sup `2`.
    - `(a+b)/c`: `f` with `num` runs `a`, `+`, `b` and `den` run `c`.
    - `x_i^2`
    - `√(3&x)`
    - `[a,b]`, from `d` with `begChr [`, `endChr ]`, `sepChr ,` and `e` children `a`, `b`.
    - `∑_(i=1)^n i`
    - `sin x`
    - `■(1&0@0&1)`
    - `█(a@b)`
    - `''` for an empty `oMath`.
    - A `phant` with `show val="0"` contributes `''`.
    - An unknown element `m:foo` wrapping a run `z` gives `z`.
  - **Depth test:** 5,000 nested `f` elements, built as a string, with the innermost `num` holding `x`. The helper returns a string containing `x` without throwing, in under 200 ms.
- [ ] **Step 2: Run them to see them fail.** Run `bunx vitest run tests/docx-omml-linear-text.test.ts`. Expected: FAIL, because the module `src/docx/math-text` is not found.
- [ ] **Step 3: Implement `ommlLinearText`** in `src/docx/math-text.ts` per the table, using a recursive walk with a depth counter and the iterative fallback past the limit.
- [ ] **Step 4: Run the tests.** Same command. Expected: all pass.
- [ ] **Step 5: Commit** `src/docx/math-text.ts` and `tests/docx-omml-linear-text.test.ts`. Message: `feat(docx): linear text for OMML equations`.

### Task 2: Word paragraphs show equations as linear text, with a diagnostic

**Files:**
- Modify: `src/docx/types.ts:133`. Add `'unsupported-math'` to the paragraph diagnostic `kind` union.
- Modify: `src/docx/parse.ts`, in `parseParagraph`'s `walk` (around lines 413–460) and the paragraph alignment.
- Modify: `CHANGELOG.md`. Add one entry under `[Unreleased]` → `### Fixed`.
- Test: `tests/docx-omml-paragraph.test.ts` (new)

**Interfaces:**
- Consumes: `ommlLinearText`, from Task 1.
- Produces:
  - **Runs:** paragraph runs carry `text = ommlLinearText(node)` and inherit the paragraph's run defaults (`inherited`), plus `mathLinear: true` on `DocxTextRun`. That field is new and optional; stage 4 uses it to find these runs. Add it to `DocxTextRun` with a doc comment.
  - **Diagnostic:** `{ kind: 'unsupported-math', feature: 'OMML', message: 'Equation shown as linear text' }`, once per paragraph.

- [ ] **Step 1: Write the failing tests** in `tests/docx-omml-paragraph.test.ts`.
  - **Direct `parseParagraph` cases.** Parse a `<w:p>` snippet with `w` and `m` namespaces, then call `parseParagraph(root)`:
    - **Inline:** `<w:r><w:t>Area </w:t></w:r>` + `oMath` (`πr^2`) + `<w:r><w:t> m</w:t></w:r>`. The run texts are `['Area ', 'πr^2', ' m']`. The middle run has `mathLinear: true`. `diagnostics` contains exactly one `unsupported-math`/`OMML` entry.
    - **Display:** a `w:p` whose only content is `m:oMathPara` holding two `m:oMath` (`a=1`, `b=2`). The run texts join to `'a=1\nb=2'`, and `align` is `'center'`.
    - **Explicit alignment:** the same, with `<m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>`, gives `align` `'left'`. With `<w:pPr><w:jc w:val="right"/></w:pPr>` and no `m:jc`, it gives `'right'`.
    - **Wrappers:** `oMath` inside `w:hyperlink`, inside `w:sdt/w:sdtContent`, and inside `w:ins` each yield the text. Inside `w:del`, no run appears.
    - **Empty:** an empty `oMath` gives no run and no diagnostic.
  - **Whole-document cases** through `parseDocx(await OfficePackage.load(bytes))`:
    - `buildChartDocument('docx', [], { omml: true, heading: 'Before' })` (src/testdata/chart-gallery.ts). The first paragraph's runs read `Before` then `a+b`; the second paragraph's text is `E=mc^2`.
    - A table cell paragraph containing an `oMath` shows its text. Build it with `buildDocx` table specs, or a raw document part if the builder can't take raw XML; the builder's choice is recorded in the report.
- [ ] **Step 2: Run them to see them fail.** Run `bunx vitest run tests/docx-omml-paragraph.test.ts`. Expected: FAIL, with the equation text missing from the runs.
- [ ] **Step 3: Implement.** In `walk`:
  - `name === 'oMath' || name === 'oMathPara'`: compute `ommlLinearText(node)`. If it is non-empty, `addRun({ text, ...inherited, mathLinear: true })` and push the diagnostic, deduplicated like the existing `drop-cap` push.
  - **Display-only paragraphs:** a paragraph whose element children, ignoring `pPr`, are exactly one `oMathPara` takes its alignment as follows:
    - `oMathParaPr/jc val`: `left` → `'left'`, `right` → `'right'`, and `center` or `centerGroup` → `'center'`.
    - Otherwise, when `pPr` has no `jc`, it is `'center'`.
    - Otherwise it keeps `alignOf(pPr)`.
- [ ] **Step 4: Run the new tests and the Word suites.**
  - Run `bunx vitest run tests/docx-omml-paragraph.test.ts tests/docx-omml-linear-text.test.ts`. Expected: all pass.
  - Run `bunx vitest run tests/docx tests/charts-robustness.test.ts tests/drawing-content.test.ts tests/pptx-drawings.test.ts`. Expected: no new failures against main. Record the counts.
- [ ] **Step 5: Add the CHANGELOG entry** under `[Unreleased]` → `### Fixed`:

  > **Word equations no longer disappear.** An equation in a Word document used to be dropped without notice. It now shows as plain linear text in the paragraph's font (for example `E=mc^2`), and the paragraph records an `unsupported-math` diagnostic. Display equations are centred as in Word. Search, copy and screen readers include the text. Drawing equations properly is planned.

- [ ] **Step 6: Commit** `src/docx/types.ts`, `src/docx/parse.ts`, `tests/docx-omml-paragraph.test.ts` and `CHANGELOG.md`. Message: `fix(docx): show Word equations as linear text instead of dropping them`.

### Task 3: Runtime check in the viewer

**Files:**
- No source changes expected. Evidence goes under `.claude/evidence/<run>/`.

- [ ] **Step 1: Check the viewer.** Use the `runtime-verify` skill on the dev viewer with the Task 2 `buildChartDocument` file, saved as a `.docx`.
  - The paragraph shows `Before a+b`, and the next line shows `E=mc^2` centred.
  - Ctrl/⌘+F for `mc^2` finds it.
  - The console has no errors.
- [ ] **Step 2: Run the full gate.**
  - Run `~/.claude/trust-kit/hooks/stop-gate.sh --all`. Expected: "All checks passed."
  - Run the full client suite once: `bunx vitest run`. Expected: no failures beyond those also seen on main. Record the counts and name any pre-existing failures.
