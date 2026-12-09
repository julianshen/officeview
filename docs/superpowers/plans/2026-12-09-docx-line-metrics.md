# Word line heights from font metrics — implementation plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Lay out Word lines at the height and baseline Word uses, from each font's `hhea` metrics, instead of a flat 1.35 × size.

**Architecture:** A new `src/docx/line-metrics.ts` turns a run style into `{ ascent, descent, gap }` px from a table generated from the font files (canvas `fontBoundingBox` for unknown fonts, today's 1.35 split when there is neither). `flowParagraph` in `src/docx/layout.ts` sizes each line from the runs on it, applies the spacing rule, and records the baseline on every line; the painter reads that baseline. Word's own placement of extra space (`auto` multiples, `atLeast`) is measured first and committed as a fixture that the final test checks against.

**Tech Stack:** TypeScript, vitest (node environment, `canvas` package), Word 16.115 for Mac driven by AppleScript, PDFKit rasteriser from `.worktrees/omml-word-compare/compare-tmp`.

**Spec:** `docs/superpowers/specs/2026-12-09-docx-line-metrics-design.md` (approved 2026-12-09).

## Global Constraints

- Line height = `(hhea ascender + |descender| + lineGap) / unitsPerEm × size`; baseline = `(lineGap + ascender) / unitsPerEm × size` below the line top.
- No per-document heuristics or fudge factors: every number in the table is read from a font file.
- `exact` line spacing keeps today's height **and** today's baseline (`size × 1.35 × 0.8` px below the top, the painter's current rule).
- Unknown font with no canvas `fontBoundingBoxAscent` (node-canvas has none): ascent `size × 1.08` px, descent `size × 0.72` px, gap 0, i.e. today's `1.35 × size` pt, so headless output for unknown fonts doesn't change.
- Verification tolerance: pitch and first baseline within **0.3 pt** of Word.
- Out of scope: `w:docGrid`/`linePitch`, character widths, PowerPoint/Excel text, vertical cell text (`localMetrics` near `src/docx/layout.ts:2265`), highlight rectangles (`src/docx/drawing.ts:237`).
- Repo rules: work in worktree `.worktrees/docx-line-metrics` on `feature/docx-line-metrics`. Commit by path (`git commit -F msg -- <paths>`). No `git stash`, `commit -a`, amend or force-push. Existing test files are append-only. **No changed expectation or golden is re-recorded without the owner's approval** (Task 5). Checks: `~/.claude/trust-kit/hooks/stop-gate.sh --all`, `npx tsc --noEmit`, `bun run typecheck:omml`.

## Review Focus

1. **A docx naming a CJK font by its localised name** (`新細明體`, `ＭＳ 明朝`, `微軟正黑體`) should get that font's metrics, not the fallback. Test in Task 2.
2. **Family names in odd case or with stray spaces** (`times new roman`, ` Calibri `) should resolve. Test in Task 2.
3. **An empty family string** (docx with no `docDefaults` font) should take the fallback without throwing. Test in Task 2.
4. **A superscript run on a line** (drawn at 0.7 × size) must not make the line shorter or taller than the same line without it, when the base run is the largest. Test in Task 3.
5. **A line holding only an inline picture** keeps today's height (picture box only, no text metrics added). Test in Task 3.

---

### Task 1: Capture Word's line placement (controller runs this; needs Word on this Mac)

**Files:**
- Create: `tests/fixtures/word-line-metrics/docs.ts` (the case documents, shared by the capture and the test)
- Create: `scripts/word-line-metrics/capture.ts` (writes each case's .docx, then the measured JSON from rasterised PDFs)
- Create: `tests/fixtures/word-line-metrics/measurements.json`

**Interfaces:**
- Produces: `export interface LineCase { name: string; font: string; sizePt: number; rule: 'auto' | 'atLeast' | 'exact'; line: number; documentXml: string }` and `export const LINE_CASES: LineCase[]` in `docs.ts`. In `measurements.json`: `{ word: '16.115 (Mac)', date: '2026-12-…', dpi: 720, cases: Array<{ name, pitchPt, firstBaselinePt }> }`, where `firstBaselinePt` is measured from the page's top margin.
- Produces for Task 3: two measured fractions, **auto extra above** and **atLeast extra above** (0 = all extra below the text, 1 = all above), written into the JSON as `autoExtraAbove` and `atLeastExtraAbove`.

Cases, each one page with a four-line paragraph starting at the top margin (720 twips):
- `single-<font>` for Times New Roman, Arial, Calibri, Cambria, Georgia, Aptos, Courier New: 12 pt, `auto` 240.
- `auto-115`, `auto-150`, `auto-200`: Calibri 12 pt, `auto` 276 / 360 / 480.
- `atleast-low` (Calibri 12, `atLeast` 200: below single) and `atleast-high` (Calibri 12, `atLeast` 480).
- `mixed`: one line with Times New Roman 12 and a Calibri 12 word, then three lines of Times New Roman.
- `empty-mark`: a Times New Roman 12 line, an empty paragraph whose mark is Calibri 20, another Times New Roman line; record the pitch across the empty paragraph.

- [ ] **Step 1:** Write `docs.ts` and `capture.ts`. Reuse the docx skeleton from `compare-tmp/gen-lh.ts` and the band finder from `compare-tmp/bands.ts`. Baseline = bottom of the `H` ink band.
- [ ] **Step 2:** Screenshot first to check the owner isn't typing. Open each .docx in Word, export to PDF (`save as d file name … file format format PDF` inside `with timeout`), close without saving, rasterise at 720 dpi with `compare-tmp/raster`.
- [ ] **Step 3:** Run `bun scripts/word-line-metrics/capture.ts measure`. Expected: `single-*` pitches agree with the spec table within 0.4%, e.g. Times New Roman 13.80 pt and Calibri 14.65 pt.
- [ ] **Step 4:** Derive the fractions. auto: `(firstBaseline(auto-200) − firstBaseline(single-calibri)) / (pitch(auto-200) − pitch(single-calibri))`, cross-checked with `auto-150`. atLeast: the same from `atleast-high`. Write both into the JSON. If `auto-200`'s pitch is not 2 × single within 0.3 pt, stop and report it, because the spec's "multiplies the single height" rule would be wrong.
- [ ] **Step 5:** Commit `docs.ts`, `capture.ts` and `measurements.json` by path.

### Task 2: Font line metrics table and lookup

**Files:**
- Create: `scripts/font-line-metrics.ts` (font reader and table generator)
- Create: `src/docx/font-line-metrics.data.ts` (generated; header says so and names the script)
- Create: `src/docx/line-metrics.ts`
- Modify: `src/docx/layout.ts`. Add the optional `fontBox` to `MeasureFn` (line 33), and implement it in `createMeasurer` (line 192).
- Test: `tests/docx-line-metrics-table.test.ts`

**Interfaces:**
- Produces:
  - `export interface FontLineMetrics { upm: number; ascender: number; descender: number; lineGap: number; file: string; version: string }`, with `descender` positive.
  - `export const FONT_LINE_METRICS: Readonly<Record<string, FontLineMetrics>>`, keyed by lower-cased, trimmed family name.
  - `export interface LineMetricsPx { ascent: number; descent: number; gap: number }`
  - `export function lineMetrics(style: RunStyle, measure?: MeasureFn): LineMetricsPx`
  - `export function singleLineHeightPx(style: RunStyle, measure?: MeasureFn): number`, which is `ascent + descent + gap`.
  - On `MeasureFn`: `fontBox?: (style: RunStyle) => { ascent: number; descent: number } | undefined`. It returns `undefined` when canvas has no `fontBoundingBoxAscent`, and caches by font string.
- Lookup order: table → `measure.fontBox` (gap 0) → the 1.35 fallback in Global Constraints. Every face uses its regular-face metrics; bold and italic are not keyed separately.

Script: `bun scripts/font-line-metrics.ts <dir>...` reads every `.ttf`, `.otf` and `.ttc` (every face of a collection). It keeps regular faces (OS/2 `fsSelection` bit 6, or subfamily "Regular") whose family appears in the spec's list. It reads `head.unitsPerEm`, the `hhea` ascender, descender and lineGap, and the `name` table's version (ID 5). The face is keyed under **every** family name it carries (IDs 1 and 16, all platforms and languages), so localised CJK names resolve. Directories to run on: `/Applications/Microsoft Word.app/Contents/Resources/DFonts`, `/System/Library/Fonts/Supplemental`, `/Library/Fonts`. Families with no file (Segoe UI today) are left out and listed in the script's output.

- [ ] **Step 1: Write the failing tests**

```ts
const s = (fontFamily: string, fontSizePt = 12) => ({ fontFamily, fontSizePt, bold: false, italic: false })
it('Times New Roman 12 pt from hhea (2048 upm, 1825/443/87)', () => {
  const m = lineMetrics(s('Times New Roman'))
  expect(m.ascent).toBeCloseTo(1825 / 2048 * 16, 4); expect(m.descent).toBeCloseTo(443 / 2048 * 16, 4); expect(m.gap).toBeCloseTo(87 / 2048 * 16, 4)
})
it('Calibri single line is 1.2207 × size', () => expect(singleLineHeightPx(s('Calibri', 11))).toBeCloseTo(2500 / 2048 * 11 * 4 / 3, 3))
it('case and spaces do not matter', () => expect(lineMetrics(s(' times new ROMAN '))).toEqual(lineMetrics(s('Times New Roman'))))
it('a localised CJK name resolves like its English name', () => expect(lineMetrics(s('新細明體'))).toEqual(lineMetrics(s('PMingLiU'))))
it('unknown font, canvas font box: that box, no gap', () => {
  const measure = Object.assign(() => 0, { fontBox: () => ({ ascent: 11, descent: 3 }) })
  expect(lineMetrics(s('NoSuchFont'), measure)).toEqual({ ascent: 11, descent: 3, gap: 0 })
})
it('unknown or empty font, no canvas box: today\'s 1.35 split', () => {
  for (const f of ['NoSuchFont', '']) expect(lineMetrics(s(f))).toEqual({ ascent: 12 * 1.08, descent: 12 * 0.72, gap: 0 })
})
it('every table entry is a sane font', () => {
  for (const m of Object.values(FONT_LINE_METRICS)) { const r = (m.ascender + m.descender + m.lineGap) / m.upm; expect(r).toBeGreaterThan(0.9); expect(r).toBeLessThan(1.6) }
})
```

Check the Times New Roman and Calibri numbers against the generated table before relying on them: they come from `compare-tmp/hhea.ts`.

- [ ] **Step 2:** `bunx vitest run tests/docx-line-metrics-table.test.ts`. Expected: FAIL, because the module is missing.
- [ ] **Step 3:** Write the script and run it over the three directories. Write `line-metrics.ts`, plus `fontBox` in `createMeasurer`.
- [ ] **Step 4:** Run the same test. Expected: PASS. `npx tsc --noEmit` is clean.
- [ ] **Step 5:** Commit the four files plus `layout.ts` by path.

### Task 3: Per-line heights, spacing rules and baselines in layout

**Files:**
- Modify: `src/docx/layout.ts`. The changes:
  - Replace `lineHeightEstimate` (≈430) and `paragraphLineHeight` (≈477).
  - Change `flush` (≈485–597) and `pushSeg` (≈601).
  - Image `lineHeight` (≈712).
  - The painter baseline (≈1396).
  - Remove the per-paragraph `atLeast` `y = max(...)` (≈588).
- Test: `tests/docx-line-metrics.test.ts` (new). Also `tests/docx-word-line-metrics-fixture.test.ts` (new), which checks layout against Task 1's JSON.

**Interfaces:**
- Consumes `lineMetrics` and `singleLineHeightPx` from Task 2, and `LINE_CASES` plus `measurements.json` from Task 1.
- Produces: every `LineBox` that `flowParagraph` emits has `baselinePx` set. Export `AUTO_EXTRA_ABOVE` and `AT_LEAST_EXTRA_ABOVE` from `line-metrics.ts`, holding Task 1's measured fractions with a comment that cites the fixture.

Rules in `flush`, for each line:
- `top = max over segs of (gap + ascent)`, `bottom = max of descent`, and `single = top + bottom`. A line with no segs uses `para.paragraphMark` merged over the defaults, unless it holds only pictures (see Review Focus 5).
- `auto`: `h = single × line/240` and `baseline = y + top + (h − single) × AUTO_EXTRA_ABOVE`.
- `atLeast`: `h = max(value, single)` and `baseline = y + top + (h − single) × AT_LEAST_EXTRA_ABOVE`.
- `exact`: unchanged height. `baseline = y + max(size) × 1.35 × 0.8`, today's rule.
- Pictures and equations: replace `size × LINE_HEIGHT_FACTOR × 0.8` / `(96/72 − 0.8)` with `top` / `bottom` from above. Keep the structure of the `holdsMath` growth as it is. The `paragraphLineHeight() * 0.9` floor goes.
- `pushSeg` and the image path stop computing a text height. `lineHeightEstimate` (float bands) becomes the paragraph's largest run `singleLineHeightPx × mult` in **px**; it is in pt today.
- Painter: `const baseline = line.baselinePx ?? line.yPx + max over segs of (lineMetrics.gap + ascent)`.

- [ ] **Step 1: Write the failing tests** in `tests/docx-line-metrics.test.ts`. Use the zip and measurer helpers from `tests/docx-omml-line-spacing.test.ts`; copy them, since that file is append-only. Calibri 12 single = `2500/2048 × 16` = 19.531 px.
  - `single Calibri line height is 19.531 px and baseline sits gap+ascent below the top`
  - `a 24 pt run on line 3 grows line 3 only` (lines 1–2 stay 19.531)
  - `mixed Times New Roman and Calibri on one line: max(gap+ascent) + max(descent)`
  - `auto 276/360/480 multiply the single height` (22.461 / 29.297 / 39.063 px), and the baseline follows `AUTO_EXTRA_ABOVE`
  - `atLeast 200 twips below single keeps single; atLeast 480 is 32 px` and the baseline follows `AT_LEAST_EXTRA_ABOVE`
  - `exact 360 is 24 px with today's baseline`
  - `unknown font keeps 1.35 × size` (12 pt → 21.6 px)
  - `empty paragraph takes its mark's font` (Calibri 20 mark → 32.552 px)
  - `superscript beside 12 pt Calibri leaves the line at 19.531 px` (Review Focus 4)
  - `a picture-only line is the picture's box` (Review Focus 5)
- [ ] **Step 2: Write the fixture test.** In `tests/docx-word-line-metrics-fixture.test.ts`, for every case in `measurements.json`, lay out `LINE_CASES[name]` and convert px to pt (× 0.75). Check that `lines[1].baselinePx − lines[0].baselinePx` is within 0.3 of `pitchPt`, and `lines[0].baselinePx − topMargin` within 0.3 of `firstBaselinePt`. For `empty-mark`, compare the pitch across the empty line instead.
- [ ] **Step 3:** `bunx vitest run tests/docx-line-metrics.test.ts tests/docx-word-line-metrics-fixture.test.ts`. Expected: FAIL; today's heights are 1.35 ×.
- [ ] **Step 4:** Implement the rules above.
- [ ] **Step 5:** Run the same two files. Expected: PASS. `npx tsc --noEmit` is clean.
- [ ] **Step 6:** Run the docx suites: `bunx vitest run tests/docx* tests/golden-omml-docx.test.ts tests/paged-* > $WS/task3-suite.txt`. Record in the report every failing test, with its old and new value. **Do not edit any existing expectation.** Those failures are Task 5's list.
- [ ] **Step 7:** Commit `layout.ts`, `line-metrics.ts` and the two new tests by path.

### Task 4: Other single-line minimums use the same metrics

**Files:**
- Modify: `src/docx/layout.ts`:
  - the header/footer `minimumBand` (≈970);
  - footnote and endnote `neededHeight` (≈1258, ≈1318);
  - the empty-cell `contentH` (≈2584);
  - the row minimum (≈2635).
  
  Each `defaults.fontSizePt × 1.35 × 96/72` becomes `singleLineHeightPx(defaultStyle, measure)`, where `defaultStyle` comes from `defaults` (not bold, not italic). The empty cell keeps its `× 0.5`. Remove `LINE_HEIGHT_FACTOR` once nothing reads it.
- Test: append to `tests/docx-line-metrics.test.ts`:
  - `a table row with one empty Calibri 11 paragraph and no height is one Calibri 11 line tall` (17.904 px, plus the cell's top and bottom margins as parsed);
  - `a header cannot squeeze the body below one default line` (header taller than the page minus 17.904 px leaves 17.904 px of body band).

- [ ] **Step 1:** Write both tests. **Step 2:** Run them. Expected: FAIL, because 1.35 × gives 19.8 px. **Step 3:** Implement. **Step 4:** Run them. Expected: PASS, and `grep -n LINE_HEIGHT_FACTOR src/docx/layout.ts` prints nothing. **Step 5:** Commit by path.

### Task 5: Owner-approved baselines, equation clearance, side-by-side evidence (controller)

- [ ] **Step 1:** Re-run the Task 3 Step 6 suites, plus the stream recorder and `bun run test:omml:golden`, on the finished branch. List every changed expectation and golden in one table: file, test, old value, new value, and why. Send the table to the owner and **wait for approval** before changing any of them.
- [ ] **Step 2:** Re-check `MATH_LINE_CLEARANCE_EM` against the Word capture in `.worktrees/omml-word-compare/compare-tmp` (`word.pdf` vs `render.ts` output). Report the measured equation-line heights. Change the constant only if the owner agrees and the change has a measured reason.
- [ ] **Step 3:** For the approved items, update the expectations. Each changed `expect` line gets a comment citing this plan. Re-record the goldens one at a time with `-t`. Then run the full suite and the three checks.
- [ ] **Step 4:** Build the side-by-side sheet (Word PDF vs officeview) for the Times New Roman equations page and a Calibri report-style page. Attach it to the PR through evidence-pr.
- [ ] **Step 5:** Commit by path.
