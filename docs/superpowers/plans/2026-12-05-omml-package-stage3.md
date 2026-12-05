# `@officeview/omml` Stage 3: remaining constructs, document settings and display line breaking — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `layout` lays out every OMML construct the parser accepts: phantom, box, border box, group character, pre-scripts, matrix and equation array. These are added to the stage 2 set. `layout` also applies the `m:mathPr` settings that affect layout. Given an available width, it breaks long display equations at operators, as Word does. No construct refuses with `layout-unsupported` any more.

**Architecture:**
- **Same engine.** The stage 2 box model, part paths, `Ctx` and `Layout` are reused. Each construct is one function in its own file under `src/layout/`, dispatched from `Layout.node`.
- **One new draw item, `line`.** The border box's diagonal strikes need it. It is painted as a filled quadrilateral with `moveTo`/`lineTo`, so the painter still uses only plain path calls.
- **Line breaking works on a row's top-level atoms, not on the draw list.** `layout` computes break opportunities and fills lines greedily. Each line is placed as its own row. The result therefore stays one `MathBox` per line, with every number in the caller's units.

**Tech Stack:** TypeScript, Bun 1.4.5, vitest (node environment). For tests only: node-canvas for goldens, and the cached Chromium for the review sheet (`OMML_CHROMIUM`).

**Spec:** `docs/superpowers/specs/2026-12-02-omml-equations-design.md` (G2: break points; G3: coverage and `m:mathPr`; G4; Anti-goals; stage 3). Stage 2 plan `docs/superpowers/plans/2026-12-05-omml-package-stage2.md`, "Carried forward", binds here except where a ruling below says otherwise.

**Authorities:**
- **OMML semantics:** ECMA-376 Part 1 §22.1, as reproduced in Microsoft's Open XML SDK class remarks.
- **Word behaviour:** Word's deviations are in [MS-OI29500] §2.1.1643–2.1.1716. Where the two disagree, **Word's note wins**, because Word wrote the files.
- **Geometry:** the OpenType MATH constants, plus MathML Core where it has an equivalent: `mphantom`/`mpadded` for phantom and `mmultiscripts` for pre-scripts. `mtable` cells use `displaystyle=false`.

## Rulings made in this plan (the executor ledgers them as given)
1. **Retiring the stage 2 placeholder test.** `tests/layout-core.test.ts` has an `unsupported` map and an `it.each` asserting `layout-unsupported`. Each construct task deletes its own kind's row from that map. The task that removes the last row also deletes the then-empty `it.each`. This is the one exception to append-only, and stage 2's "Carried forward" allows it "only by ruling". If wrong, nothing is lost, because each task adds a test that its kind lays out.
2. **Lengths in twips or points need a unit.** `LayoutOptions.unitsPerPoint` (default 1) converts them to caller units: one twip is `unitsPerPoint / 20`. If wrong, stage 4 passes the right factor; the default only matters to callers who measure in points.
3. **Row spacing (`rSpRule`, `rSp`; the spec doesn't say whether it is a gap or a pitch):**
   - Rules 0, 1, 2 and 4 are "n lines", with n = 1, 1.5, 2, or `rSp / 2` for rule 4 (half-lines, per Word's note).
   - "n lines" means the gap between adjacent rows' boxes is `MathLeading + (n − 1) × em`, never below 0.
   - Rule 3 means the baseline-to-baseline distance is exactly `rSp` points; rows may overlap, like text set to "exactly".

   If wrong, matrix rows are a little looser or tighter than Word's, but the structure is unchanged.
4. **Column spacing:**
   - Each column is as wide as its widest cell, but at least `cSp` twips.
   - The gap between columns is 1, 1.5 or 2 em for `cGpRule` 0–2, `cGp` twips for rule 3, and `cGp × 0.5 em` for rule 4.
   - `em` is the matrix's own style size.
5. **`baseJc`:**
   - `center` centres the matrix (or array) on the math axis, as `mtable` does.
   - `top` puts the top row's baseline on the baseline, and `bottom` the bottom row's (Word: "uses baseline alignment").
6. **`plcHide` has no effect.** We never draw editing placeholders, so empty cells are always empty.
7. **`eqArr` alignment:**
   - A run with `aln` (or a box with `aln`) starts an alignment point. Each row is split at its alignment points into segments.
   - Segment columns alternate right- and left-aligned, starting right-aligned, like amsmath `align`: `x&=y` gives `x` right-aligned and `=y` left-aligned.
   - A row with no alignment point is centred over the array's width.
   - `maxDist` and `objDist` are not applied (Word applies `maxDist` only with alignment points and a container width). If wrong, distributed arrays look tight.
8. **Phantom (Word's note wins over the spec):**
   - `show=false` keeps the extents and draws nothing.
   - `zeroWid`, `zeroAsc` and `zeroDesc` zero that extent; the base is still drawn from the phantom's left edge.
   - `transp` on: the phantom's spacing edges are its content's first and last atom classes. Off: it spaces as `ord`.
9. **Box:**
   - A box is one atom (`ord`), like a TeX group, and nothing inside it breaks, so `noBreak` holds trivially.
   - `opEmu` makes it a `bin` atom and a break opportunity (Word: "treated as a binary operator").
   - `diff` gives it a thin space before it, via edges `{ left: 'op', right: 'ord' }`.
10. **Border box:**
    - The rule thickness is `OverbarRuleThickness`.
    - The padding between the base box and each rule's inner edge is `3 × OverbarRuleThickness` on all four sides (Chromium's `menclose` box). The padding stays even when a side is hidden.
    - `strikeH` is through the middle of the padded box's height. `strikeV` is through the middle of its width.
    - `strikeBLTR` and `strikeTLBR` run between the padded box's corners.
    - If wrong, the box is a little looser or tighter than Word's.
11. **Group character:**
    - The character stretches horizontally (`stretchGlyph(..., 'horizontal', base width)`).
    - It is at the base's size, separated from the base's ink by `StretchStackGapBelowMin` when below and `StretchStackGapAboveMin` when above.
    - `vertJc` names the element whose baseline is the group's baseline: the top element or the bottom one.
    - The parser's defaults (pos absent: `bot`; vertJc absent: `top`) put the base on the baseline with ⏟ under it.
12. **Pre-scripts:**
    - Shifts are exactly as for `sSubSup` on the same base (shared `scriptShifts`).
    - The scripts are right-aligned against the base. `SpaceAfterScript` goes before them, on the left.
    - Cut-in kerning mirrors stage 2 at the same two heights: the base's `topLeft`/`bottomLeft` corners plus the script's `bottomRight`/`topRight`, taking the smaller sum.
    - There is no italic correction.
13. **Settings that layout applies:**
    - **Justification:** `jc` is the tree's `jc`; if absent, `defJc`, but only when `dispDef` is on. With `dispDef` off, Word uses the paragraph settings, so `jc` stays undefined and the margins, `wrapIndent` and `wrapRight` are ignored.
    - **Breaking:** `brkBin`, `brkBinSub`, `lMargin`, `rMargin`, `wrapIndent` and `wrapRight` are used by line breaking.
    - **Ignored:** `preSp`, `postSp`, `interSp` and `intraSp` (Word ignores all four).
    - **`smallFrac` is a no-op:** Word applies it only to fractions nested in fractions in display. Our nested fractions are already at script size (MathML Core), which is what it asks for.
14. **Line breaking (OMML leaves automatic breaking unspecified):**
    - Only display equations break. Only top-level atoms of the equation row are candidates, so nothing breaks inside a structure, an n-ary or function argument, or a box.
    - **Opportunities:**
      - before every relation;
      - at every binary operator and every `opEmu` box, per `brkBin`: `before` starts the next line with the operator, `after` ends the line with it, and `repeat` does both;
      - with `repeat`, a minus follows `brkBinSub` (`--`, `-+`, `+-`: the first character ends the line, the second starts the next);
      - a manual `m:brk` on a run or box forces a break before it.
    - Greedy fill against `width − lMargin − rMargin`. If `lMargin + rMargin` leaves no positive width, `lMargin` is ignored (Word's note). An atom wider than the line stays on its own line and overflows; this never loops.
    - **Placement:**
      - The first line starts at `lMargin`.
      - Continuation lines start at `lMargin + wrapIndent`, or end at `width − rMargin` when `wrapRight` is on (it wins over `wrapIndent`).
      - With a manual break that has `alnAt = k`, the continuation's start is under the k-th operator of the equation's first line (Word aligns to the first line). If there is no such operator, `wrapIndent` applies.
    - **Justification:** it applies to equations that did not break:
      - `left`: x = `lMargin`;
      - `right`: x = `width − rMargin − w`;
      - `center`: centred between the margins;
      - `centerGroup`: every unbroken line of the tree is left-aligned at one x, chosen so that the widest is centred.

    If wrong, long equations break at different operators than Word's, but nothing overlaps.

## Global Constraints
- **Stage 1 and 2 package rules carry over:**
  - no runtime dependencies;
  - `src/` imports only relative paths;
  - `lib: ["ES2020"]`, `types: []`;
  - `private: true`;
  - never throw: bad input refuses.
- **No officeview changes.** Nothing outside `packages/omml` changes except this plan file.
- **Existing tests are append-only, except ruling 1.** No limit, timeout or existing golden changes. New tests go in new files, and new layout cases are appended to `tests/fixtures/layout-cases.ts`, so the existing snapshots and goldens must stay byte-identical.
- **No wall-clock assertions.** Work is bounded by `LAYOUT_LIMITS` in counted units, and every new construct `spend`s per cell, row and segment it places.
- **Coordinates, style scale and ink extents** are as in stage 2. `em` means `fontSize × styleScale`.
- **Tests:**
  - suite: `bun run test:omml` (repo root);
  - typecheck: `bun run typecheck:omml`;
  - goldens: `bun run test:omml:golden` (local only);
  - review sheet: `OMML_CHROMIUM=<cached headless shell> bun packages/omml/scripts/review-sheet.ts <dir>`.
- **Commits:** by path (`git commit -F <msgfile> -- <paths>`), never `-a`, amend or force-push. The message ends with:
  ```
  Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
  Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG
  ```

## Review Focus
1. **A matrix at the parse limits lays out with finite numbers, within `LAYOUT_LIMITS`.** The limits are 100 rows × 25 columns (2,500 cells), or 25 × 100. An `eqArr` of 1,000 rows does too. Test in Task 6 and Task 7.
2. **A `width` narrower than any single atom never loops.** Each atom is placed exactly once (`repeat` operators twice), and lines overflow instead. The same holds for `width` 0 after margins. Test in Task 8.
3. **Empty contents:** an empty phantom, box or border box base, an empty matrix cell, an `eqArr` row with no content and a group character over an empty base all lay out without `NaN`. The border box still draws its rules around a zero-size base. Test in Tasks 2, 3, 4 and 6.
4. **Bad option values refuse with `invalid-option`:** `unitsPerPoint` or `width` of 0, negative, `NaN` or `Infinity`, or a `settings` value outside its domain. Test in Task 1.
5. **Swapped structure fails a test:** transposed matrix cells, a swapped pre-sub and pre-sup, a group character on the wrong side, or a wrong `vertJc` baseline each fail a structural `parts` test. Test in Tasks 4, 5 and 6.

---

### Task 1: Options, settings and justification

**Files:**
- Modify:
  - `packages/omml/src/layout/types.ts`
  - `packages/omml/src/layout/layout.ts` (`readOptions`, `layout`)
  - `packages/omml/src/layout/style.ts` (`Ctx` gains `twips(n)`)
- Test: `packages/omml/tests/layout-settings.test.ts`

**Interfaces:**
- **Produces:**
  - `LayoutOptions.unitsPerPoint?: number` and `LayoutOptions.width?: number`.
  - `MathBox.equation: number`: the index of the equation the line belongs to.
  - `MathBox.x?: number`: the line's left edge within `width`, set only when `width` is given.
  - `MathBox.breaks?: number[]`: set in Task 8.
  - `Ctx.twips(n: number): number` returns caller units, and `Ctx.settings` is the full checked `MathSettings`.
- **Validation:** `readOptions` checks every `MathSettings` field against its domain, not just `intLim` and `naryLim`. That means the enums, booleans, finite numbers and string `mathFont`. Any violation refuses `invalid-option`, naming the field.

- [ ] **Step 1: Write the failing tests:**
  - `it('unitsPerPoint and width must be finite and positive')`: 0, -1, `NaN` and `Infinity` refuse `invalid-option` (Review Focus 4).
  - `it('every settings field is checked against its domain')`: `{ ...DEFAULT_MATH_SETTINGS, brkBin: 'sideways' }` refuses; so do `wrapIndent: NaN` and `dispDef: 'yes'`.
  - `it('jc: the tree jc wins; absent jc takes defJc when dispDef is on, and stays undefined when it is off')`.
  - `it('lines carry their equation index')`: an `oMathPara` with 3 equations gives `equation` 0, 1, 2.
  - `it('with a width, an unbroken line is placed by jc')`, covering `left`, `right`, `center` and `centerGroup`, with `lMargin`/`rMargin` of 1440 twips at `unitsPerPoint: 1` (72 caller units).
- [ ] **Step 2:** Run `bun run test:omml tests/layout-settings.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run the new file, then the whole suite. Expected: PASS, with every existing test unchanged.
- [ ] **Step 5:** Commit.

### Task 2: Phantom and box

**Files:**
- Create: `packages/omml/src/layout/group.ts`, with `phantom(engine, node, style): Box` and `boxed(engine, node, style): Box`.
- Modify:
  - `packages/omml/src/layout/layout.ts`: add the `node` dispatch.
  - `packages/omml/tests/layout-core.test.ts`: delete the `phant` and `box` rows (ruling 1).
- Test: `packages/omml/tests/layout-group.test.ts`

**Interfaces:**
- **Phantom:** ruling 8.
- **Box:** ruling 9.
- **Parts:** `<i>:phant.base` and `<i>:box.base`.

- [ ] **Step 1: Write the failing tests:**
  - `it('phant and box lay out')`.
  - `it('a hidden phantom keeps its extents and draws nothing')`: `show=0` over `x+y` has the same width, ascent and descent as `x+y`, and 0 items.
  - `it('zeroWid, zeroAsc, zeroDesc zero only that extent and still draw')`.
  - `it('transp: a phantom holding + spaces like +; without transp it spaces as ord')`.
  - `it('a box is one ordinary atom: a+ inside a box gets no space before the next atom')`.
  - `it('opEmu makes the box a binary operator: medium space on both sides')`.
  - `it('diff puts a thin space before the box')`: `f` then a `diff` box `dx`, with a gap of 3 mu.
  - `it('an empty phantom or box base is zero size')` (Review Focus 3).
- [ ] **Steps 2–5**, as in Task 1.

### Task 3: Border box and the `line` draw item

**Files:**
- Create: `packages/omml/src/layout/border.ts` (`borderBox(engine, node, style): Box`).
- Modify:
  - `layout/types.ts`: add `DrawItem` `| { kind: 'line'; x1: number; y1: number; x2: number; y2: number; w: number }` (centreline, thickness `w`).
  - `src/draw.ts`: paint `line` as the quadrilateral offset ±w/2 along the normal, with `beginPath`, `moveTo`, `lineTo` ×3, `closePath` and `fill`.
  - `layout.ts`: `flatten` and `finiteBox` handle `line`.
  - `layout-core.test.ts`: delete the `borderBox` row.
- Test: `packages/omml/tests/layout-border.test.ts`

**Interfaces:**
- **Geometry:** ruling 10.
- **Draws:** each side is a `rule` item. Strikes: `strikeH` and `strikeV` are `rule` items; `strikeBLTR` and `strikeTLBR` are `line` items.
- **Parts:** `<i>:borderBox.base`. Decoration parts are named `rule.top|bot|left|right` and `strike.h|v|bltr|tlbr`.

- [ ] **Step 1: Write the failing tests:**
  - `it('borderBox lays out')`.
  - `it('four rules frame the base with 3 × OverbarRuleThickness padding')`: each rule's position is asserted against the base part.
  - `it('hide flags drop that side and keep the padding')`.
  - `it('strikes: H through the vertical middle, V through the horizontal middle, BLTR from bottom-left to top-right')`.
  - `it('draw paints a line item as one filled quadrilateral')`: uses the recording context from `tests/helpers/recording-ctx.ts`, and asserts the call sequence and the four corners.
  - `it('an empty base still gets a frame')` (Review Focus 3).
- [ ] **Steps 2–5.**

### Task 4: Group character

**Files:**
- Create: `packages/omml/src/layout/group-char.ts` (`groupChar(engine, node, style): Box`).
- Modify: `layout.ts` (dispatch); `layout-core.test.ts`: delete the `groupChr` row.
- Test: `packages/omml/tests/layout-group-char.test.ts`

**Interfaces:**
- **Geometry:** ruling 11.
- **Parts:** `<i>:groupChr.base` plus decoration `chr`.
- **Empty `chr` (`''`):** the result is the base alone, as stage 2's accent does.

- [ ] **Step 1: Write the failing tests:**
  - `it('the default group character is ⏟ under the base, which sits on the baseline')`.
  - `it('pos=top puts the character above, separated by at least StretchStackGapAboveMin')`.
  - `it('vertJc names the element on the baseline')`: `pos=bot` with `vertJc=bot` puts the character's baseline at 0 and raises the base (Review Focus 5).
  - `it('the character stretches to cover a wide base')`: over `abcdef` the character's ink width is at least 0.9 × the base width, via a variant or an assembly.
  - `it('an empty base or empty chr lays out without NaN')` (Review Focus 3).
- [ ] **Steps 2–5.**

### Task 5: Pre-scripts

**Files:**
- Modify:
  - `packages/omml/src/layout/scripts.ts`: extract `scriptShifts(ctx, base, sub, sup, style): { subShift: number; supShift: number }` from `placeScripts`, unchanged in behaviour, and add `preScripts(engine, node, style): Box`.
  - `layout.ts` (dispatch); `layout-core.test.ts`: delete the `sPre` row.
- Test: `packages/omml/tests/layout-prescripts.test.ts`

**Interfaces:**
- **Geometry:** ruling 12.
- **Parts:** `<i>:sPre.sub`, `.sup` and `.base`.

- [ ] **Step 1: Write the failing tests:**
  - `it('pre-scripts sit left of the base: sup above, sub below')`.
  - `it('swapping sub and sup in the tree swaps their vertical order')` (Review Focus 5).
  - `it('shifts equal sSubSup on the same base')`: `ₐᵇX` sub and sup y equal the sub and sup y of `Xₐᵇ`.
  - `it('the scripts are right-aligned against the base and SpaceAfterScript precedes them')`.
  - `it('placeScripts is unchanged')`: the existing snapshots stay identical, and the suite passes.
- [ ] **Steps 2–5.**

### Task 6: Matrix

**Files:**
- Create: `packages/omml/src/layout/table.ts`, with `matrix(engine, node, style): Box` and the shared helpers `rowGaps(ctx, rule, value, style, rows)` and `alignBase(ctx, box, baseJc, rowBaselines, style)`. Task 7 reuses them.
- Modify: `layout.ts` (dispatch); `layout-core.test.ts`: delete the `m` row.
- Test: `packages/omml/tests/layout-matrix.test.ts`

**Interfaces:**
- **Geometry:** rulings 3–6.
- **Cell style:** `{ level: style.level, display: false, cramped: style.cramped }`.
- **Columns:** each `columns` entry covers `count` columns; columns past the list are `center`.
- **Rows:** each row is as tall as its tallest cell, and every cell in a row shares the row's baseline.
- **Parts:** `<i>:m.r<row>c<col>` (0-based).
- **Work:** `spend(rows × columns)` before laying out any cell.

- [ ] **Step 1: Write the failing tests:**
  - `it('m lays out; a 2×2 matrix puts r0c0 left of r0c1 and above r1c0')` (Review Focus 5: transposition fails).
  - `it('mcJc left/center/right align a narrow cell in a wide column')`.
  - `it('column gap: rules 0, 1, 2 give 1, 1.5, 2 em; rule 3 gives cGp twips; rule 4 gives cGp half-ems')`.
  - `it('cSp is a minimum column width')`.
  - `it('row gap: rule 0 is MathLeading; rule 2 adds 1 em; rule 3 puts baselines rSp points apart')`.
  - `it('baseJc center centres on the axis; top and bottom put that row on the baseline')`.
  - `it('empty cells are zero size and keep the grid')` (Review Focus 3).
  - `it('a 100 × 25 matrix and a 25 × 100 matrix lay out within LAYOUT_LIMITS')` (Review Focus 1).
- [ ] **Steps 2–5.**

### Task 7: Equation array

**Files:**
- Modify: `packages/omml/src/layout/table.ts` (`equationArray(engine, node, style): Box`); `layout.ts` (dispatch).
- Modify: `layout-core.test.ts`: delete the `eqArr` row, the now-empty `unsupported` map and its `it.each` (ruling 1).
- Test: `packages/omml/tests/layout-eqarr.test.ts`

**Interfaces:**
- **Geometry:** rulings 3, 5 and 7.
- **Alignment points:** `Layout.atoms` marks an atom as an alignment point when its run has `style.aln`, or it is a box with `aln`. The marker is on the first atom of that run, carried on `Atom`.
- **Rows:** each row is laid out as a row of atoms and split at its alignment points, with spacing computed across the whole row before splitting.
- **Parts:** `<i>:eqArr.r<row>`.

- [ ] **Step 1: Write the failing tests:**
  - `it('eqArr lays out; rows stack top to bottom')`.
  - `it('rows align at their first alignment point: the = signs share an x')`, using `x&=1` and `xyz&=2` in OMML (`aln` on the `=` run).
  - `it('two alignment points: the third segment is left-aligned at a common x')`.
  - `it('a row without alignment points is centred')`.
  - `it('row spacing follows rSpRule as for matrices')`.
  - `it('1,000 rows lay out within LAYOUT_LIMITS')` (Review Focus 1).
  - `it('no construct refuses layout-unsupported any more')`: every kind in `MathNode` lays out, via one case per kind.
- [ ] **Steps 2–5.**

### Task 8: Display line breaking

**Files:**
- Create: `packages/omml/src/layout/breaking.ts`, with `breakOpportunities(atoms, settings): Opportunity[]` and `fillLines(atoms, opportunities, width): number[][]`.
- Modify: `layout.ts`. `layout()` keeps the top-level atoms of each display equation, sets `MathBox.breaks` (the x of each opportunity), and when `width` is given places each filled line as its own row, by ruling 14.
- Test: `packages/omml/tests/layout-breaking.test.ts`

**Interfaces:**
- **`Atom`** gains `top: boolean` (true only for atoms of the equation row itself) and `brk?: { alnAt?: number }`, both from `Layout.atoms`.
- **`Opportunity`** is `{ index: number; kind: 'before' | 'after' | 'repeat'; minus: boolean }`: a break before atom `index`, or after it.
- **Lines:** `MathLayout.lines` holds one `MathBox` per output line; `equation` says which equation each belongs to. Without `width`, or inline, the output is exactly as in Task 1: one line per equation.

- [ ] **Step 1: Write the failing tests:**
  - `it('breaks lists the x of each opportunity on display lines and is absent inline')`.
  - `it('brkBin before: the operator starts the next line')`, `('after: it ends the line')`, and `('repeat: it ends the line and starts the next')`.
  - `it('brkBinSub -+ ends the line with − and starts the next with +')`.
  - `it('relations always break before')`.
  - `it('nothing breaks inside a fraction, an n-ary argument or a box')`.
  - `it('continuation lines start at lMargin + wrapIndent; wrapRight right-aligns them')`.
  - `it('a manual m:brk breaks there; alnAt aligns the continuation under that operator of the first line')`.
  - `it('a width narrower than any atom places each atom once and terminates')`, also with `lMargin + rMargin > width` (Review Focus 2).
  - `it('without width, or inline, nothing changes')`: an equation is still one line.
- [ ] **Steps 2–5.**

### Task 9: Cases, snapshots, `toMathML`, review sheet

**Files:**
- Modify:
  - `packages/omml/tests/fixtures/layout-cases.ts`: append the cases;
  - `tests/helpers/mathml.ts`: add the stage 3 kinds;
  - `scripts/review-sheet.ts`: optional `--width` rows for broken equations.
- Test: `packages/omml/tests/layout-snapshots.test.ts` (unchanged; new snapshots are written for the new cases only).

**Interfaces:**
- **Cases (appended):**
  - `phant-hidden`, `phant-zero-wid`;
  - `box-opemu`, `box-diff`;
  - `border-box`, `border-box-strikes`;
  - `groupchr-under`, `groupchr-over-top`;
  - `spre`;
  - `matrix-2x2`, `matrix-3x3-left`, `matrix-paren` (a matrix in a `d`), `matrix-cases` (`d` with `{` and an empty `endChr` around a 2-column matrix);
  - `eqarr-aligned`;
  - `break-display`: a long sum laid out with `width`. A case may carry `width?: number`, and the snapshot and golden runners pass it through.
- **`toMathML`:**
  - `m` → `mtable`/`mtr`/`mtd`, with `columnalign`;
  - `eqArr` → `mtable` with right/left alternating columns;
  - `sPre` → `mmultiscripts` with `mprescripts`;
  - `groupChr` → `munder`/`mover` with a stretchy `mo`;
  - `phant` → `mphantom` when hidden, `mpadded` for the zero flags;
  - `borderBox` → `mrow` with a CSS border, since `menclose` isn't in MathML Core; strikes are left out and noted on the sheet;
  - `box` → `mrow`.

- [ ] **Step 1:** Append the cases and run the suite. Expected: new snapshots are written only for the appended cases, and the existing snapshot entries are byte-identical (`git diff --numstat` shows additions only).
- [ ] **Step 2:** Extend `toMathML`, then generate the review sheet and read it yourself.
- [ ] **Step 3:** Send the sheet to codex (herdr pane w9:p3) for a review from another model family. Fix every Important finding test-first, regenerate the sheet and read it again.
- [ ] **Step 4:** Commit.

### Task 10: Goldens for the new cases

**Files:** `packages/omml/tests/goldens/<new case>.png` only.

- [ ] **Step 1:** Run `bun run test:omml:golden`. Expected: FAIL for exactly the new cases ("no golden").
- [ ] **Step 2:** Record with `OMML_GOLDEN=record bunx vitest run --config packages/omml/vitest.config.ts tests/golden.test.ts`. Then check `git status`: only the new PNGs are added, and no existing golden is modified.
- [ ] **Step 3:** Run the goldens again. Expected: all pass.
- [ ] **Step 4:** Commit.

## Carried forward (stage 4 plans against these)
- **`MathLayout` shape:** one `MathBox` per output line, with `equation`, and with `x` and `breaks` as above. officeview's paragraph layout places lines at `x` within its own column width, passing `width` and `unitsPerPoint`.
- **Settings ignored here:** `preSp`, `postSp`, `interSp` and `intraSp` (Word ignores them), `dispDef` off (paragraph settings decide), and `aln` in `oMathPara` lines outside an `eqArr`.
- **Not in stage 3:** `maxDist`/`objDist` distribution, and the run's own font for embedded Word runs (stage 2 ruling 2).
