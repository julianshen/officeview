# `@officeview/omml` Stage 2: layout and painter for the core constructs — Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `layout(tree, options)` turns a `MathTree` into positioned boxes and a draw list using the font's MATH table, and `draw(ctx, box, x, baselineY)` paints that list as glyph outlines and rules. This stage covers runs, fractions, scripts, radicals, delimiters, n-ary operators, functions, accents, bars and lower/upper limits. Each construct is proved by structural assertions and draw-list snapshots in CI, plus PNG goldens on the developer Mac, recorded only after a MathML side-by-side review sheet has been reviewed.

**Architecture:**
- **Box tree, flattened at the end.** Layout works on internal boxes (`width`, `ascent`, `descent`, children with offsets, plus the last glyph for italic correction and kerning), all in font units times a per-style scale.
- **The public result is flat.** A `MathBox` holds a draw list and, on request, `parts`: path-named rectangles for each node and slot, so tests can say "the superscript sits above and right of its base".
- **The painter is font-outline only.** It uses no `fillText` and no `Path2D`, and takes a structural context type, so node-canvas and `OffscreenCanvas` both work.

**Tech Stack:** TypeScript, Bun 1.4.5, vitest (node environment). For tests only: `canvas` (node-canvas, already a root devDependency) for goldens, and `@playwright/test` Chromium for the review sheet.

**Spec:** `docs/superpowers/specs/2026-12-02-omml-equations-design.md` (G2, G4, G5, G8; Decided: how correctness is checked, server streaming; Anti-goals; stage 2). Stage 1 plan `docs/superpowers/plans/2026-12-04-omml-package-stage1.md`, "Carried forward", is binding here except where a ruling below says otherwise.

**Geometry authority:** the OpenType MATH specification, with constants named as in it, and the MathML Core layout algorithms for `mfrac`, `mroot`/`msqrt`, `msub`/`msup`/`msubsup`, `munder`/`mover`/`munderover`, and stretchy `mo`. OMML properties override them (spec G4). **Spacing authority:** TeX's inter-atom spacing (TeXbook ch. 18, Rule 20 table), which Word's math engine follows. MathML Core's operator dictionary is *not* used. The review sheet will therefore show deliberate spacing differences from Chromium inside scripts, where TeX drops the spacing.

## Rulings made in this plan (the executor ledgers them as given)
1. **`limLow`/`limUpp` move from stage 3 into stage 2.** They are the same under/over placement as n-ary `undOvr`, and the Word fixture's equation 6 (`lim┬(n→∞)` inside `m:func`) needs them. If wrong, stage 3 has two fewer constructs; nothing breaks.
2. **Embedded Word runs (`w:r`, `node.word` set) are drawn upright from the math font**, with no operator spacing (as `nor`). `word.font`, size and colour are ignored until stage 4, where officeview's text engine can host them. The spec says "in the run's font", which an outlines-only painter cannot honour. If wrong, such runs show in STIX instead of their font: a visible style difference, not wrong math.
3. **Absent `jc` with a non-default `defJc`** (codex, stage 1) is not decided here. `layout` returns `jc` as parsed, and stage 3 (`m:mathPr` layout) / stage 4 (paragraph placement) resolve it.
4. **Display versus inline:** `options.display` wins; otherwise it is `tree.kind === 'oMathPara'`. Stage 4 sets `display: true` for an `oMath` alone in its paragraph.
5. **Settings now:** `options.settings` (a `MathSettings`, default `DEFAULT_MATH_SETTINGS`) is read for `intLim` and `naryLim` only. Every other `m:mathPr` effect is stage 3.
6. **Missing glyphs refuse** (`missing-glyph`, with the code point in hex). The spec's anti-goal prefers falling back to a confident wrong drawing. Space characters are not missing: STIX maps U+0020, U+2000–U+200A and U+205F to empty glyphs with an advance, and those draw nothing.
7. **Constructs not yet laid out** (`sPre`, `box`, `borderBox`, `groupChr`, `m`, `eqArr`, `phant`) refuse with `layout-unsupported` (detail: the kind). Stage 3 replaces each refusal with a layout.

## Global Constraints
- **Package rules carry over from stage 1:**
  - no runtime dependencies;
  - `src/` imports only relative paths;
  - `lib: ["ES2020"]`, `types: []`;
  - `private: true`.
- **No officeview changes.** The only change outside `packages/omml` is the root `package.json` script `test:omml:golden` (Task 11).
- **Existing tests are append-only.** All stage 1 test files stay as they are; stage 2 tests go in new files. No limit, timeout or golden changes.
- **No wall-clock assertions** (`performance.now()` bounds) in new tests. Work bounds are asserted in counted units (draw items, assembly parts).
- **Never throw:** `layout` returns a `LayoutRefusal` on any bad tree, option or font data. `draw` never throws on a `MathBox` that `layout` returned.
- **Coordinates:** origin at the left end of the baseline, x right, y down (canvas), in the caller's units (`fontSize` is the em size in those units). A glyph item's `scale` maps font units to caller units: `fontSize × styleScale / unitsPerEm`.
- **Style scale:** script level 0 is 1, level 1 is `ScriptPercentScaleDown / 100`, and level 2 is `ScriptScriptPercentScaleDown / 100`. Levels never go past 2. Script levels 1 and 2 use `font.scriptVariant(glyph, level)`.
- **Glyph extents are ink:** ascent and descent come from `glyphBounds` (an empty glyph gives 0/0), and width comes from `advance`.
- **Tests:** `bun run test:omml`, typecheck `bun run typecheck:omml`. Goldens: `bun run test:omml:golden`, which runs locally only and is never in CI.
- **Commits:** by path (`git commit -F <msgfile> -- <paths>`), never `-a`, amend or force-push. The message ends with:
  ```
  Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>
  Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG
  ```

## Review Focus
1. **A glyph assembly whose extenders add no length** (fullAdvance ≤ minConnectorOverlap), or one needing more parts than the limit, refuses with `bad-assembly` or `layout-too-large`. It must not loop or allocate without bound. The test is in Task 3, using the hand-built MATH table helper.
2. **A `fontSize` that is 0, negative, `NaN` or `Infinity`, or a `font` that is not a loaded `MathFont`**, refuses with `invalid-option`. The test is in Task 1.
3. **Deeply nested structures at the parse limits** (64 nested fractions; 64 nested superscripts) lay out with finite numbers everywhere. Script level stays clamped at 2, and draw items stay within `LAYOUT_LIMITS.drawItems`. Tested in Task 4 and Task 5.
4. **Empty slots** (an empty numerator, `m:e` or degree, or a delimiter with no items) lay out as zero-size boxes, never as `NaN`. An empty `begChr`/`endChr` (`''`, as Word writes for one-sided delimiters) draws no glyph on that side. Tested in Task 4 and Task 7.
5. **A sub- and superscript swap, or a missing delimiter**, the spec's "confident wrong equation", fails a structural test for every construct that has more than one slot. Tested per construct through `parts`.

---

### Task 1: Box model, `layout` entry, runs, painter

**Files:**
- Create:
  - `packages/omml/src/layout/types.ts`
  - `packages/omml/src/layout/layout.ts`: entry, row and run layout, flattening
  - `packages/omml/src/layout/style.ts`: style, scale, constants
  - `packages/omml/src/draw.ts`
- Modify: `packages/omml/src/index.ts`
- Test: `packages/omml/tests/layout-core.test.ts`, `packages/omml/tests/helpers/layout.ts`, `packages/omml/tests/helpers/recording-ctx.ts`

**Interfaces:**
- Consumes: `MathTree`, `MathNode`, `MathRow`, `RunStyle` (tree.ts); `MathFont`, `loadFont` (font/font.ts); `MathSettings`, `DEFAULT_MATH_SETTINGS` (settings.ts).
- Produces (exported from `index.ts`):
  ```ts
  export type DrawItem =
    | { kind: 'glyph'; glyphId: number; x: number; y: number; scale: number }   // x, y: glyph origin (baseline), caller units
    | { kind: 'rule'; x: number; y: number; w: number; h: number }               // x, y: top-left
  export type LayoutPart = { path: string; x: number; y: number; width: number; ascent: number; descent: number } // y: baseline
  export type MathBox = { width: number; ascent: number; descent: number; items: DrawItem[]; font: MathFont; parts?: LayoutPart[] }
  export type MathLayout = { display: boolean; jc?: MathTree['jc']; lines: MathBox[] }   // one line per equation
  export type LayoutOptions = { font: MathFont; fontSize: number; display?: boolean; settings?: MathSettings; parts?: boolean }
  export type LayoutRefusal = { refused: true; reason: 'invalid-option' | 'layout-unsupported' | 'missing-glyph' | 'font-glyph' | 'bad-assembly' | 'layout-too-large'; detail: string }
  export const LAYOUT_LIMITS: { readonly drawItems: 100_000; readonly assemblyParts: 1_000 }
  export function layout(tree: MathTree, options: LayoutOptions): MathLayout | LayoutRefusal
  export interface MathCanvas { fillStyle: unknown; save(): void; restore(): void; beginPath(): void; moveTo(x: number, y: number): void; lineTo(x: number, y: number): void; bezierCurveTo(a: number, b: number, c: number, d: number, e: number, f: number): void; closePath(): void; fill(): void; fillRect(x: number, y: number, w: number, h: number): void }
  export function draw(ctx: MathCanvas, box: MathBox, x: number, baselineY: number, options?: { color?: string }): void
  ```
- **Part paths:**
  - Each node in a row adds the segment `<index>:<kind>`, and each slot adds `.<slot>`, joined by `/`. For example, `0:frac.num/1:run` is the second node of the first fraction's numerator.
  - Slot names are the tree's field names (`num`, `den`, `base`, `sub`, `sup`, `deg`, `lim`, `name`, `items.<i>`).
  - Drawn decorations add a part for themselves: `open`, `close`, `sep.<i>`, `op`, `radical`, `accent`, `rule`.
  - Part coordinates are relative to the line's origin.
- Internal (layout files only, not exported): `type Style = { level: 0 | 1 | 2; display: boolean; cramped: boolean }`; `atomClass` per box: `'ord' | 'op' | 'bin' | 'rel' | 'open' | 'close' | 'punct' | 'inner'`.

- [ ] **Step 1: Write the failing tests** (`tests/layout-core.test.ts`; helpers load the bundled STIX once, and `recording-ctx.ts` records calls as tuples):
  - `it('a single run lays out its glyphs left to right on the baseline')`: `x` in plain style (`sty: 'p'`) gives one glyph item for U+0078 at x 0, y 0, `scale` = 16/1000 with `fontSize: 16`. Width = advance × scale. Ascent and descent come from `glyphBounds` × scale.
  - `it('oMathPara gives one line per equation and is display by default')`: `display` is true and `lines.length` is 2. `oMath` is `display: false`, and `{ display: true }` overrides it.
  - `it('jc is passed through unchanged')`.
  - `it('space characters advance without drawing')`: the U+2008 run from the Word fixture gives width > 0 and no draw item. A glyph with no ink (its `glyphBounds` is undefined) emits no item; it adds only its advance.
  - `it('a character the font lacks refuses with missing-glyph')`: U+10FFFF → `missing-glyph`, detail containing `10ffff`.
  - `it.each([0, -1, NaN, Infinity])('fontSize %s refuses with invalid-option')`. A `font` of `{}` also refuses with `invalid-option` (Review Focus 2).
  - `it.each(['sPre','box','borderBox','groupChr','m','eqArr','phant'])('%s refuses with layout-unsupported')`: hand-built OMML per kind; the detail names the kind.
  - `it('parts are present only when asked for')`.
  - `it('draw replays glyphs as paths and rules as fillRect, in caller units')`: `draw(rec, box, 10, 20, { color: '#123' })` records:
    - `save`, then `fillStyle = '#123'`;
    - per glyph `beginPath`, its outline's commands transformed to `(x + 10 + px × scale, 20 + y − py × scale)`, then `fill`;
    - `restore`.
    - The default colour is `'#000'`.
  - The draw-item limit counts items across the whole layout call. Runs alone cannot exceed it, because parse caps text at 100,000 code units and each code unit gives at most one item. Task 7 therefore owns its at-limit and past-limit test.
- [ ] **Step 2: Run.** `bun run test:omml` → the new tests fail (module missing).
- [ ] **Step 3: Implement.**
  - `layout` validates the options, chooses the style (display → level 0 display; inline → level 0 non-display) and lays out each equation as a row. It refuses unsupported kinds, flattens to items, and counts items against the limit as they are emitted.
  - Run glyph mapping in this task is the identity (code point → `glyphForCodePoint`) plus `-` → U+2212. Task 2 adds styles and spacing.
  - Every glyph's outline is checked once at layout (`font.outline(g)` refused → `font-glyph`), so `draw` never meets a refused outline.
  - `draw` follows the recorded sequence above. Rules are one `fillRect` each, inside the same save/restore.
- [ ] **Step 4: Run.** All pass. `bun run typecheck:omml` is clean.
- [ ] **Step 5: Commit.**

### Task 2: Math alphanumerics and TeX inter-atom spacing

**Files:**
- Create: `packages/omml/src/layout/alphanumeric.ts`, `packages/omml/src/layout/classes.ts`
- Modify: `packages/omml/src/layout/layout.ts`
- Test: `packages/omml/tests/layout-runs.test.ts`

**Interfaces:**
- Produces:
  ```ts
  // alphanumeric.ts
  export function styledCodePoint(cp: number, scr: RunStyle['scr'], sty: 'p' | 'b' | 'i' | 'bi'): number
  // classes.ts — shared with tests/helpers/mathml.ts (Task 10), so layout and toMathML agree on mi / mo / mn
  export type AtomClass = 'ord' | 'op' | 'bin' | 'rel' | 'open' | 'close' | 'punct' | 'inner'
  export function charClass(cp: number): AtomClass
  export function interAtomSpace(left: AtomClass, right: AtomClass, script: boolean): 0 | 3 | 4 | 5   // in mu (1/18 em of the current style)
  ```
- **Default style** (`sty` absent, `nor` false):
  - Latin letters and lowercase Greek α–ω (U+03B1–U+03C9) are italic.
  - Everything else is upright.
  - Inside a `func` name slot, runs with `sty` absent are upright (Task 9 passes this down).
- **`styledCodePoint`** maps A–Z, a–z, 0–9 and Greek into the Mathematical Alphanumeric Symbols block (U+1D400–U+1D7FF) with the Unicode holes. Examples:
  - italic h → U+210E;
  - script B, E, F, H, I, L, M, R, e, g, o → U+212C, U+2130, U+2131, U+210B, U+2110, U+2112, U+2133, U+211B, U+212F, U+210A, U+2134;
  - fraktur C, H, I, R, Z → U+212D, U+210C, U+2111, U+211C, U+2128;
  - double-struck C, H, N, P, Q, R, Z → U+2102, U+210D, U+2115, U+2119, U+211A, U+211D, U+2124.
  - A (script, style) pair the block lacks returns the plain code point; script and fraktur Greek are examples. Digits exist only in bold, double-struck, sans, sans-bold and monospace.
- **`nor` runs and Word runs** (ruling 2): no mapping, all `ord`, and no spacing inside.
- **`charClass` sets** (anything unlisted is `ord`):
  - **bin:** `+ − ± ∓ × ÷ · ∗ ∘ ∙ ⋅ ∪ ∩ ∧ ∨ ∖ ⊕ ⊖ ⊗ ⊘ ⊙ ⋆ *`, plus `-`, which maps to U+2212.
  - **rel:** `= < > ≤ ≥ ≠ ≈ ≡ ≅ ∼ ≃ ∝ ≪ ≫ ⊂ ⊃ ⊆ ⊇ ∈ ∉ ∋ → ← ↔ ⇒ ⇐ ⇔ ↦ ∣ ∥ ⊥ ≺ ≻ ≔ :`
  - **open:** `( [ { ⟨ ⌈ ⌊`
  - **close:** `) ] } ⟩ ⌉ ⌋ !`
  - **punct:** `, ;`
- **Structure classes:** `nary` and `func` are `op`; `d` is `inner`; every other structure is `ord`.
- **Spacing table** (TeX Rule 20). Rows are the left atom and columns the right one, in the order ord op bin rel open close punct inner. 3 = thin, 4 = medium, 5 = thick. A value marked `s` is 0 when `script` (level ≥ 1):
  ```
  ord   0  3  4s 5s 0  0  0  3s
  op    3  3  -  5s 0  0  0  3s
  bin   4s 4s -  -  4s -  -  4s
  rel   5s 5s -  0  5s 0  0  5s
  open  0  0  -  0  0  0  0  0
  close 0  3  4s 5s 0  0  0  3s
  punct 3s 3s -  3s 3s 3s 3s 3s
  inner 3s 3  4s 5s 3s 0  3s 3s
  ```
  - **Bin to ord:** before spacing, a `bin` becomes `ord` when it is first in its row, or follows `op`, `bin`, `rel`, `open` or `punct` (TeX Rule 5). A `bin` also becomes `ord` when it is last in its row or precedes `rel`, `close` or `punct` (Rule 6).
  - The `-` cells cannot occur after these rules. They are 0.

- [ ] **Step 1: Write the failing tests:**
  - `it('letters default to math italic, digits and operators upright')`: `x` → U+1D465, `h` → U+210E, `2` → `2`, `+` → `+`.
  - `it.each` for one letter per `scr` × `sty`, with every hole listed above asserted.
  - `it('sty p keeps letters upright; nor keeps the text exactly')`.
  - `it('a+b has medium space around +; a=b thick around =; -b has none')`: measure x gaps between glyph items in mu, using the font size.
  - `it('spacing is dropped in script style')`, via Task 5's `sSup`. Mark it `it.todo` here, and Task 5 turns it on.
  - `it('a Word run draws upright from the math font with no inner spacing')` (ruling 2).
- [ ] **Step 2: Run** → fail. **Step 3: Implement.** **Step 4: Run** → pass, typecheck clean. **Step 5: Commit.**

### Task 3: Stretchy glyphs: variants and assemblies

**Files:**
- Create: `packages/omml/src/layout/stretch.ts`
- Test: `packages/omml/tests/layout-stretch.test.ts`

**Interfaces:**
- Produces:
  ```ts
  export type StretchedGlyph = { parts: { glyphId: number; offset: number }[]; size: number; width: number; italicCorrection: number } // font units; offset along the axis from the start (bottom for vertical, left for horizontal)
  export function stretchGlyph(font: MathFont, glyphId: number, axis: 'vertical' | 'horizontal', target: number): StretchedGlyph | LayoutRefusal
  ```
- **Algorithm** (OpenType MATH, `MathGlyphConstruction` and `GlyphAssembly`; MathML Core, "Shaping of the glyph assembly"):
  1. Use the first variant whose advance is ≥ `target`. A variant's advance is its height for vertical and its advance width for horizontal.
  2. If no variant is big enough and there is an assembly, use the smallest number of extender repetitions `r ≥ 0` for which the maximum length reaches `target`. The maximum length uses overlaps of exactly `minConnectorOverlap`.
  3. Then spread the overlap evenly, so the length equals `target`. No overlap may go below `minConnectorOverlap` or above either connector's length.
  4. With no assembly, use the largest variant.
  - **Refusals:** an extender whose `fullAdvance − minConnectorOverlap ≤ 0` refuses `bad-assembly`. More than `LAYOUT_LIMITS.assemblyParts` parts refuses `layout-too-large`; this is checked before allocating.

- [ ] **Step 1: Write the failing tests:**
  - `it('a small target picks the base glyph; a larger one the first variant that covers it')`: STIX `(` vertical at a target of 0, then at each variant's advance.
  - `it('a target past the largest variant builds an assembly of exactly that size')`, for `(` at 5,000 units:
    - the sum of the parts minus their overlaps = 5,000 ± 0.001;
    - every overlap is ≥ `minConnectorOverlap`;
    - the part order follows the assembly.
  - `it('horizontal: U+0302 over a wide base uses its horizontal construction')`.
  - `it('an extender that adds no length refuses with bad-assembly')`: build the MATH table with the hand-built helper from `tests/font-review-fixes.test.ts`. That file is read only, so copy the builder into `tests/helpers/math-table.ts`. The extender has `fullAdvance` = `minConnectorOverlap` (Review Focus 1).
  - `it('a target needing more than assemblyParts parts refuses with layout-too-large, and the limit itself lays out')`.
- [ ] **Step 2–5:** run → fail; implement; run → pass; commit.

### Task 4: Fractions

**Files:**
- Create: `packages/omml/src/layout/fraction.ts`
- Test: `packages/omml/tests/layout-fraction.test.ts`

**Interfaces:**
- Consumes: the row layout (Task 1), `Style`, and the constant helpers.
- **Styles:**
  - Numerator and denominator: in display style they get text style (level unchanged, `display` false); otherwise level + 1.
  - The denominator is cramped. The numerator keeps the parent's cramping.
  - `lin` lays num, `/` and den out in the parent style.
- **`bar`** (MathML Core `mfrac`):
  - Shifts: `FractionNumerator[DisplayStyle]ShiftUp` and `FractionDenominator[DisplayStyle]ShiftDown`.
  - Gaps: `FractionNum[DisplayStyle]GapMin` and `FractionDenom[DisplayStyle]GapMin`, measured from the rule.
  - The rule is `FractionRuleThickness` thick, centred on `AxisHeight`, and as wide as the wider child.
  - Both children are centred.
- **`noBar`:** the MathML Core `mfrac` with zero line thickness. Shifts are `Stack{Top,Bottom}[DisplayStyle]Shift{Up,Down}`, the gap is `Stack[DisplayStyle]GapMin`, and there is no rule.
- **`skw`:**
  - Num and den are at level + 1.
  - The slash is U+2215 at the parent style, unstretched.
  - The num baseline is raised by `SkewedFractionVerticalGap`.
  - The num right edge and den left edge are `SkewedFractionHorizontalGap` apart, measured across the slash's centre.
- **`lin`:** a row of num, U+002F and den. U+002F is `ord`.

- [ ] **Step 1: Write the failing tests:**
  - `it('bar: numerator above the rule, denominator below, rule on the axis')`, using `parts`:
    - the bottom of `num` is ≤ the rule top − gap;
    - the top of `den` is ≥ the rule bottom + gap;
    - the rule centre is at −AxisHeight × scale;
    - both children are centred in the box width.
  - `it('display style uses the DisplayStyle constants and full-size children; inline shrinks them a level')`, comparing the glyph `scale`.
  - `it('noBar has no rule; skw puts num up-left and den down-right of the slash; lin is one baseline')`.
  - `it('empty numerator and denominator give finite zero-size slots')` (Review Focus 4).
  - `it('64 nested fractions lay out with finite numbers and level clamped at 2')` (Review Focus 3).
- [ ] **Step 2–5.**

### Task 5: Scripts (`sSub`, `sSup`, `sSubSup`)

**Files:**
- Create: `packages/omml/src/layout/scripts.ts`
- Modify: turn on Task 2's `it.todo`. That file is new in this stage, so editing it is allowed.
- Test: `packages/omml/tests/layout-scripts.test.ts`

**Interfaces:**
- Produces: `placeScripts(base: Box, sub: Box | undefined, sup: Box | undefined, style: Style, options: { alnScr: boolean; largeOp: boolean }): Box`. Task 8 reuses it for `subSup` n-ary limits.
- **Constants:** MathML Core `msub`/`msup`/`msubsup` with:
  - `SubscriptShiftDown`, `SubscriptTopMax`, `SubscriptBaselineDropMin`;
  - `SuperscriptShiftUp[Cramped]`, `SuperscriptBottomMin`, `SuperscriptBaselineDropMax`;
  - `SubSuperscriptGapMin`, `SuperscriptBottomMaxWithSubscript`;
  - `SpaceAfterScript`.
- **Base glyph corrections:** when the base ends in a glyph, its italic correction moves the superscript right by that amount. When the base is a single glyph, the `mathKern` corners at the script heights adjust both scripts.
- **Large operators:** when `largeOp` is set, the subscript moves left by the italic correction.
- **`alnScr`:** both scripts start at the same x, the base width plus its italic correction.
- **Styles:** both scripts are at level + 1. The subscript is cramped; the superscript inherits cramping.

- [ ] **Step 1: Write the failing tests:**
  - `it('sup sits above and right of the base; sub below and right')`. Without `alnScr`, `x²ᵢ` (sSubSup) has `sup.x > sub.x` by the italic correction of 𝑥.
  - `it('sub and sup never collide: the gap between them is at least SubSuperscriptGapMin')`.
  - `it('scripts use the ssty variant and the script scale')`.
  - `it('alnScr aligns sub and sup on the same x')`.
  - `it('64 nested superscripts stay at level 2 and stay finite')` (Review Focus 3).
  - `it('swapping sub and sup in the tree swaps their vertical order')` (Review Focus 5).
- [ ] **Step 2–5.**

### Task 6: Radicals

**Files:**
- Create: `packages/omml/src/layout/radical.ts`
- Test: `packages/omml/tests/layout-radical.test.ts`

**Interfaces:**
- **Geometry** (MathML Core `msqrt`/`mroot`):
  - The gap is `Radical[DisplayStyle]VerticalGap`, the rule is `RadicalRuleThickness`, and the extra ascender is `RadicalExtraAscender`.
  - The √ (U+221A) is stretched vertically (Task 3) to base height + gap + rule.
  - The overbar is a rule from the √'s right edge across the base width, top-aligned with the √.
- **Degree:**
  - It is at level + 2 (clamped), placed with `RadicalKernBeforeDegree`, `RadicalKernAfterDegree` and `RadicalDegreeBottomRaisePercent`.
  - `degHide`, or an empty degree, gives a plain square root.
  - The base is cramped.

- [ ] **Step 1: Write the failing tests:**
  - `it('the radical covers the base and the bar spans it')`.
  - `it('a taller base selects a taller variant or an assembly')`.
  - `it('degree sits left of and above the radical, raised by RadicalDegreeBottomRaisePercent')`, using the fixture's `√(3&x)`.
  - `it('degHide and an empty degree give the square root')`.
- [ ] **Step 2–5.**

### Task 7: Delimiters (`d`)

**Files:**
- Create: `packages/omml/src/layout/delimiter.ts`
- Test: `packages/omml/tests/layout-delimiter.test.ts`

**Interfaces:**
- **Content:** items laid out as rows, separated by `sepChr` glyphs, with no inter-atom spacing around the delimiters themselves.
- **`grow` true (default):** each of `begChr`, `sepChr` and `endChr` is stretched vertically to a target set by `shp`:
  - **`centered`:** `2 × max(ascent − axis, descent + axis)` of the content, centred on the axis.
  - **`match`:** the content's `ascent + descent`, centred on the content's vertical centre.
- **`grow` false:** the base glyphs sit on the baseline.
- **Empty characters:** an empty string draws nothing and takes no width (ruling from stage 1: `ST_Char` may be empty).

- [ ] **Step 1: Write the failing tests:**
  - `it('parentheses enclose the content: open left of item 0, close right of the last item')`.
  - `it('a fraction inside makes the delimiters grow to cover it, symmetric about the axis')`.
  - `it('shp match covers exactly the content extent')`.
  - `it('grow off keeps the base glyph')`.
  - `it('sepChr appears between items, stretched like the fences')`.
  - `it("begChr '' and endChr '|' (Word's evaluated-at bar) draw only the right bar")` (Review Focus 4).
  - `it('a delimiter with no items is finite')`.
  - `it('LAYOUT_LIMITS.drawItems: 99,998 digits plus one delimiter lays out; 99,999 digits plus one refuses with layout-too-large')`: one `d` holding one run of `1`s, with unstretched base fences (`grow` off), gives n + 2 items.- [ ] **Step 2–5.**

### Task 8: N-ary operators and lower/upper limits

**Files:**
- Create: `packages/omml/src/layout/nary.ts`
- Test: `packages/omml/tests/layout-nary.test.ts`

**Interfaces:**
- Consumes: `placeScripts` (Task 5) and `stretchGlyph` (Task 3).
- **Limit placement:**
  - `limLoc` absent: integrals take `settings.intLim` (default `subSup`) and everything else takes `settings.naryLim` (default `undOvr`).
  - The integrals are U+222B–U+2233 and U+2A0B–U+2A1C.
  - OMML wins: `limLoc` applies in display and inline alike (spec G4). There is no "movable limits".
- **Operator size:** in display style, use the first vertical variant ≥ `DisplayOperatorMinHeight`. With `grow`, the target is `max(that, 2 × max(base.ascent − axis, base.descent + axis))`. Inline without `grow`, use the base glyph. The operator is centred on the axis.
- **`undOvr`:** limits at level + 1, centred on the operator.
  - Upper: `UpperLimitGapMin`, `UpperLimitBaselineRiseMin`.
  - Lower: `LowerLimitGapMin`, `LowerLimitBaselineDropMin`.
  - With an italic correction, the upper limit moves right by half of it and the lower limit left by half.
- **`subSup`:** `placeScripts(..., { largeOp: true })`.
- **Hidden limits:** `subHide`/`supHide` leave that limit out entirely.
- **Base:** the base row follows the operator through the row spacing (the n-ary is `op`).
- **`limLow`/`limUpp`** (ruling 1): the base is at the current style and `lim` at level + 1, centred. The gaps and shifts are the same `Lower/UpperLimit*` constants.

- [ ] **Step 1: Write the failing tests:**
  - `it('∑ in display uses a variant at least DisplayOperatorMinHeight tall, centred on the axis')`.
  - `it('undOvr: sub below, sup above, centred; subSup: to the right')`.
  - `it('an integral without limLoc takes intLim; a sum takes naryLim; settings override both')`.
  - `it('integral italic correction shifts the lower limit left of the upper')`.
  - `it('subHide and supHide remove the limit and its part')`.
  - `it('grow makes the operator cover a tall base')`.
  - `it('limLow puts lim under its base, limUpp over')`, with the fixture's `lim┬(n→∞)`.
- [ ] **Step 2–5.**

### Task 9: Functions, accents and bars

**Files:**
- Create: `packages/omml/src/layout/decorations.ts`
- Test: `packages/omml/tests/layout-decorations.test.ts`

**Interfaces:**
- **`func`:**
  - The name row is laid out with `sty`-absent runs upright.
  - The function is one `op` atom, followed by the base's atoms in the same row, so TeX spacing puts a thin space between `sin` and `θ` but none before `(`.
  - An empty base is just the name.
- **`acc`** (MathML Core `mover` accent):
  - The accent glyph is `chr` (default U+0302), stretched horizontally (Task 3) to the base width when the base is wider than the glyph.
  - It is placed horizontally so its `topAccentAttachment` meets the base's. For a multi-glyph base, or a glyph without one, the base's attachment is width / 2; for an accent glyph without one, it is half the glyph's advance.
  - Vertically, it is raised by `max(0, base.ascent − AccentBaseHeight)`.
  - `FlattenedAccentBaseHeight` and the `flac` feature are out of scope (stage 3 may add them).
- **`bar`:**
  - **`top`:** `OverbarVerticalGap`, `OverbarRuleThickness`, `OverbarExtraAscender`; the base is cramped.
  - **`bot`:** `UnderbarVerticalGap`, `UnderbarRuleThickness`, `UnderbarExtraDescender`.

- [ ] **Step 1: Write the failing tests:**
  - `it('func: thin space between sin and θ, none between sin and (x)')`.
  - `it('func names are upright; an empty argument leaves the name alone')`.
  - `it('acc: the hat is centred on the attachment point and raised above a tall base')`.
  - `it('acc over a wide base uses the horizontal construction')`.
  - `it('bar top is above the base, bot below; each rule spans the base')`.
- [ ] **Step 2–5.**

### Task 10: Case catalogue, draw-list snapshots, `toMathML`, the Word fixture, and the review sheet

**Files:**
- Create:
  - `packages/omml/tests/fixtures/layout-cases.ts`: one list, `{ name: string; omml: string; display?: boolean }[]`, of 30 to 40 cases. At least two per construct, plus combinations: nested fractions in scripts, a delimiter around a fraction, a sum with a fraction base, a radical of a fraction, a script on a delimiter, and an accent on a script.
  - `packages/omml/tests/helpers/mathml.ts`: `toMathML(tree: MathTree, display: boolean): string`, a test aid with no export from `src`. It uses `charClass` (Task 2) for `mi`/`mo`/`mn` and maps every construct in this stage to its MathML Core element.
  - `packages/omml/tests/layout-snapshots.test.ts`
  - `packages/omml/tests/word-fixture-layout.test.ts`
  - `packages/omml/scripts/review-sheet.ts`
- Test: the two test files above.

**Interfaces:**
- **Snapshot serialisation:** `{ width, ascent, descent, items }`, with every number rounded to 3 decimals, at `fontSize: 1000`. This is machine-independent: the code is pure arithmetic on font integers.
- **Review sheet** (`bun packages/omml/scripts/review-sheet.ts <outDir>`), for each case:
  - our rendering: node-canvas, at 48 px, with `draw`;
  - Chromium's rendering of `toMathML`, with `math { font-family: STIXLocal }`, where `@font-face STIXLocal` is the bundled OTF so the comparison is like for like;
  - the case name and its linear text.
  - It writes `index.html` and a full-page PNG screenshot through `@playwright/test`'s `chromium`.

- [ ] **Step 1: Write the failing tests:**
  - `it.each(cases)('%s lays out and matches its draw-list snapshot')`.
  - `it('every case also has MathML')`: `toMathML` returns a string starting with `<math` for every case.
  - `it('every equation in the Word fixture lays out')`: all 8, with no refusal. Equation 6 depends on ruling 1. Each has width > 0, and the `oMathPara` one is display.
- [ ] **Step 2:** Run → fail. **Step 3:** Write the cases, the helper and the script. **Step 4:** Run → pass. Snapshots are written on the first run; read every one before committing.
- [ ] **Step 5: Review gate.**
  1. Generate the sheet into the scratchpad.
  2. Read the PNG yourself.
  3. Send it to codex (herdr pane w9:p3) with the geometry and spacing authorities above, asking for wrong structure, collisions, wrong sizes and wrong spacing.
  4. Each finding is either fixed (test first, in the owning task's file) or ledgered as `Ruling:`.
  5. Spacing differences inside scripts that TeX explains are expected; note them, don't fix them.
  6. Offer the sheet to the owner.
  - **No goldens are recorded before this gate closes.**
- [ ] **Step 6: Commit** (the cases, helper, script, tests and snapshot files).

### Task 11: PNG goldens (local only)

**Files:**
- Create:
  - `packages/omml/tests/golden.test.ts`
  - `packages/omml/tests/helpers/png.ts`: render to a node-canvas, compare per pixel with threshold 8 and a mismatch ratio ≤ 0.001, and write `actual`/`diff` PNGs to the scratchpad on failure.
  - `packages/omml/tests/goldens/*.png`
- Modify:
  - `packages/omml/vitest.config.ts`: `exclude: ['tests/golden*.test.ts']` unless `process.env.OMML_GOLDEN` is set.
  - Root `package.json`: script `test:omml:golden` = `OMML_GOLDEN=1 vitest run --config packages/omml/vitest.config.ts tests/golden.test.ts`.

**Interfaces:**
- **Recording:** `OMML_GOLDEN=record` writes the goldens; `OMML_GOLDEN=1` compares.
- **Render:** each case at 48 px, black on white, with 8 px padding.
- **CI:** unchanged. `test:omml` excludes the golden suite at run time through the config (the same principle as the root CI note).

- [ ] **Step 1: Write the failing tests:**
  - `golden.test.ts`: `it.each(cases)('%s matches its golden')`.
  - A test in `tests/boundary-golden.test.ts`: the default config's resolved `exclude` contains `tests/golden*.test.ts` when `OMML_GOLDEN` is unset.
- [ ] **Step 2:** `bun run test:omml:golden` → fails (no goldens). `bun run test:omml` → the golden suite is not collected.
- [ ] **Step 3:** Record with `OMML_GOLDEN=record`. Look at every PNG before committing; each must match the reviewed sheet.
- [ ] **Step 4:** `bun run test:omml:golden` → all pass. `bun run test:omml` → passes without the golden suite. Typecheck is clean.
- [ ] **Step 5: Commit**, including the goldens. Report the PNG total size in the ledger.

## Carried forward (stage 3 plans against these)
- **The box model, part paths, `LayoutRefusal` reasons and `LAYOUT_LIMITS`** are fixed by Task 1. Stage 3 adds reasons only if a new failure class appears.
- **Each stage 3 construct replaces its `layout-unsupported` refusal.** The Task 1 `it.each` is in a stage 2 file, so stage 3 appends new tests that assert those kinds now lay out; it may delete the stage 2 `it.each` rows only by ruling.
- **`m:mathPr`:** stage 3 consumes the rest of `settings` (`smallFrac`, `dispDef`, `brkBin`/`brkBinSub`, margins, `wrapIndent`, `wrapRight`, `defJc` with ruling 3). Line breaking adds `MathBox.breaks`.
- **Classification:** `charClass` is the one classification shared by layout and `toMathML`. Stage 3 extends its sets in `classes.ts` only.
