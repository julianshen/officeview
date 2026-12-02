# Viewer restyle (shadcn look) Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Give the whole viewer interface one compact, neutral, shadcn-style look, built on our own components, in five stages that ship together as 0.12.0.

**Architecture:**
- New token defaults in `src/styles/officeview.css`, mirrored in `src/styles/tokens.ts`.
- A small class-builder kit in `src/components/ui/` replaces the ad-hoc class strings in `src/components/xlsx/controlUi.ts`.
- Surfaces are relaid on the kit one stage at a time.
- Stage 1 (this plan, in full) ships the tokens, the kit and the converted filter menu. Stages 2–5 are outlined and get their own detailed plans when they start.

**Tech Stack:** React 19, Tailwind v4 (prefix `ov`, scoped by `scripts/postcss-ov-scope.ts`), lucide-react, Vitest with jsdom, Playwright (`playwright.viewer.config.ts`).

**Spec:** `docs/superpowers/specs/2026-12-02-viewer-restyle-shadcn-design.md`

## Global Constraints

- No new runtime dependency. No Radix or other primitive library.
- Eager budget: `bun run build && bun scripts/eager-budget.ts` must print ≤ 38720. 0.11.0 is at 36,853. Import the kit only from lazy modules.
- Public `--ov-color-*` token names stay. Only default values change. One token is added: `ring` (`--ov-color-ring`).
- Canvas tokens are unchanged: `selection`, `selection-fill`, `find`, `find-active`, `text-selection`, `pending`, `pending-text`, `freeze`.
- Neutral palette, light / dark:

  | Token | Light | Dark |
  | --- | --- | --- |
  | `surface` | `#ffffff` | `#18181b` |
  | `chrome` | `#fafafa` | `#09090b` |
  | `field` | `#ffffff` | `#09090b` |
  | `border` | `#e4e4e7` | `#27272a` |
  | `text` | `#09090b` | `#fafafa` |
  | `muted` | `#71717a` | `#a1a1aa` |
  | `icon` | `#3f3f46` | `#d4d4d8` |
  | `hover` | `#f4f4f5` | `#27272a` |
  | `accent` | `#18181b` | `#fafafa` |
  | `on-accent` | `#fafafa` | `#18181b` |
  | `header` | `#fafafa` | `#18181b` |
  | `header-text` | `#3f3f46` | `#d4d4d8` |
  | `header-active` | `#e4e4e7` | `#3f3f46` |
  | `gridline` | `#e4e4e7` | `#27272a` |
  | `backdrop` | `#f4f4f5` | `#09090b` |
  | `ring` | `#a1a1aa` | `#71717a` |

- Metrics:

  | Token | Value |
  | --- | --- |
  | `--ov-radius-control` | `6px` |
  | `--ov-radius-panel` | `10px` |
  | `--ov-shadow-rest` | `0 1px 2px rgba(0,0,0,.05)` |
  | `--ov-shadow-popover` | `0 10px 30px -10px rgba(0,0,0,.18), 0 2px 6px rgba(0,0,0,.06)` |
  | `--ov-shadow-rest`, dark | `0 1px 2px rgba(0,0,0,.4)` |
  | `--ov-shadow-popover`, dark | `0 10px 30px -10px rgba(0,0,0,.6), 0 2px 6px rgba(0,0,0,.4)` |

- Compact metrics: controls and menu rows are 30 px high, body text is 13 px (`ov:text-base`), secondary text is 12 px (`ov:text-sm`), and spacing follows a 4 px grid.
- Under `pointer: coarse` (`ov:coarse:`), every interactive target is at least 44 × 44 px.
- Every token block has three copies in `officeview.css`: light, `[data-ov-theme=dark]`, and the `system` block inside `@media (prefers-color-scheme: dark)`. All three must change.
- Keyboard and screen-reader behaviour must not regress. Accessible names stay unless the task lists a deliberate change.
- Lucide icons use the outline style. Never pass `fill={undefined}` (PR #14 lesson).
- The project rules apply to every stage PR: runtime-verify screenshots (light and dark, desktop and phone width), an evidence PR, and a different-family reviewer.

## Review Focus

1. **Long values:** a value label longer than the menu is wide (for example 200 characters, or RTL text) truncates with an ellipsis. Its full text stays reachable by keyboard and screen reader (Inspect, Task 3).
2. **Host rebrand:** a host that sets `--ov-color-accent: #7c3aed` and `--ov-color-on-accent: #fff` on the theme root gets a violet OK button (Task 4).
3. **Dark mode via `system`:** an OS in dark mode with `theme="system"` gets the dark neutral values, not the old Fluent ones (Task 1, the third CSS block).
4. **Phone bottom sheet:** the filter menu on a 390 px wide touch screen keeps OK and Cancel visible above the safe area, and every target is at least 44 px (Task 4).
5. **Busy and disabled states:** while values load, controls are visibly disabled and the menu does not jump in height when the list arrives. The layout-shift spec stays green (Task 4).

---

## Stage 1: Foundation and the filter menu (PR 1)

### Task 1: Neutral tokens

**Files:**
- Modify: `src/styles/officeview.css`:
  - the token blocks (about lines 50–140)
  - the theme map (add `--color-ring: var(--ov-color-ring)`)
  - type scale: keep `--text-xs` 11, `--text-sm` 12 and `--text-base` 13
  - add `--ease-out: cubic-bezier(.16,1,.3,1)`
- Modify: `src/styles/tokens.ts`:
  - add `'ring'` to `CHROME_TOKENS` after `'gridline'`
  - set the new values in `THEME_DEFAULTS`
- Modify: `CHANGELOG.md`, under `[Unreleased]` → `### Changed`
- Test: `tests/ui-theme-foundation.test.tsx`

**Interfaces:**
- Produces: utility classes `ov:bg-accent`, `ov:text-on-accent`, `ov:outline-ring`, `ov:ring-ring`, `ov:rounded-control` (6 px), `ov:rounded-panel` (10 px), `ov:shadow-popover`, and `ov:ease-out`. Every later task uses them.

- [ ] **Step 1: Write the failing test.** In `tests/ui-theme-foundation.test.tsx`, add:

```ts
describe('neutral theme defaults (restyle Task 1)', () => {
  it('light, dark and system-dark blocks equal THEME_DEFAULTS, including ring', () => {
    // Parse officeview.css with postcss, collect the custom properties of each of the three token blocks.
    expect(block(':where([data-ov-theme-root])')['--ov-color-accent']).toBe('#18181b')
    expect(block(':where([data-ov-theme-root])')['--ov-color-ring']).toBe('#a1a1aa')
    expect(block(':where([data-ov-theme-root][data-ov-theme=dark])')['--ov-color-accent']).toBe('#fafafa')
    expect(systemDarkBlock()['--ov-color-accent']).toBe('#fafafa')
    for (const t of COLOR_TOKENS) {
      expect(block(':where([data-ov-theme-root])')[`--ov-color-${t}`], t).toBe(THEME_DEFAULTS.light[t])
      expect(block(':where([data-ov-theme-root][data-ov-theme=dark])')[`--ov-color-${t}`], t).toBe(THEME_DEFAULTS.dark[t])
      expect(systemDarkBlock()[`--ov-color-${t}`], t).toBe(THEME_DEFAULTS.dark[t])
    }
    expect(block(':where([data-ov-theme-root])')['--ov-radius-control']).toBe('6px')
    expect(block(':where([data-ov-theme-root])')['--ov-radius-panel']).toBe('10px')
  })
  it('canvas tokens keep their 0.11.0 values', () => {
    expect(THEME_DEFAULTS.light.selection).toBe('#107c41')
    expect(THEME_DEFAULTS.light['find-active']).toBe('#ca5010')
    expect(THEME_DEFAULTS.dark.pending).toBe('#e1dfdd')
  })
})
```

  Write the `block(selector)` and `systemDarkBlock()` helpers with the `postcss` import the file already has. If an existing test already mirrors CSS against `THEME_DEFAULTS`, extend it rather than duplicating it.

- [ ] **Step 2: Run it and confirm it fails.** Run `bunx vitest run tests/ui-theme-foundation.test.tsx`. Expected: FAIL on `--ov-color-accent` (it is still `#0f6cbd`).

- [ ] **Step 3: Implement.** Set the values from Global Constraints in all three CSS blocks and in `THEME_DEFAULTS`. Add `--ov-color-ring` to each block and `--color-ring` to the theme map. Then change `ov:outline-accent` to `ov:outline-ring` in every focus class across `src/` (search for `outline-accent`), so focus rings use `ring`.

- [ ] **Step 4: Run the theme test, the host-isolation spec and the full jsdom suite slice.**
  - Run `bunx vitest run tests/ui-theme-foundation.test.tsx tests/ui-*.test.tsx`. Expected: PASS.
  - Run `bun run test:browser -- tests/browser/ui-host-isolation.spec.ts tests/browser/ui-chrome-geometry.spec.ts`. Expected: PASS once colour and radius expectations are updated to the new values.
  - Update only the expectations that assert old token values. If any other expectation fails, stop and report it.

- [ ] **Step 5: CHANGELOG.** Under `[Unreleased]`, add `### Changed`:

  > **A new, neutral look.** The viewer's controls, menus and dialogs move to a compact, neutral design: zinc greys, a near-black primary, 6 px control corners and soft shadows. The default values of the `--ov-color-*` tokens change, and a new `--ov-color-ring` sets the focus outline. A host that sets `--ov-color-accent` still re-brands primary buttons and active states.

- [ ] **Step 6: Commit** `feat(ui): neutral theme tokens (restyle stage 1)`, committing by path.

### Task 2: The kit

**Files:**
- Create: `src/components/ui/kit.ts`, class builders only (no React, so it tree-shakes and costs nothing eager)
- Test: `tests/ui-kit.test.ts`

**Interfaces:**
- Produces (all `string`-returning, `ov`-prefixed):

```ts
export type ButtonVariant = 'default' | 'outline' | 'ghost' | 'destructive'
export type ButtonSize = 'default' | 'sm' | 'icon'
export function buttonCls(variant?: ButtonVariant, size?: ButtonSize): string   // defaults: 'outline', 'default'
export const inputCls: string        // 30 px, border, field bg, placeholder muted, focus ring
export const selectCls: string       // inputCls + pr-7 + existing ov:select-chevron
export const checkboxCls: string     // 16 px native checkbox, accent-color: var(--ov-color-accent), focus ring
export const menuItemCls: string     // full-width ghost row: 30 px, px-2, gap-2, rounded-[4px], text-base, hover/focus bg-hover, disabled muted
export const panelCls: (kind: 'popover' | 'sheet') => string   // popover: rounded-panel border shadow-popover bg-surface p-1.5; sheet: rounded-t-[12px] border-t
export const separatorCls: string    // h-px bg-border my-1.5 -mx-1.5
export const sectionLabelCls: string // text-xs font-medium text-muted px-2 pt-1.5 pb-1
export const footnoteCls: string     // text-sm text-muted
export const alertCls: string        // text-sm, rounded-control, border, px-2 py-1.5, role="alert" set by the caller
export const focusRing: string       // focus-visible:outline-2 outline-solid outline-offset-2 outline-ring
```

- Every interactive builder (`buttonCls`, `inputCls`, `selectCls`, `checkboxCls`, `menuItemCls`) includes:
  - `ov:h-[30px]` (or the `ov:min-h-[30px]` equivalent), with `ov:size-[30px]` for `icon`
  - `ov:coarse:min-h-11 ov:coarse:min-w-11`
  - `ov:disabled:opacity-50 ov:disabled:cursor-default`
  - `focusRing`
- Button variants:
  - `default`: `bg-accent text-on-accent hover:opacity-90`
  - `outline`: `border border-border bg-field hover:bg-hover shadow-rest`
  - `ghost`: `hover:bg-hover`
  - `destructive`: `bg-[#dc2626] text-white`. This is a literal, not a token: it is not themeable in Stage 1.

- [ ] **Step 1: Write the failing tests** in `tests/ui-kit.test.ts`:

```ts
it('every interactive builder carries the compact height, the coarse 44 px floor, disabled and focus styles', () => {
  for (const cls of [buttonCls(), buttonCls('default'), buttonCls('ghost', 'icon'), inputCls, selectCls, menuItemCls]) {
    expect(cls).toMatch(/ov:(min-)?h-\[30px\]|ov:size-\[30px\]/)
    expect(cls).toContain('ov:coarse:min-h-11'); expect(cls).toContain('ov:coarse:min-w-11')
    expect(cls).toContain('ov:focus-visible:outline-ring')
    expect(cls).toContain('ov:disabled:opacity-50')
  }
})
it('variants differ and the primary uses the accent tokens', () => {
  expect(buttonCls('default')).toContain('ov:bg-accent'); expect(buttonCls('default')).toContain('ov:text-on-accent')
  expect(new Set((['default','outline','ghost','destructive'] as const).map(v => buttonCls(v))).size).toBe(4)
})
it('the kit is not in the eager graph', () => { /* use tests/helpers/eager-graph: eagerModules() must not include src/components/ui/kit.ts */ })
```

- [ ] **Step 2:** Run `bunx vitest run tests/ui-kit.test.ts`. Expected: FAIL (the module does not exist).
- [ ] **Step 3: Implement** `src/components/ui/kit.ts` with the exports above.
- [ ] **Step 4:** Run `bunx vitest run tests/ui-kit.test.ts`. Expected: PASS. Then run `bun run build && bun scripts/eager-budget.ts`. Expected: a number ≤ 38720, unchanged from Task 1 ± 50 B.
- [ ] **Step 5: Commit** `feat(ui): compact class-builder kit (restyle stage 1)`.

### Task 3: The filter menu on the kit

**Files:**
- Modify: `src/components/xlsx/FilterDropdown.tsx` (render block, about lines 120–175)
- Modify: `src/components/xlsx/ConditionEditor.tsx` (its controls move to kit classes)
- Modify: `src/components/xlsx/InteractiveSheetDoc.tsx` (pass `headerText`; see Interfaces)
- Test: `tests/xlsx-viewer-filter-ui.test.tsx`, plus the jsdom tests that assert the removed or reworded strings (`Table metadata` 2 files, `universe` 3 files)

**Interfaces:**
- Consumes: Task 2's `buttonCls`, `inputCls`, `selectCls`, `checkboxCls`, `menuItemCls`, `panelCls`, `separatorCls`, `footnoteCls`, `alertCls`.
- Produces a new optional internal prop on `FilterDropdown`:

```ts
headerText?: (row: number, col: number) => string | undefined
```

  - It returns the displayed text of that cell when the viewer holds it, otherwise `undefined`.
  - `InteractiveSheetDoc` implements it from the cell text it already reads for copy and accessibility.
  - Stream mode passes it only if the stream view already holds that cell's text; it adds no new request.

**Layout, top to bottom (spec, "Filter menu"):**

1. **Title row:**
   - An `h2` with class `ov:text-base ov:font-semibold`, plus a close button (`buttonCls('ghost','icon')`, Lucide `X`, `aria-label="Close"`) that calls `life.cancel()`.
   - Title text: `headerText(range.range.r0, props.col)` (the header row is the range's first row, `r0` from `SourceRect` in `src/xlsx/view/coordinates.ts`) when the resolved range has `headerRows ≥ 1` and the call returns non-empty text. Otherwise it is `Column ${columnToLetters(props.col)}`.
   - Before the range resolves, it shows `Column C`. It updates in place.
   - The element's `aria-label` stays `` `Filter column ${letters}` `` (26 test files query it).
2. **Sort and clear rows** use `menuItemCls`, keeping their exact text and Lucide icons:
   - "Sort ascending" (`ArrowUpNarrowWide`)
   - "Sort descending" (`ArrowDownWideNarrow`)
   - a separator
   - "Clear column" (`FilterX`) and "Clear all filters" (`ListX`)
   - a separator
3. **Filter method:**
   - A `<label>` with visible text "Filter method" above the select (`sectionLabelCls`), then the `selectCls` select spanning the full width.
   - Option texts are unchanged.
4. **Values method:**
   - A search input (`inputCls`, full width, placeholder `Search values`, leading Lucide `Search` icon inside the field).
   - Accessible name unchanged: `Search all values`.
   - Under it, the "Search with wildcards" checkbox at `text-sm`.
   - Then the truncation footnote, unchanged text, as `footnoteCls`.
5. **Select All / Deselect All** become two `buttonCls('ghost','sm')` buttons on one row, with the text unchanged. The "Include blanks in searched Select All" checkbox follows when searching, unchanged.
6. **Value list:**
   - A bordered box (`ov:rounded-control ov:border ov:border-border ov:p-1`) with a fixed height of 240 px on desktop, scrolling.
   - Each row is a `<label>` with `menuItemCls` plus `ov:group`, then the checkbox (`checkboxCls`), then the label `<span class="ov:truncate ov:min-w-0 ov:flex-1">` with `title` set to the full label.
   - The Inspect button follows: `buttonCls('ghost','icon')`, Lucide `Maximize2`, `aria-label` unchanged (`Inspect value N`). It is always in the tab order but visually hidden until the row is hovered or has focus inside: `ov:opacity-0 ov:group-hover:opacity-100 ov:group-focus-within:opacity-100 ov:coarse:opacity-100`; check that the scoped build emits the `group-*` variants under the `ov` prefix, and if not, add one plain rule in `officeview.css`, scoped under `[data-ov-theme-root]`, that reveals the button on row `:hover` and `:focus-within`.
   - "(Blanks)" is the last row in the same style.
   - Previous values and Next values are `buttonCls('ghost','sm')` under the list, text unchanged.
7. **Footnotes** (`footnoteCls`), shown only when relevant:
   - `OK will replace the previous filter range.`
   - `` `${count} selected` ``, then `` ` · ${pending} pending` `` when pending, then ` · list incomplete` when `!complete`. This replaces "N selected values; …; complete universe / universe incomplete". It is a deliberate change: update the 3 tests that assert the old text.
   - **Removed:** "Resolved source range." and "Table metadata: … header row(s), … totals row(s)." This is a deliberate change: update the 2 tests that assert it.
   - Unchanged: the date-period lines, the time-zone line, and the inspection `<pre>` (`ov:text-sm ov:whitespace-pre-wrap ov:break-all`).
8. **Errors and validation** use `alertCls` with `role="alert"`, text unchanged. Progress keeps `role="progressbar"`, as a `footnoteCls` line. "Retry values" becomes `buttonCls('outline','sm')`.
9. **Sticky footer:**
   - Left: "Clear column" is **not** repeated here, because it is already a row above.
   - Right: Cancel (`buttonCls('outline')`) then OK (`buttonCls('default')`, `type="submit"`). The text is unchanged.
   - The footer keeps today's sticky and safe-area behaviour, with `ov:border-t ov:border-border` and `ov:bg-surface`.
10. **The panel** uses `panelCls('popover')` on desktop and `panelCls('sheet')` for the bottom sheet. Padding drops from 12 px to 6 px (`p-1.5`); the title row and footer get `px-2`.
11. **Remove `style={controlTarget}`** from every control in these two files. The kit's coarse classes replace it.

- [ ] **Step 1: Write the failing tests** in `tests/xlsx-viewer-filter-ui.test.tsx`:

```ts
it('titles the menu with the header cell text, falling back to the column letter', async () => {
  // Sheet with C1 = 'Region' and data under it: after the range resolves, heading 'Region'.
  expect(await ui.findByRole('heading', { name: 'Region' })).toBeTruthy()
  // Sheet with no header row: heading 'Column C'.
})
it('drops internal status lines and shows the compact selected count', async () => {
  expect(ui.queryByText(/Resolved source range|Table metadata/)).toBeNull()
  expect(await ui.findByText(/^\d+ selected( · \d+ pending)?( · list incomplete)?$/)).toBeTruthy()
})
it('a long value truncates but keeps its full text reachable', async () => {
  // Value of 200 characters: the label span has class ov:truncate and title = full text; 'Inspect value 1' is focusable.
})
it('Close returns focus to the column button', async () => { /* click 'Close'; expect the invoker focused */ })
it('controls no longer carry inline 44 px targets (coarse classes do)', async () => {
  for (const b of within(menu).getAllByRole('button')) { expect(b.style.minHeight).toBe(''); expect(b.className).toContain('ov:coarse:min-h-11') }
})
```

- [ ] **Step 2:** Run `bunx vitest run tests/xlsx-viewer-filter-ui.test.tsx`. Expected: the new tests FAIL.
- [ ] **Step 3: Implement** the layout above in `FilterDropdown.tsx` and `ConditionEditor.tsx`, and add `headerText` in `InteractiveSheetDoc.tsx`.
- [ ] **Step 4: Run the affected jsdom tests.** Run `bunx vitest run tests/xlsx-viewer-filter-ui.test.tsx tests/xlsx-stream-controls.test.tsx tests/xlsx-viewer-support.test.tsx tests/xlsx-viewer-paged-viewer.test.tsx tests/ui-motion.test.tsx tests/xlsx-viewer-visual-review.test.tsx`, plus every file that `grep -rl "Table metadata\|universe" tests` lists. Expected: PASS after only the deliberate text updates above. Report any other failure; don't "fix" it.
- [ ] **Step 5: Commit** `feat(xlsx-viewer): filter menu on the compact kit (restyle stage 1)`.

### Task 4: Browser evidence and the stage PR

**Files:**
- Create: `tests/browser/ui-restyle-filter.spec.ts`
- Modify (only expectations that pin old geometry or colours): `tests/browser/ui-control-polish.spec.ts`, `tests/browser/interactive-viewer-visual.spec.ts`, and visual baselines it regenerates. Regenerate those through the spec's own update flag, then inspect them by eye.

- [ ] **Step 1: Write the spec** with these cases, each in light and dark (`theme` prop):
  - **Desktop** (fine pointer, 1280 × 800):
    - OK's height is 30 ± 1 px and its `border-radius` is `6px`.
    - The menu panel's radius is `10px`.
    - OK's background is `rgb(24, 24, 27)` in light and `rgb(250, 250, 250)` in dark.
  - **Phone** (`hasTouch: true`, `isMobile: true`, 390 × 844): every button and checkbox target in the menu is at least 44 × 44, and OK and Cancel are within the viewport.
  - **Host rebrand:** set `--ov-color-accent: #7c3aed; --ov-color-on-accent: #ffffff` on the theme root through `page.addStyleTag`. OK's background is then `rgb(124, 58, 237)`.
  - **Long value:** a 200-character value's label box is no wider than the list, and `Inspect value N` is focusable with Tab.
  - **Layout shift:** run the existing `tests/browser/viewer-layout-shift.spec.ts` unchanged. It must pass.
- [ ] **Step 2:** Run `bun run test:browser -- tests/browser/ui-restyle-filter.spec.ts tests/browser/viewer-layout-shift.spec.ts tests/browser/ui-control-polish.spec.ts tests/browser/interactive-viewer-a11y.spec.ts`. Expected: PASS.
- [ ] **Step 3: Gates.** Run `~/.claude/trust-kit/hooks/stop-gate.sh --all` (expect "All checks passed.") and `bun run build && bun scripts/eager-budget.ts` (expect ≤ 38720).
- [ ] **Step 4: Runtime-verify.** On the site dev server, screenshot the Region filter on `demos/#ledger` in light and dark, at desktop and 390 px. Include the before shots from 2026-12-01 (`.playwright-mcp/filter-before*.png`).
- [ ] **Step 5: Open the PR** with the evidence-pr skill. Title: `feat(ui): neutral compact look — tokens, kit and filter menu (restyle 1/5)`. Note in the body that other surfaces still use the old layouts with the new colours until stages 2–5.

### Task 5: Every visual value is themeable (owner, 2026-12-02: "make it themeable", option 1)

The owner asked for the new look to be themeable. Option 1 was chosen: every visual value the kit and the filter menu use becomes a `--ov-*` custom property that a host can override on the theme root, with no new JavaScript API. Ready-made palettes (option 2) are a possible later stage, not this task.

**Files:**
- Modify: `src/styles/officeview.css`:
  - the token blocks
  - the `@theme` map
  - the `[data-ov-theme-root]` base rule (font)
- Modify: `src/styles/tokens.ts`
- Modify: `src/components/ui/kit.ts`
- Modify: `README.md`, the theming section and token table
- Modify: `CHANGELOG.md`, the `[Unreleased]` entry from Task 1
- Test: `tests/ui-theme-foundation.test.tsx`, `tests/ui-kit.test.ts`, `tests/readme-tokens.test.ts`, `tests/browser/ui-restyle-filter.spec.ts`

**Interfaces:**
- Produces the new tokens below. Each has a default and can be overridden by a host on `[data-ov-theme-root]`.
- Colour tokens go in all three blocks: light, dark and system-dark. The others go in the light block only, because they don't vary with the theme.

  | Token | Default | Utility it backs |
  | --- | --- | --- |
  | `--ov-color-destructive` | `#dc2626`, both themes | `ov:bg-destructive` |
  | `--ov-color-on-destructive` | `#ffffff`, both themes | `ov:text-on-destructive` |
  | `--ov-control-height` | `30px` | kit control height and icon-button size |
  | `--ov-radius-item` | `4px` | `ov:rounded-item`, menu rows |
  | `--ov-radius-sheet` | `12px` | `ov:rounded-t-sheet`, bottom sheet top corners |
  | `--ov-font-family` | `system-ui, -apple-system, "Segoe UI", sans-serif` | the theme root's `font-family` |
  | `--ov-text-xs` | `11px` | `@theme` `--text-xs` |
  | `--ov-text-sm` | `12px` | `@theme` `--text-sm` |
  | `--ov-text-base` | `13px` | `@theme` `--text-base`, and the theme root's `font-size` |
  | `--ov-font-weight-medium` | `500` | `@theme` `--font-weight-medium` → `ov:font-medium` |
  | `--ov-font-weight-semibold` | `600` | `@theme` `--font-weight-semibold` → `ov:font-semibold` |

  - White on `#dc2626` is 4.83:1, so it meets AA for text.
  - Mapping the two font weights also fixes `ov:font-medium` and `ov:font-semibold`, which are not emitted today because of `--*: initial`.
- `destructive` and `on-destructive` join `CHROME_TOKENS` after `ring`.
- **Not themeable, on purpose:** the 44 px minimum target on coarse pointers. It is an accessibility floor, not a style. Write that down in the README.
- **Kit changes:**
  - `ov:h-[30px]` and `ov:size-[30px]` become the control-height token.
  - `ov:rounded-[4px]` becomes `ov:rounded-item`.
  - `ov:rounded-t-[12px]` becomes `ov:rounded-t-sheet`.
  - `ov:bg-[#dc2626] ov:text-[#ffffff]` becomes `ov:bg-destructive ov:text-on-destructive`.
  - `ov:font-[500]` becomes `ov:font-medium`; `ov:font-[600]` in FilterDropdown becomes `ov:font-semibold`.
  - After the change, `kit.ts` contains no hex colour and no px value except `0`/`px` widths. The test enforces this.

- [ ] **Step 1: Write the failing tests.**
  - `ui-theme-foundation`: every new token is present with its default, the colour tokens in all three blocks.
  - `ui-kit`:
    - `kit.ts` source has no `#[0-9a-f]{3,8}` and no `\[\d+px\]`.
    - `buttonCls('destructive')` contains `ov:bg-destructive`.
    - Control builders reference the control-height token.
  - `readme-tokens`: the README table lists every new token.
  - `ui-restyle-filter.spec.ts`, new case:
    - A host style `[data-ov-theme-root]{--ov-control-height:36px;--ov-radius-control:2px;--ov-font-family:Georgia,serif}` makes OK 36 ± 1 px high with a 2 px radius, and the menu's computed font-family starts with `Georgia`.
    - A host `--ov-text-base:15px` makes the menu title's font-size 15 px.
- [ ] **Step 2: Confirm they fail.** Run the three jsdom files and the browser spec. Expected: FAIL on the new tokens.
- [ ] **Step 3: Implement** as above. Run `bun run build` and grep `dist/style.css` for every new utility, including `font-medium`, `font-semibold`, `rounded-item`, `rounded-t-sheet`, `bg-destructive` and the control-height utility.
- [ ] **Step 4: Run the checks.**
  - The Task 3 and Task 4 jsdom and browser sets (`ui-*`, `xlsx-viewer-filter-ui`, `xlsx-viewer-visual-review`, pivot tests, `ui-restyle-filter`, `ui-control-polish`, `ui-chrome-geometry`, `ui-motion`, `viewer-layout-shift`) must PASS.
  - `bun run build && bun scripts/eager-budget.ts` must print ≤ 38720.
- [ ] **Step 5: README and CHANGELOG.**
  - README: list the new tokens, and say the coarse 44 px floor is fixed.
  - CHANGELOG: extend the Task 1 entry to name the new tokens: density (`--ov-control-height`), type (`--ov-font-family`, `--ov-text-*`, `--ov-font-weight-*`), radii (`--ov-radius-item`, `--ov-radius-sheet`) and destructive colours.
- [ ] **Step 6: Commit** `feat(ui): make density, type, radii and destructive colour themeable (restyle stage 1)`.

---

## Stage 2: Spreadsheet chrome (PR 2, detailed plan when Stage 1 merges)

- **Toolbar on one row** (`sheet-toolbar`, `SheetNavigator.tsx`):
  - The name box shows the active cell in the chosen address space. Its accessible name becomes `Name box`, a deliberate change. Invalid input shows an inline `alertCls` and also calls `onNotice`, as today.
  - Copy and Print are ghost buttons. Find stays on the right.
  - A ⋯ menu (`menuItemCls`) holds "Cell addresses: Displayed cell / Original cell" and "Reset column sizes".
- **Worksheet tabs strip** under the grid replaces the Worksheet select:
  - `role="tablist"`; arrow keys move between tabs and Enter activates.
  - It scrolls horizontally, with scroll buttons at the ends.
  - Long names truncate, with the full name as the accessible name and the tooltip.
  - It lists exactly the sheets the select lists today.
- **Header lane** buttons (`GridHeaders.tsx`) use `buttonCls('ghost','icon')`.
- **Sort dialog** (`SortDialog.tsx`) uses a dialog-shell layout: title, body, and a right-aligned footer.
- **`ViewerStatus`**, stale marks and resize guide use neutral classes.
- **Kit addition:** a `useMenuKeys` roving-focus hook in `src/components/ui/menu.ts`, shared by the ⋯ menu and later menus.

## Stage 3: Pivot surfaces (PR 3)

- Field menu, page menu, value-settings dialog, group dialog, and the field list (docked panel and bottom sheet) on the kit.
- Chips and the Actions menu use `menuItemCls`.
- Pivot buttons use `buttonCls('ghost','icon')`.
- Remove the inline 44 px targets. Update the pivot tests that pin `style.minHeight` (`tests/xlsx-viewer-pivot-ui.test.tsx:553`, `tests/xlsx-viewer-pivot-field-list.test.tsx:107`) to check the coarse classes, plus a browser coarse case.

## Stage 4: Paged and streamed chrome, presenter window (PR 4)

- `PagedToolbar.tsx`: one row of ghost icon buttons, with page navigation and zoom grouped.
- `MoreMenu.tsx` becomes a kit menu. `PagedStatus.tsx` becomes muted 12 px text.
- The remote views' chrome uses the kit.
- The presenter window's Previous, Next, Pause and Reset buttons use the kit, as far as its stylesheet reaches. There is no new on-slide bar.

## Stage 5: Polish and release prep (PR 5)

- A screenshot sweep of every surface in light and dark, at desktop and phone width.
- Delete the class constants in `controlUi.ts` once nothing imports them, and delete `controlTarget` once no surface uses it.
- README theming section: the new token defaults and `--ov-color-ring`.
- Then the 0.12.0 release flow (release PR, GitHub release, npm, examples bump), with owner approval at each step.
