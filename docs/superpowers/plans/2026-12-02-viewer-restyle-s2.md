# Viewer restyle, Stage 2: spreadsheet chrome Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Put the interactive spreadsheet viewer's chrome on the Stage 1 kit:
- a one-row toolbar with a name box and a ⋯ menu
- worksheet tabs under the grid
- a compact sort dialog and header buttons
- canvas-safe colours on everything drawn over the paper

**Architecture:** Reuse `src/components/ui/kit.ts` (class builders). Add one lazy React helper module, `src/components/ui/menu.tsx`, for the popover menu and roving focus. Tasks change `SheetNavigator.tsx`, the toolbar block in `InteractiveSheetDoc.tsx` (about lines 3490–3575), `SortDialog.tsx`, `GridHeaders.tsx`, `GridSemantics.tsx` and `sheetResize.tsx`.

**Tech Stack:** React 19, Tailwind v4 (prefix `ov`, `--*: initial` theme: grep `dist/style.css` for every new utility), lucide-react, Vitest (jsdom), Playwright (`playwright.viewer.config.ts`).

**Spec:** `docs/superpowers/specs/2026-12-02-viewer-restyle-shadcn-design.md`. Stage 1 plan, for the kit API and rulings R1–R12: `docs/superpowers/plans/2026-12-02-viewer-restyle-shadcn.md`.

## Global Constraints

- **Stage 1 constraints still apply:**
  - No new dependency.
  - Eager budget ≤ 38720 (`bun run build && bun scripts/eager-budget.ts`; main is at 36853).
  - Kit and menu code is imported only from lazy modules.
  - Every interactive target is at least 44 × 44 on `pointer: coarse`.
  - Focus outlines use `outline-ring`.
  - Kit controls declare host-isolation utilities (the §6.8 rule, `ui-chrome-geometry.spec.ts:195`).
  - Transitions use `ov:motion-reduce:transition-none`.
  - Text inputs and selects use `border-input`.
  - Lucide icons are outline only and never get `fill={undefined}`.
- **Anything drawn over the paper uses canvas tokens, never chrome tokens.** The paper is white in both themes, and the chrome accent is near-white in dark mode. The canvas tokens are `selection`, `selection-fill`, `find`, `find-active`, `text-selection`, `pending`, `pending-text` and `freeze`.
- **Accessible names stay the same.** That covers `Go To cell`, `Go To`, `Copy selection`, `Print`, `Reset sizes`, `Search document`, `Next match`, `Previous match`, `Pivot fields`, `Sort worksheet`, every SortDialog control name, `Cycle sort column X`, `Filter column X — …`, `More sort options for X` and `Actions for column X`.
  - This overrides the spec's "Name box" wording. Ruling S2-R1 below explains why.
- **Deliberate changes, and only these:**
  - The `Worksheet` select becomes a tab list.
  - The `Address space` select becomes a radio group inside the ⋯ menu, with the same label and option names.
- **Layout stability:** `tests/browser/viewer-layout-shift.spec.ts` must stay green. The grid pane's measured size must not jump when a sheet loads.
- **Chrome-size baselines** (`tests/browser/fixtures/chrome-sizes.main.raw-*.json`, read by `ui-chrome-geometry.spec.ts`):
  - Regenerate them only through that spec's own update path.
  - List every changed key in the task report.
  - WebKit baselines cannot be generated locally. Leave them and say so; CI or the owner regenerates them.

**Controller rulings carried in from planning:**

- **S2-R1:** The name box keeps the accessible name `Go To cell` and keeps a visible `Go To` button: a ghost icon button with Lucide `CornerDownLeft`, `aria-label="Go To"`, at the box's right edge.
  - The 29 and 23 test files that use those names don't churn.
  - The button also helps touch users whose keyboards have no obvious Enter key.
  - Cost if wrong: one extra icon button.
- **S2-R2:** "Reset sizes" keeps its name and moves into the ⋯ menu as a menu item with the same text. Cost if wrong: none.
- **S2-R3:** The tabs list exactly the sheets the `Worksheet` select lists today: `doc.sheets` in order, which the stream manifest has already filtered to visible sheets. This plan adds no hidden-sheet filtering. Cost if wrong: a hidden sheet shows as a tab, as it already shows in the select today.
- **S2-R4:** Tabs use manual activation. Arrow keys, Home and End move focus. Enter or Space activates and switches the sheet. Switching a large sheet is expensive, so it isn't triggered by arrowing.

## Review Focus

1. **Many or long sheet names:** a workbook with 40 sheets, or a 60-character name, keeps the tabs strip on one row. The strip scrolls, the active tab scrolls into view, and long names truncate with the full name as the accessible name and tooltip (Task 2).
2. **Dark mode over paper:** the stale mark, resize guide and resize label stay visible in dark mode. They must use canvas tokens (Task 4).
3. **A narrow pane (≤ 600 px, phone):**
   - The one-row toolbar must not overflow horizontally.
   - The name box and Find shrink before anything is cut off.
   - The ⋯ menu stays inside the viewport.
   - (Task 3)
4. **Address-space round trip:** choosing "Original cell" in the ⋯ menu, then typing `B2` in the name box and pressing Enter, navigates in source coordinates, exactly as the old select did. Reopening the menu shows the choice checked (Task 3).
5. **Stream mode:**
   - A streamed workbook shows the same tabs, toolbar and ⋯ menu.
   - "Reset sizes" appears in the menu only when it appears today (`!stream || streamText`).
   - Remote print UI (`props.remoteChrome?.toolbar`) still renders.
   - (Task 3)

---

### Task 1: Menu primitive and the stale-mark colour fix

**Files:**
- Create: `src/components/ui/menu.tsx`
- Modify: `src/components/xlsx/GridSemantics.tsx` (stale mark, about line 441)
- Test: `tests/ui-menu.test.tsx`, `tests/ui-kit.test.ts` (the eager guard extends to `menu.tsx`)

**Interfaces:**
- Produces:

```ts
export interface MenuProps {
  label: string                       // accessible name of the role="menu" element
  trigger: (props: { ref: React.Ref<HTMLButtonElement>; 'aria-haspopup': 'menu'; 'aria-expanded': boolean; 'aria-controls': string; onClick: () => void; onKeyDown: (e: React.KeyboardEvent) => void }) => React.ReactElement
  children: React.ReactNode          // MenuItem / MenuRadioGroup / MenuSeparator / MenuLabel
  align?: 'start' | 'end'            // default 'end'
}
export function Menu(props: MenuProps): React.ReactElement
export function MenuItem(props: { onSelect: () => void; disabled?: boolean; icon?: React.ReactNode; description?: string; children: React.ReactNode }): React.ReactElement   // role="menuitem"
export function MenuRadioGroup<T extends string>(props: { label: string; value: T; onChange: (v: T) => void; options: readonly { value: T; label: string }[] }): React.ReactElement  // role="group" aria-label=label, items role="menuitemradio" aria-checked
export function MenuSeparator(): React.ReactElement   // role="separator", separatorCls
export function MenuLabel(props: { children: React.ReactNode }): React.ReactElement     // sectionLabelCls, aria-hidden
export function useRovingFocus(container: React.RefObject<HTMLElement | null>, opts: { selector: string; orientation: 'vertical' | 'horizontal'; loop?: boolean }): (e: React.KeyboardEvent) => void
```

- **Behaviour of the menu:**
  - The panel uses `panelCls('popover')`.
  - Its position is absolute under the trigger, aligned by `align`, and clamped to stay inside the viewport.
  - Opening it focuses the first enabled item. ↑ and ↓ move, Home and End jump, and focus loops.
  - Enter or Space activates an item. Activating a `MenuItem` closes the menu and returns focus to the trigger. Activating a radio item changes the value and also closes the menu.
  - Escape closes the menu and returns focus. Tab closes it without moving focus back. A click outside closes it.
  - Items use `menuItemCls`.
- **The stale mark** uses `var(--ov-color-find-active)` instead of `var(--ov-color-accent, #0f6cbd)`.

- [ ] **Step 1: Write the failing tests** in `tests/ui-menu.test.tsx`:

```ts
it('opens on click, focuses the first item, arrows move, Escape closes and refocuses the trigger', …)
it('Enter on a MenuItem calls onSelect, closes, and refocuses the trigger', …)
it('MenuRadioGroup exposes menuitemradio with aria-checked and changes value on activation', …)
it('disabled items are skipped by arrow keys and do not fire', …)
it('outside pointerdown closes without firing', …)
it('useRovingFocus horizontal: ArrowRight/ArrowLeft/Home/End move focus among selector matches, looping', …)
```

  Also add to `tests/xlsx-viewer-visual-review.test.tsx`, or the test that owns the stale mark: the mark's inline background is `var(--ov-color-find-active)`. In `tests/ui-kit.test.ts`, check that `src/components/ui/menu.tsx` is not in the eager graph.
- [ ] **Step 2: Confirm they fail.** Run `bunx vitest run tests/ui-menu.test.tsx tests/ui-kit.test.ts`. Expected: FAIL, because the module is missing.
- [ ] **Step 3: Implement** `menu.tsx` and the stale-mark colour.
- [ ] **Step 4: Run the checks.**
  - `bunx vitest run tests/ui-menu.test.tsx tests/ui-kit.test.ts tests/ui-*.test.tsx`
  - `bunx tsc --noEmit`
  - The eager budget (≤ 38720)
  - Expected: PASS.
- [ ] **Step 5: Commit** `feat(ui): menu primitive and roving focus; stale mark uses a canvas colour (restyle stage 2)`.

### Task 2: Worksheet tabs

**Files:**
- Create: `src/components/xlsx/SheetTabs.tsx`
- Modify:
  - `src/components/xlsx/SheetNavigator.tsx`: remove the Worksheet select and its `sheets`, `activeSheetId` and `onSheetChange` props.
  - `src/components/xlsx/InteractiveSheetDoc.tsx`: mount `SheetTabs` below the grid pane; stop passing sheet props to the navigator.
- Create: `tests/helpers/sheet-tabs.ts`
- Test: `tests/xlsx-viewer-sheet-tabs.test.tsx`, plus a mechanical migration of every test that drives the `Worksheet` select.

**Interfaces:**
- Consumes `useRovingFocus` (Task 1).
- Produces:

```ts
export interface SheetTabsProps { sheets: readonly { id: string; name: string }[]; activeSheetId: string; onSheetChange: (id: string) => void; disabled?: boolean }
export function SheetTabs(props: SheetTabsProps): React.ReactElement
// tests/helpers/sheet-tabs.ts
export function chooseSheet(ui: { getByRole: typeof screen.getByRole }, name: string): Promise<void>   // clicks the tab named `name`
```

- **Markup:**
  - The wrapper is `<div data-officeview-ui="sheet-tabs">`.
  - Inside it is a `role="tablist"` with `aria-label="Worksheets"` and horizontal orientation.
  - Each tab is a `button role="tab"` with `aria-selected` and `tabIndex` 0 for the active tab, −1 for the others. Its accessible name is the sheet name, and `title` is the sheet name too.
  - The active tab is raised: `bg-surface`, a border, `shadow-rest`, `font-medium`. Inactive tabs are ghost buttons in `text-muted`.
  - Height is the control height. Tabs truncate at a max width of 200 px.
  - The strip scrolls with `overflow-x: auto` and hides its scrollbar.
  - Ghost icon buttons "Scroll tabs left" and "Scroll tabs right" (`ChevronLeft` and `ChevronRight`) appear only when the strip overflows.
  - The active tab is scrolled into view when the active sheet changes.
- **Activation** follows S2-R4.
- **Placement:** the strip sits under the grid pane, inside the viewer, as a non-overlapping row that the pane's height calculation subtracts. With a single sheet, the strip still renders, to match Excel; the layout-shift spec must stay green.

- [ ] **Step 1: Write the failing tests** in `tests/xlsx-viewer-sheet-tabs.test.tsx`:

```ts
it('renders one tab per sheet in order with the active one selected', …)            // role tab, aria-selected
it('clicking a tab switches the sheet (grid shows the other sheet\'s cells)', …)
it('ArrowRight moves focus without switching; Enter switches', …)                     // S2-R4
it('a 60-character name truncates visually but keeps the full accessible name and title', …)
it('there is no Worksheet select any more', () => expect(ui.queryByRole('combobox', { name: 'Worksheet' })).toBeNull())
```

- [ ] **Step 2: Confirm they fail.** Run `bunx vitest run tests/xlsx-viewer-sheet-tabs.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement** `SheetTabs` and mount it.
- [ ] **Step 4: Migrate the tests.**
  - Run `grep -rln "name: 'Worksheet'\|name: \"Worksheet\"\|\\[aria-label=Worksheet\\]\|aria-label=\"Worksheet\"" tests`.
  - Replace each select interaction with `chooseSheet(ui, '<name>')` in jsdom, or `page.getByRole('tab', { name })` in browser specs.
  - Replace each assertion on the select's value with an assertion on the selected tab.
  - Change nothing else in those tests. List every file in the report.
- [ ] **Step 5: Run the checks.**
  - Run the migrated files, `tests/xlsx-viewer-*.test.tsx` and `tests/stream/remote-sheet-view.test.tsx`.
  - Run browser `interactive-viewer*.spec.ts`, `viewer-layout-shift.spec.ts` and `ui-sheet-touch.spec.ts`.
  - Run tsc and the eager budget.
  - Expected: PASS.
- [ ] **Step 6: Commit** `feat(xlsx-viewer): worksheet tabs under the grid (restyle stage 2)`.

### Task 3: The one-row toolbar

**Files:**
- Modify:
  - `src/components/xlsx/SheetNavigator.tsx`: it becomes the name box only.
  - `src/components/xlsx/InteractiveSheetDoc.tsx`: the toolbar block, about lines 3490–3575.
  - `src/components/viewerControls.tsx`: only if the `'inline'` SearchBar variant needs the kit classes.
- Create: `tests/helpers/address-space.ts`
- Test: `tests/xlsx-viewer-toolbar.test.tsx`, plus migration of the 7 files that drive the `Address space` select.

**Interfaces:**
- Consumes `Menu`, `MenuItem`, `MenuRadioGroup`, `MenuSeparator` and `MenuLabel` (Task 1), and the kit.
- Produces:

```ts
// SheetNavigator props after this task:
export interface SheetNavigatorProps { documentId: string; activeSheetId: string; activeCell: string; space: 'display' | 'source'; onNavigate: (r: NavigatorRequest) => void; onNotice?: (m: string) => void; disabled?: boolean }
// `space` is lifted to InteractiveSheetDoc state (default 'display'), set by the ⋯ menu's MenuRadioGroup.
// tests/helpers/address-space.ts
export async function chooseAddressSpace(ui: …, option: 'Displayed cell' | 'Original cell'): Promise<void>  // opens "More sheet actions", picks the radio
```

- **Toolbar row, left to right:**
  1. **Name box:**
     - A `<form>` holding an `inputCls` text input 96 px wide, named `Go To cell`, with placeholder `A1`, `maxLength` 16 and the `ov:font-mono`-free tabular-nums style. Then the `Go To` icon button (S2-R1).
     - While not focused, the input shows `activeCell`: the active cell formatted A1 in the chosen space, computed in `InteractiveSheetDoc` with the existing mapping that `navigatorRequestFromA1` inverts. It is `''` when there is no selection.
     - While focused, the input is free text. Enter or the button navigates. Escape and blur revert it to `activeCell`.
     - An invalid address shows the existing message (`Enter a valid cell address through XFD1048576.`) in an `alertCls` `role="alert"` popover under the box, and still calls `onNotice`.
  2. A vertical separator.
  3. Ghost buttons (`buttonCls('ghost')`, icon plus label, label `ov:coarse:sr-only` as today):
     - `Copy selection`
     - `Cancel copy`, shown only while copying
     - `Print`
     - the remote print UI slot, unchanged
     - `Pivot fields` (an `aria-expanded` toggle; on-state `bg-hover`)
     - `Value field settings…`
     - Visibility rules are exactly today's.
  4. A spacer.
  5. The docked zoom group, if docked today, restyled with `buttonCls('ghost','icon')`.
  6. **Search:** the existing `SearchBar` with `variant="inline"`. Its input uses `inputCls`, and Previous and Next match are `buttonCls('ghost','icon')`.
     - It becomes inline in the toolbar and is no longer absolutely positioned.
     - Its names and keys are unchanged.
  7. **The ⋯ menu:**
     - The trigger is `buttonCls('ghost','icon')` with `aria-label="More sheet actions"` and the Lucide `Ellipsis` icon.
     - The menu contains:
       - `MenuLabel` "Cell addresses"
       - `MenuRadioGroup` with label `Address space`, options `Displayed cell` and `Original cell`
       - `MenuSeparator`
       - `MenuItem` `Reset sizes`, disabled unless `resized`, with the existing `aria-description` text as `description`. It is shown only when it is shown today.
- **The container:**
  - `ov:flex ov:items-center ov:gap-1 ov:px-2 ov:h-[calc(var(--ov-control-height)+12px)] ov:bg-chrome ov:border-b ov:border-border`, with no wrap. On a coarse pointer the height follows the 44 px targets.
  - Overflow priority at narrow widths:
    - Search's input shrinks to a minimum of 120 px, then collapses to an icon button that expands it.
    - The name box shrinks to 72 px.
    - The toolbar never scrolls horizontally.
- **Leftovers:** remove SheetNavigator's local `controlCls`, `fieldCls`, `selectCls` and the inline 44 px styles. The kit's coarse classes replace them.

- [ ] **Step 1: Write the failing tests** in `tests/xlsx-viewer-toolbar.test.tsx`:

```ts
it('the toolbar is one row: name box, actions, search, More sheet actions — in that DOM order', …)
it('the name box shows the active cell (click C4 → "C4") and Enter on "B2" navigates there', …)
it('Original cell in the ⋯ menu makes the name box navigate in source coordinates (sorted sheet: B2 source ≠ B2 displayed)', …)  // Review Focus 4
it('reopening the ⋯ menu shows the chosen address space checked', …)
it('Reset sizes is a disabled menu item until a column is resized, then resets', …)
it('stream mode: Reset sizes appears only with streamText; remoteChrome toolbar still renders', …)  // Review Focus 5
it('an invalid address shows the alert and calls onNotice', …)
it('no Address space select remains', () => expect(ui.queryByRole('combobox', { name: 'Address space' })).toBeNull())
```

- [ ] **Step 2: Confirm they fail.** Run `bunx vitest run tests/xlsx-viewer-toolbar.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement** the toolbar row, the name box and the menu.
- [ ] **Step 4: Migrate the tests.** Change the 7 `Address space` files to `chooseAddressSpace`. Change tests that click `Reset sizes` as a toolbar button to open the ⋯ menu first, with a helper in the same file. Change nothing else, and list the files.
- [ ] **Step 5: Run the browser checks.**
  - Add `tests/browser/ui-restyle-toolbar.spec.ts`:
    - At 1280 px, the toolbar is one row whose height equals control height + 12 ± 1 px.
    - At 390 px with touch, the toolbar doesn't scroll horizontally, every target is at least 44 px, and the open ⋯ menu stays inside the viewport (Review Focus 3).
    - In dark mode, the name box border is `rgb(113, 113, 122)`.
  - Run that spec, `ui-chrome-geometry` (regenerate the Chromium baseline through its update path and list the changed keys), `interactive-viewer*.spec.ts`, `viewer-layout-shift`, `ui-sheet-touch` and `ui-host-isolation`.
- [ ] **Step 6: Run the full check set.** The jsdom `xlsx-viewer-*`, `ui-*` and `stream/*` sets, tsc and the eager budget must PASS.
- [ ] **Step 7: Commit** `feat(xlsx-viewer): one-row toolbar with name box and More sheet actions menu (restyle stage 2)`.

### Task 4: Sort dialog, header buttons, status line, resize

**Files:**
- Modify: `src/components/xlsx/SortDialog.tsx`, `src/components/xlsx/GridHeaders.tsx` (`columnActions` and the header-actions panel), `src/components/xlsx/ViewerStatus.tsx`, `src/components/xlsx/sheetResize.tsx`
- Test: `tests/xlsx-viewer-sort-ui.test.tsx`, `tests/xlsx-viewer-resize.test.tsx`, `tests/browser/ui-restyle-toolbar.spec.ts` (extend)

**Interfaces:**
- Consumes the kit only. There are no new exports.
- **Sort dialog,** in the dialog-shell layout:
  1. Title row: `h2` "Sort worksheet" (`text-base font-semibold`), with the subtitle "View-only sort; formulas unchanged." as `footnoteCls`.
  2. Each level is a row, `ov:flex ov:items-center ov:gap-2`, with a `Level N` `sectionLabelCls` label:
     - the Column input (`inputCls`)
     - the Direction select (`selectCls`)
     - Move level up, Move level down and Remove level as `buttonCls('ghost','icon')` with `ChevronUp`, `ChevronDown` and `X`, keeping the names `Move level N up`, `Move level N down` and `Remove level N`
     - Keep the `<fieldset>`/`<legend>` semantics, with the legend shown as the label.
  3. `Add level` is a `buttonCls('ghost','sm')` with a `Plus` icon.
  4. The checkboxes are R1-style rows.
  5. `Retry range` is `buttonCls('outline','sm')`. Messages are `alertCls` and `footnoteCls`.
  6. A sticky footer, right-aligned: Cancel (`buttonCls('outline')`), then OK (`buttonCls('default')`).
  - Remove `controlTarget` and the `CONTROL_*` imports from SortDialog.
- **Header buttons:**
  - `columnActions` uses `buttonCls('ghost','icon')`. Sorted or filtered state uses `ov:text-text` plus a 2 px `--ov-color-accent` dot under the icon, not `text-accent` colouring, because the neutral accent reads as plain text.
  - QUIET, sizes and names are unchanged.
  - The header-actions disclosure panel uses `panelCls('popover')`, and its buttons use `menuItemCls`.
- **ViewerStatus:**
  - `ov:text-sm ov:text-muted ov:bg-chrome ov:border-t ov:border-border`.
  - No change to its geometry: `STATUS_BAR_HEIGHT` stays.
- **sheetResize** (all drawn over paper):
  - `GUIDE` becomes `var(--ov-color-selection)`.
  - The label pill becomes `var(--ov-color-selection)` with `#ffffff` text. White on #107c41 is 5.3:1. Its font becomes `12px var(--ov-font-family)`, its radius `var(--ov-radius-item)` and its padding `1px 4px`.
  - The touch row-handle fallback `#f3f4f6` is removed: it uses `var(--ov-color-header)` only.

- [ ] **Step 1: Write the failing tests.**
  - Sort UI: the footer order is Cancel then OK, and buttons have no inline `minHeight` but do have the coarse classes. Update the old pins at `xlsx-viewer-sort-ui.test.tsx:107` and `:220-221` to check the coarse classes instead; this is deliberate, the Stage 1 rule.
  - Resize: the guide's background is `var(--ov-color-selection)`.
  - Browser, dark mode: the resize guide's computed colour is `rgb(16, 124, 65)`, and the stale mark's is `rgb(202, 80, 16)` (Review Focus 2).
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.** The sort-ui, resize, `ui-*` and visual-review tests; browser `ui-restyle-toolbar`, `ui-control-polish`, `interactive-viewer-resize`, `ui-chrome-geometry` and `ui-host-isolation`; tsc; and the eager budget must all PASS.
- [ ] **Step 5: Commit** `feat(xlsx-viewer): sort dialog, header buttons, status and resize on the kit (restyle stage 2)`.

### Task 5: Stage evidence (the controller opens the PR)

- [ ] **Step 1: Screenshots.** On the site dev server (`demos/#ledger` and `demos/#pivot`), in light and dark, at 1280 px and 390 px with touch, capture:
  - the toolbar
  - the ⋯ menu open
  - the tabs strip
  - the sort dialog
  - the header buttons on hover
  - a resize in progress

  Save them to the plan workspace's `evidence/s2-*.png`, and keep the Stage 1 "after" shots for comparison. Record console errors and warnings.
- [ ] **Step 2: Gates.** Run `~/.claude/trust-kit/hooks/stop-gate.sh --all` and the eager budget. Run the full jsdom suite, and classify its failures against the known environmental list: missing corpus files, `slideshow-screens` popup, and the `xlsx-viewer-worker-overflow` load flake.
- [ ] **Step 3: Report** the results. The controller writes the PR (evidence-pr).
