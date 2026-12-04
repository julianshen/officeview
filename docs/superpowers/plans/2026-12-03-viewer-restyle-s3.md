# Viewer restyle, Stage 3: pivot surfaces Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Put every pivot-table surface on the kit, so it matches the filter menu, toolbar and sort dialog from Stages 1–2 and no control renders without a border. The surfaces are:
- the field menu and page menu
- the PivotTable Fields list
- the value-settings and group dialogs
- the slicer and timeline DOM controls

**Architecture:**
- Reuse `src/components/ui/kit.ts` and `src/components/ui/menu.tsx`.
- Add to the kit: `radioCls`, a dialog-shell set (`dialogBackdropCls`, `dialogPanelCls`, `dialogTitleCls`, `dialogFooterCls`) and `tabCls`.
- Add two colour tokens: `--ov-color-scrim` and `--ov-color-error`.
- Replace the three tokens the value-settings dialog uses but that are never defined.
- Each surface keeps its existing keyboard handling and accessible names.

**Tech Stack:** React 19, Tailwind v4 (prefix `ov`, `--*: initial`; grep `dist/style.css` for every new utility), lucide-react, Vitest (jsdom), Playwright.

**Spec:** `docs/superpowers/specs/2026-12-02-viewer-restyle-shadcn-design.md`.
- Earlier plans:
  - `docs/superpowers/plans/2026-12-02-viewer-restyle-shadcn.md` (Stage 1, rulings R1–R12)
  - `docs/superpowers/plans/2026-12-02-viewer-restyle-s2.md` (Stage 2, rulings S2-R1–R11)
- Recon (file:line map of every pivot control): `.superpowers/sdd/stage3-recon/pivot-recon.md`.

**Branch:** `feature/viewer-restyle-s3`, stacked on `feature/viewer-restyle-s2` (PR #132). Its PR targets `main` once #132 merges; until then, review covers only commits after `6a0c1359`.

## Global Constraints

- **Stages 1–2 constraints:**
  - No new dependency.
  - Eager budget ≤ 38720 (`bun run build && bun scripts/eager-budget.ts`; currently 36854). The kit and menu stay lazy.
  - Every interactive target is at least 44 × 44 on `pointer: coarse`, through kit classes, not inline `controlTarget`.
  - Focus outlines use `outline-ring`.
  - Kit controls declare host-isolation utilities (§6.8, `ui-chrome-geometry.spec.ts:195`).
  - Transitions use `ov:motion-reduce:transition-none`.
  - Text inputs and selects use `border-input` (3:1).
  - Lucide icons are outline only, never `fill={undefined}`.
- **Over the paper:** anything drawn over the paper uses canvas tokens or fixed paper-context colours, never chrome tokens. The paper is white in both themes.
- **Accessible names and keys stay the same.** That covers every name listed in the recon file, including:
  - `PivotTable Fields`, `Choose pivot`, `Move …`, `Actions for …`, `Search fields`, `Search items`, `Select field`, the `Top 10 …` names
  - `Settings tabs`, `Show values as`, `Base field`, `Base item`, `Number Format`, `Custom Name`
  - `Starting at`, `Ending at`, `Number of days`, `By`
  - `Multi-Select unavailable`, `Clear Filter`, `Timeline level`, `Clear timeline selection`
  - `OK`, `Cancel`, `Reset to saved view`, `Show field list`, `Close field list`, `Close`
  - every `data-officeview-ui`, `data-pivot-menu` and `data-pivot-field-list` value
  - the existing Escape and Tab-trap behaviour, and focus return
  - pivot buttons keep `tabIndex -1` (`interactive-viewer-a11y.spec :123, :131`)
- **Deliberate changes, and only these:**
  - (a) Inline 44 px `style.minHeight` and `minWidth` give way to kit coarse classes. Update `tests/xlsx-viewer-pivot-ui.test.tsx:554` and `tests/xlsx-viewer-pivot-field-list.test.tsx:107-108` to assert the coarse classes, as Stage 1 did for the filter.
  - (b) Footers read Cancel, then the primary action (Stage 1 R5).
  - (c) The value-settings tabs get arrow-key roving: ←, →, Home and End move focus and activate. This is automatic activation, because switching tabs is cheap.
- **New tokens** go in all three CSS blocks (light, dark, system-dark), in `THEME_DEFAULTS` (`CHROME_TOKENS`) and in the README table:
  - `--ov-color-scrim`: `rgba(9,9,11,.4)` in light, `rgba(0,0,0,.6)` in dark. It is the backdrop behind modal dialogs and the mobile field list.
  - `--ov-color-error`: `#dc2626` in light, `#f87171` in dark. It is error text. #dc2626 on white is 4.83:1, and #f87171 on #18181b is 6.3:1.

**Controller rulings carried in from planning:**
- **S3-R1:**
  - The value-settings dialog's undefined tokens map to defined ones: `--ov-color-primary` becomes `accent` (the active tab underline), `--ov-color-error` becomes the new `error` token, and `--ov-color-surface-disabled` becomes `hover`.
  - No fallback hex remains.
  - Cost if wrong: the active-tab colour follows the theme accent.
- **S3-R2:** slicer and timeline controls sit on the paper, so they stay in a fixed paper context and don't take chrome tokens.
  - They gain:
    - a 1 px `#8a8886` border, the slicer item border colour;
    - radius `var(--ov-radius-item)`;
    - the ring focus outline;
    - for the `Timeline level` select, a chevron and the input border colour `#8b8b93`.
  - Their fill and text stay fixed light colours, as the workbook draws them.
  - Cost if wrong: the controls don't darken in dark mode, which matches the white paper they sit on.
- **S3-R3:** the pivot menu shell renders inside the host `grid-popup` panel. The shell adds no second border, shadow or radius on desktop; only the bottom sheet uses `panelCls('sheet')`. Cost if wrong: none.

## Review Focus

1. **Dark mode:**
   - Every pivot dialog and menu is readable.
   - No control falls back to a light-theme hex.
   - Slicer and timeline controls stay legible on the white paper (Tasks 3 and 4).
2. **Phone (390 px, coarse):**
   - The field list's bottom sheet and the field menu's bottom sheet keep 44 px targets.
   - Their footers stay on screen.
   - The scrim covers the page (Tasks 1 and 2).
3. **Keyboard:**
   - The value-settings tabs rove with arrows.
   - The Tab traps in the dialogs still contain focus, now that the controls are restyled. The group dialog's trap must include checkboxes; today it only includes button and input.
   - Escape returns focus to the opener (Task 3).
4. **No borderless controls:** every `select`, text `input`, checkbox, radio and button in the pivot files has a visible boundary, or is a ghost button with a hover state (all tasks).
5. **Long field names** (60 characters) in the field list chips, the Move and Actions selects, and the menu titles truncate without overflowing the panel (Tasks 1 and 2).

---

### Task 1: Kit additions, plus the field menu and page menu

**Files:**
- Modify:
  - `src/components/ui/kit.ts`: add `radioCls`, `dialogBackdropCls`, `dialogPanelCls`, `dialogTitleCls`, `dialogFooterCls` and `tabCls`.
  - `src/styles/officeview.css` and `src/styles/tokens.ts`: the `scrim` and `error` tokens.
  - `README.md`: the token table.
  - `src/components/xlsx/pivot/PivotFieldMenu.tsx`, which includes `PivotMenuShell` and `MenuButton`.
  - `src/components/xlsx/pivot/PivotPageMenu.tsx`.
- Test: `tests/ui-kit.test.ts`, `tests/ui-theme-foundation.test.tsx`, `tests/readme-tokens.test.ts`, `tests/xlsx-viewer-pivot-ui.test.tsx`.

**Interfaces:**

```ts
export const radioCls: string            // like checkboxCls: 16 px native radio, accent-accent, focusRing, disabled
export const dialogBackdropCls: string   // fixed inset-0, bg-scrim, flex center, z above viewer chrome
export const dialogPanelCls: string      // panelCls('popover') + p-4, w-[min(480px,calc(100vw-16px))], max-h-[85dvh], overflow-y-auto
export const dialogTitleCls: string      // text-base font-semibold text-text
export const dialogFooterCls: string     // sticky bottom, flex justify-end gap-2, border-t border-border, bg-surface, pt-3 (+ safe-area pb)
export function tabCls(active: boolean): string  // ghost tab: h control, px-3, text-sm; active: text-text + 2 px bottom border accent; idle: text-muted hover:text-text
```

- **The menu shell:**
  - Desktop: no panel classes (S3-R3), padding `p-2`.
  - Bottom sheet: `panelCls('sheet')`.
  - The `h2` title uses `dialogTitleCls` with `ov:truncate`.
- **Controls:**
  - `MenuButton` uses `buttonCls('default')` when primary, and `buttonCls('ghost')` for list actions such as Clear filter, Reset to saved view and Show field list.
  - The footer reads Cancel (`buttonCls('outline')`), then OK.
  - Inputs use `inputCls`, selects `selectCls`, checkboxes `checkboxCls` (R1 row labels with `menuItemCls`), and the page-menu radios `radioCls` in rows.
  - Group wrappers and legends use `sectionLabelCls`. `<p role="alert">` uses `alertCls` with `ov:text-error`.
  - Remove `controlTarget` and the `CONTROL_*` imports from both files.

- [ ] **Step 1: Write the failing tests.**
  - `ui-kit`:
    - `radioCls` has a focus ring and no 30 px height.
    - The dialog classes use `bg-scrim` and `panelCls`.
    - `tabCls(true)` contains `border-accent`, and `tabCls(false)` does not.
  - Theme foundation and readme-tokens: `scrim` and `error` are present in all three blocks with the defaults above.
  - Pivot UI:
    - Rewrite `:554` so every button in the Region menu has `ov:coarse:min-h-11` and no inline `minHeight`.
    - The page-menu radios have `radioCls`.
    - The footer order is Cancel, then OK.
    - A 60-character field name truncates the menu title (`ov:truncate`, plus `title` set to the full name).
- [ ] **Step 2: Confirm they fail.** Run `bunx vitest run tests/ui-kit.test.ts tests/ui-theme-foundation.test.tsx tests/readme-tokens.test.ts tests/xlsx-viewer-pivot-ui.test.tsx`. Expected: FAIL.
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.** The four files above, `tests/xlsx-viewer-pivot*.test.tsx`, `tests/ui-*`, tsc, the eager budget, and the build CSS grep must PASS.
- [ ] **Step 5: Commit** `feat(xlsx-pivots): pivot field and page menus on the kit; scrim and error tokens (restyle stage 3)`.

### Task 2: PivotTable Fields list

**Files:**
- Modify: `src/components/xlsx/pivot/PivotFieldList.tsx`
- Test: `tests/xlsx-viewer-pivot-field-list.test.tsx`, `tests/browser/ui-restyle-pivots.spec.ts` (new)

**Interfaces:** consumes the Task 1 kit additions.
- **Docked:** the section is `ov:bg-surface ov:border-l ov:border-border`, 300 px wide, with no inline colours.
- **Mobile:** the backdrop is `dialogBackdropCls`-style using `--ov-color-scrim` (replacing inline `#0005`), and the sheet uses `panelCls('sheet')`.
- **Header row:** the title "PivotTable Fields" (`dialogTitleCls`) and "Close field list" (`buttonCls('ghost','icon')`, Lucide `X`).
- **"Choose pivot"** uses `selectCls`, full width.
- **"Search fields"** uses `inputCls` with a leading search icon, as the filter menu does.
- **Field rows** are `menuItemCls` labels with a `checkboxCls` checkbox. The field name is `ov:truncate` with `title`.
- **Area drop zones** (Filters, Columns, Rows, Values): each `fieldset` gets a `sectionLabelCls` legend and a `ov:rounded-control ov:border ov:border-dashed ov:border-border ov:p-1` body.
- **Chips** are `buttonCls('outline','sm')`-styled draggable rows. The name truncates. The Move and Actions selects inside a chip use `selectCls` and keep `maxWidth` 130 as a class.
- **Footer** (`dialogFooterCls` on mobile, a plain row when docked): "Reset to saved view" (`buttonCls('ghost')`), then "Close" (`buttonCls('outline')`).
- Remove `controlTarget` and the `CONTROL_*` imports.

- [ ] **Step 1: Write the failing tests.**
  - jsdom:
    - Every `select` and text `input` has `ov:border-input`.
    - Field checkboxes have `checkboxCls`.
    - Rewrite `:107-108` to assert the coarse classes instead of inline sizes.
  - Browser (`ui-restyle-pivots.spec.ts`), on the pivot demo sample (`sales-pivot.xlsx`, generated by `bun run site:samples`) or the existing pivot fixture used by `xlsx-pivots` specs:
    - Docked at 1280: no control has a computed `border-style: none` unless it's a ghost button with a hover background.
    - Phone, 390 coarse: every target is at least 44 px, the footer is in the viewport, and the backdrop's computed background equals `--ov-color-scrim`.
    - Dark mode: the panel background equals `--ov-color-surface` (rgb 24,24,27).
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.** The field-list, pivot-ui and pivot-value-settings tests; browser `ui-restyle-pivots`, `xlsx-pivots*` specs and `ui-host-isolation`; tsc; the eager budget. All must PASS.
- [ ] **Step 5: Commit** `feat(xlsx-pivots): PivotTable Fields list on the kit (restyle stage 3)`.

### Task 3: Value-settings and group dialogs

**Files:**
- Modify: `src/components/xlsx/pivot/PivotValueSettingsDialog.tsx`, `src/components/xlsx/pivot/PivotGroupDialog.tsx`
- Test: `tests/xlsx-viewer-pivot-value-settings.test.tsx`, `tests/xlsx-viewer-pivot-group.test.tsx`, `tests/browser/ui-restyle-pivots.spec.ts`

**Interfaces:** consumes the Task 1 dialog classes, `tabCls`, `radioCls`, and `useRovingFocus` from `menu.tsx`.

- **Both dialogs:**
  - The backdrop uses `dialogBackdropCls`, the panel `dialogPanelCls`, and the title `dialogTitleCls`.
  - The footer uses `dialogFooterCls`, with Cancel (`buttonCls('outline')`) then OK (`buttonCls('default')`).
  - Every input uses `inputCls`, every select `selectCls`, every checkbox `checkboxCls` in R1 rows, and every radio `radioCls` in rows.
  - Fieldsets have a `sectionLabelCls` legend and `ov:border-0`.
  - Errors use `alertCls ov:text-error`, keeping `role="alert"`.
  - Remove the inline colours and `controlTarget`.
- **Value settings:**
  - "Settings tabs" is a row of `tabCls(active)` tab buttons with `useRovingFocus(…, { orientation: 'horizontal', selector: '[role=tab]' })`. Arrow keys move focus and also select the tab, which is automatic activation (deliberate change c).
  - The disabled Source Name input uses `inputCls` with `ov:bg-hover` (S3-R1).
  - "Base item" keeps its own ↑/↓ handler.
- **Group dialog:** the Tab trap's focusable selector becomes `button, input, select, [tabindex]:not([tabindex="-1"])`, so checkboxes stay inside the trap (Review Focus 3).

- [ ] **Step 1: Write the failing tests.**
  - Value settings:
    - ArrowRight on the focused first tab moves focus and selection to the second tab. Home and End work.
    - The disabled Source Name has no inline background.
    - No element has an inline `var(--ov-color-primary` or `var(--ov-color-error` reference.
    - The radios have `radioCls`.
  - Group:
    - OK and Cancel have kit button classes, in the order Cancel then OK.
    - The checkboxes have `checkboxCls`.
    - Shift+Tab from the first control wraps to the last checkbox or button inside the dialog.
  - Browser, dark mode: the value-settings panel background is rgb(24,24,27), the active tab's underline equals `--ov-color-accent`, and the error text colour equals `--ov-color-error`. Trigger an error with an invalid custom name, or another known refusal path from the existing tests.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.** The value-settings, group and pivot-ui tests; browser `ui-restyle-pivots` and `xlsx-pivots*`; tsc; the eager budget. All must PASS.
- [ ] **Step 5: Commit** `feat(xlsx-pivots): value settings and group dialogs on the kit (restyle stage 3)`.

### Task 4: Slicer and timeline DOM controls (S3-R2)

**Files:**
- Modify: `src/components/xlsx/pivot/SlicerLayer.tsx`, `src/components/xlsx/pivot/TimelineLayer.tsx`
- Test: `tests/xlsx-pivots-slicer-controls.test.tsx`, `tests/xlsx-pivots-timeline-controls.test.tsx`, `tests/browser/ui-restyle-pivots.spec.ts`

**Interfaces:** none new.
- **"Multi-Select unavailable" and "Clear Filter"** (`SlicerLayer.tsx:106-110`):
  - Inline `border: 1px solid #8a8886`, `borderRadius: var(--ov-radius-item)`, the existing fills.
  - The focus outline uses the `focusRing` classes (`outline-ring`).
- **"Timeline level" select** (`TimelineLayer.tsx:135`):
  - Inline `border: 1px solid #8b8b93`, background `#ffffff`, colour `#242424`, `borderRadius: var(--ov-radius-item)`.
  - Add `ov:select-chevron` for the chevron, and `focusRing`.
- **"Clear timeline selection":** the radius becomes `var(--ov-radius-item)`, and `focusRing` is added. It keeps its `#888` border.
- **Slicer item buttons** keep their workbook-drawn styles. Only `focusRing` is added, for keyboard users.

- [ ] **Step 1: Write the failing tests.**
  - jsdom: the four controls' inline borders are as above, and each has the `focusRing` outline class.
  - Browser, dark mode: the "Timeline level" select's computed background is rgb(255,255,255), and its border is rgb(139,139,147). It stays legible on the white paper.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.** The slicer and timeline tests; browser `ui-restyle-pivots`, `xlsx-pivots*` and `interactive-viewer-a11y`; tsc. All must PASS.
- [ ] **Step 5: Commit** `feat(xlsx-pivots): slicer and timeline controls get borders and focus rings (restyle stage 3)`.

### Task 5: Stage evidence (the controller opens the PR)

- [ ] **Screenshots,** in light and dark, at 1280 px and 390 px with touch: the pivot demo's field menu, page menu, field list (docked and bottom sheet), value-settings dialog (two tabs), group dialog, slicer and timeline. Save them as `evidence/s3-*.png` in the plan workspace. Record console errors and warnings, and flag any borderless or illegible control.
- [ ] **Gates:**
  - `stop-gate --all`
  - The eager budget.
  - The full jsdom suite, with failures classified against the known list: corpus ENOENT, `slideshow-screens` popup, and the load-only flakes `xlsx-viewer-worker-overflow`, `ui-canvas-theme` and `xlsx-viewer-paged-viewer` "unknown rows paint pending".
