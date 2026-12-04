# Viewer restyle, Stage 5: polish and cleanup before 0.12.0 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Finish the restyle with a consistency pass over every viewer surface:
- the status line moves below the worksheet tabs
- phone sheets get a scrim
- header and grid focus rings, touch press feedback and the tap highlight are consistent
- the streamed Print/Present row and the presenter layout are fixed at 390 px
- the dead class constants are removed and the README is brought in line
- screenshot evidence of every surface

**Architecture:**
- The spreadsheet status line is portalled from `GridSemantics` into a 24 px slot that `InteractiveSheetDoc` reserves under the tabs. This follows the `PagedStatus` precedent. Standalone `GridSemantics` keeps today's overlay.
- One kit class (`sheetScrimCls`) gives the three phone bottom sheets a sibling scrim that cancels on tap.
- A kit `insetFocusRing` serves the header buttons and the grid. The kit variants gain a coarse-pointer `active:` press state, and the theme root drops the native tap highlight.
- Everything else is class, CSS and README edits on lazy modules.

**Tech Stack:** React 19, Tailwind v4 (prefix `ov`, `--*: initial`), lucide-react, Vitest (jsdom), Playwright 1.64 (`playwright.viewer.config.ts`: projects `chromium`, `stream`, `slideshow`).

**Spec:** `docs/superpowers/specs/2026-12-02-viewer-restyle-shadcn-design.md`: Staging §5 (Polish), Goals §2 and §3, Anti-goals.
- Recon, with measurements and file:line pointers for every item: `.superpowers/sdd/stage5-recon/recon.md`. Item numbers below (recon §N) refer to it.
- Controller rulings: `.superpowers/sdd/stage5-recon/rulings.md`. They are copied below and are binding.
- The format model: the Stage 4 plan, `docs/superpowers/plans/2026-12-04-viewer-restyle-s4.md` (on the Stage 4 branch, now merged).

**Branch:** `feature/viewer-restyle-s5`, from main `03ea14f6` (Stages 1–4 merged). Review covers only this stage's commits.

**Not in this plan:**
- the website (`site/`, S5-R1)
- the presenter mirror crop (S5-R3)
- the 0.12.0 release and its CHANGELOG entry. The controller runs the release flow after merge; the spec's "CHANGELOG notes" item belongs to that step.

## Global Constraints

- **Stages 1–4 constraints:**
  - No new dependency.
  - Eager budget ≤ 38720 (`bun run build && bun scripts/eager-budget.ts`; currently **36851**).
  - Every file this plan touches is outside the eager graph (measured with `OV_MODULE_MAP=1`: the only eager files near this work are `src/components/xlsx/gridEvents.ts` and the CSS). `src/styles/tokens.ts` is in `EAGER_FORBIDDEN`.
  - Don't add an import to `src/index.ts`, `OfficeDoc.tsx`, `paged/metrics.ts`, `xlsx/gridEvents.ts` or any module they import statically. Each task reports the eager number. If it rises by more than 16 B, stop and find the new eager import.
  - Import the kit, `menu.tsx`, lucide and motion only from lazy modules.
  - Focus outlines use the kit `focusRing` (`outline-ring`, offset 2), or the new `insetFocusRing` (offset −2) where an outer ring would be clipped.
  - Transitions carry `ov:motion-reduce:transition-none`.
  - Text inputs use `border-input`.
  - Lucide icons are outline only, through `Icon`, never with `fill={undefined}`.
- **Tailwind `--*: initial`:** only mapped utilities exist. After every build, grep `dist/style.css` for each utility class the task added, by its escaped selector (e.g. `ov\:coarse\:active\:bg-hover`). List the hits in the task report. A missing one means an unmapped theme value. Task 5 also greps for the utilities it may drop (recon §5) before and after.
- **One class per CSS property:** never put two unconditional utilities that set the same property on one element; stylesheet order wins, not class order. To change a kit value, use `.replace()` on the kit string or a kit piece that lacks it. Two kinds of overlap are allowed:
  - a variant (`aria-pressed:`, `disabled:`, `hover:`, `coarse:active:`) over a base value;
  - identical-value overlaps of `ov:min-h-11`/`ov:min-w-11` with their `coarse:` twins.
- **§6.8 host isolation:**
  - Every button, input and select declares `ov:` colour, background, padding and border utilities.
  - No plain-CSS attribute rule may set a control's box or colours. The exceptions are those Stage 4 listed: the base reset and the presenter grid thumbnails' geometry.
  - New CSS in this plan (tap highlight, the zoom offset, the presenter breakpoint) is scoped under `[data-ov-theme-root]` and sets no control colour or box. `tests/ui-css-scope.test.ts` stays green.
  - The hostile-host legs of `ui-host-isolation.spec.ts` and `ui-chrome-geometry.spec.ts` stay green.
- **Coarse targets:** at least 44 × 44 on `pointer: coarse`, through `ov:coarse:min-h-11 ov:coarse:min-w-11`. GridHeaders keeps its existing inline `target` floor (`minHeight: 44`).
- **Tokens:**
  - The only value change is light `--ov-color-muted` (S5-R5). It goes in the light CSS block, `THEME_DEFAULTS` in `tokens.ts` and the README table.
  - No token is added, removed or renamed. `tests/ui-theme-foundation.test.tsx` and `tests/readme-tokens.test.ts` stay green.
- **Accessible names, roles, test ids and data hooks stay the same.** The new hooks are `data-officeview-ui="status-slot"`, `"pivot-menu-backdrop"` and `"filter-backdrop"`.
- **Deliberate behaviour changes, and only these:**
  - (a) The status line renders below the tabs, and the floating zoom sits 12 px above the pane bottom (was 36).
  - (b) A tap on a phone-sheet scrim cancels the sheet (S5-R2).
  - (c) Header action targets are 16 px wide on a fine pointer (were 14).
  - (d) Light muted text is darker (S5-R5).
  - (e) On a coarse pointer, buttons and menu rows show a press state, and no native tap flash.
  - (f) The presenter is one column under 640 px.
- **Test edits:** change an existing test only where a deliberate change breaks a pin. Keep its intent, and list every edited `file:line` in the task report.
- **Local Playwright:**
  - Use `IV_HARNESS_PORT=4273 OV_STREAM_PORT=4381` and a temporary config in the scratchpad that extends `playwright.viewer.config.ts`, with `launchOptions.executablePath` set to `~/Library/Caches/ms-playwright/chromium_headless_shell-1255/chrome-headless-shell-mac-arm64/chrome-headless-shell`.
  - `stream-*.spec.ts` runs only in `--project stream`, `slideshow-*.spec.ts` only in `--project slideshow`, and the rest in `chromium`.
  - The stream specs that use `lo-tdf104788.pptx` need `bun scripts/fetch-corpus.ts`, a copied file (not a symlink). Generated fixtures appear on the first run through `ensureFixtures()`.
  - Don't put a leading `VAR=` in a background until-loop; inline the variables.
- **Never** run `bun install` or a bare `git stash`. **Commit by path:** `git commit -- <paths>`.

## Controller rulings (binding, verbatim from `rulings.md`)

S5-R1 Site OUT. The owner scoped the restyle to "the whole viewer, not the website" (2026-12-02), and the spec lists "No change to the website" as a non-goal. The 390 px horizontal overflow (home 612, demos 785, docs 809, examples 927) and the site header (z-50) covering the Value Field Settings dialog at 390×520 are logged as a separate site follow-up for the owner. Cost if wrong: one small separate PR.

S5-R2 Scrims cover the pivot field menu, the pivot page menu AND the FilterDropdown phone sheet, which has the same gap; one kit `sheetScrimCls` serves all three. A scrim tap closes the sheet as Cancel (edits discarded, same as Escape), and focus returns to the invoker. Standard bottom-sheet behaviour. Cost if wrong: the close-on-tap is one handler to remove.

S5-R3 Presenter: the layout fix only (8b: a narrow-viewport pane breakpoint in officeview.css). The mirror crop (8a, preview.ts mirrorFrame) is OUT, because the spec keeps slideshow internals untouched; it is logged as a slideshow follow-up. The test pins that the current-slide pane gets the full width at 390, not the drawn slide size. Cost if wrong: the slide stays letterboxed twice on phones until the follow-up.

S5-R4 Mid-print overlap test: hold the print in flight with Playwright network interception (page.route delaying the print raster/HTTP response) if the print path is HTTP. If it is not interceptable, use a jsdom layout-contract test plus a browser test that renders the in-flight state through the component's real props, not injected HTML. Never add a server test hook. Cost if wrong: weaker evidence, stated in the PR.

S5-R5 Light `--ov-color-muted` is darkened so every documented text pair reaches ≥4.5:1 (recon suggests #6b6b74 → 4.80). The implementer recomputes every muted-on-surface pair in both themes. Departing from stock shadcn here is accepted; the README claim stays true. Cost if wrong: a slightly darker secondary text.

S5-R6 `--ov-color-header-active`: the token stays defined (hosts may set it, so no break); the README marks it "no longer read by the viewer (kept for compatibility)". Cost if wrong: none.

S5-R7 The grid's own focus ring moves to `--ov-color-ring` (in scope: chrome consistency, one rule). Cost if wrong: one CSS rule.

S5-R8 The sheetResize chip keeps its semibold weight (written intentionally since the Fluent restyle; it is a transient numeric readout). Cost if wrong: one class.

S5-R9 Tap highlight: `-webkit-tap-highlight-color: transparent` on the theme root (inherited; it also removes the cell-tap flash, since selection already paints). The kit's coarse-pointer buttons and menu rows gain an `active:` press background so touch keeps visible feedback; the utility must exist in dist/style.css. Cost if wrong: one declaration.

**Planner calls (not covered by the rulings; each can be overridden):**
- **S5-P1: the status slot is a callback-ref'd element held in state.**
  - `GridSemantics`'s `statusSlot` distinguishes three cases:
    - `undefined`: standalone, today's overlay;
    - `null`: the slot isn't attached yet, so render no status;
    - an element: portal into it.
  - This way the status never paints inside the pane, even for one frame.
- **S5-P2: the scrim closes on `click`, not `pointerdown`.**
  - Its `pointerdown` handler calls `stopPropagation()` and `preventDefault()`, so the grid doesn't see the press and focus doesn't move.
  - The close runs on the scrim's `click`, so the release can't land on a cell or tab once the scrim is gone.
  - The field-list backdrop (S3-R4, which closes on pointerdown) stays unchanged.
- **S5-P3: press states per variant.**
  - `ghost`, `outline`, `iconButtonCls` and menu rows get `ov:coarse:active:not-aria-pressed:bg-hover`. The `not-aria-pressed` guard keeps an `aria-pressed:bg-accent` toggle (the presenter's Black screen: dark `on-accent` #18181b text) from turning grey under its own text mid-press. If Tailwind doesn't emit the stacked selector, stop and report it; don't fall back to a bare `active:bg-hover`.
  - `default` and `destructive` get `ov:coarse:active:opacity-80`, because grey on a filled primary would put light text on a light press.
  - The `active:` class is not added to `buttonBase`.
- **S5-P4: the header cluster uses `ACTION_PX = 16`, gap 0, with the 14 px glyph centred.** So `actionsPx = 3 × 16`, and the compact threshold moves by 6 px.
- **S5-P5: the presenter breakpoint is `(max-width: 640px)` only.**
  - `orientation: portrait` is dropped: a 768 px portrait tablet keeps the two columns (its current pane is about 430 px).
  - In one column, the next-slide figure is capped at 50 % width, so the notes keep their height on a short phone.
- **S5-P6: the mid-print fix.**
  - The overlay bar widens to `ov:max-w-[calc(100%-24px)]`, and the progress chip becomes `ov:whitespace-nowrap`.
  - Find's offset follows the bar's measured bottom. A `ResizeObserver` in `RemoteDocView` reads the bar's `offsetTop + offsetHeight`, which is relative to the sticky float, the frame Find's wrapper is positioned in. When that is larger than one row (8 + control height), it sets the wrapper's inline `top` to it. The floating Find panel adds its own 8 px (`ov:top-[calc(env(safe-area-inset-top)+8px)]`), so Find sits 8 px under the bar, as it sits under one row today (row bottom 52, Find top 60 on coarse).
  - The row spacer keeps its fixed height, so the pages never move mid-print.
  - The full "Preparing pages N of M…" text stays as the one announced string; no short form is added.
- **S5-P7: the print transport is a WebSocket, so this departs from S5-R4's wording.** Print is `print-start`, then PRINT_RASTER frames (`src/stream/remote/session.ts:171`, `print-wire.ts`). The path is not HTTP, so R4 as written says to fall back.
  - The plan instead holds the job with `page.routeWebSocket` (Playwright 1.64): the client sees `print-start`, and the raster frames are withheld until release. This keeps the intent of R4's first branch (Playwright network interception, no server hook), but not its letter. The controller may overrule it and take the ruled fallback.
  - If `routeWebSocket` can't hold the frames, the task falls back to the ruled jsdom contract plus a real-props browser render, and says so.
- **S5-P8: the cleanup includes the two items Stage 4 deferred to Stage 5:**
  - the floating `ZoomControls`' private `FOCUS`/`ICON_BUTTON`/`font-[600]` (`viewerControls.tsx:17-19,127`)
  - the three `alertCls.replace('ov:text-text','ov:text-error')` copies, which become `errorAlertCls`
- **S5-P9: light `--ov-color-error` (4.39 on hover and backdrop) is not changed.** Task 5 checks that every `ov:text-error` element paints on `bg-surface` or `bg-chrome`. If one doesn't, it adds `ov:bg-surface` to that element and reports it.

## Review Focus

1. **Status relocation across layouts:**
   - **Layout shift:** CLS stays ≤ 0.001 for open, sheet switch, sort, filter and zoom. The slot is 24 px tall from the first frame the viewer root exists, before the grid mounts.
   - **Stream mode:** a remote sheet's status is in the slot under the tabs.
   - **Docked pivot field list:** the status spans the full viewer width under both the pane and the dock, and the floating zoom sits 12 px above the pane bottom, clear of the dock.
   - **390 touch:** the coarse-view status stays one 24 px line (ellipsis, no wrap), and an open phone filter sheet covers it.
   - Owner: Task 1.
2. **A scrim tap lands over a live control above the sheet:** the sheets are `fixed; bottom: 0`, so the tabs and status are under the sheet. The tap goes to a point above `sheet.top`, such as a grid cell or the toolbar's More sheet actions button. The sheet closes with its edits discarded, and focus is on the invoker. The control under the tap does not activate: no menu opens, and the name box value and selection are unchanged. Owner: Task 2.
3. **Press legibility on filled buttons and toggles:** on a coarse pointer, a pressed `default` button keeps `bg-accent` (opacity 0.8, not grey). The presenter's Black screen, when on (`aria-pressed="true"`) and pressed again, keeps the accent background rgb(250, 250, 250) under its text rgb(24, 24, 27). A hostile host sheet leaves the theme-root tap highlight transparent. Owner: Task 3.
4. **The streamed row at 390 and 320 px, with Find open:**
   - **Mid-print:** neither Find nor the page covers the chip or Cancel, and Cancel is hit-testable at its centre.
   - **Print failure:** the same holds for the print-failure alert in the bar.
   - Owner: Task 4.
5. **Light-muted pins:** the old `#71717a` stays where it is the ring (light), the input (dark) or the slicer/timeline paper ring (`ui-theme-foundation.test.tsx:165,238-239`, `xlsx-pivots-slicer-controls.test.tsx:69`, `xlsx-pivots-timeline-controls.test.tsx:199`, `ui-restyle-pivots.spec.ts:463`, `ui-restyle-toolbar.spec.ts:151`). Only muted moves, and every muted pair is ≥ 4.5:1 in both themes. Owner: Task 5.

---

### Task 1: Status line below the worksheet tabs (recon §1)

**Files:**
- Modify:
  - `src/components/xlsx/GridSemantics.tsx` (the prop, the portal at `:470-471`, the wrapper height at `:384`)
  - `src/components/xlsx/InteractiveSheetDoc.tsx` (`:1127` `viewportHeight`; the slot after the tabs wrapper at `:3741-3744`)
  - `src/styles/officeview.css:303-306` (the zoom offset and its comment)
  - README "Host CSS isolation", only if it quotes 36 px
- Test:
  - `tests/xlsx-viewer-visual-review.test.tsx`, `tests/stream/remote-sheet-view.test.tsx`
  - browser `tests/browser/interactive-viewer-visual.spec.ts`, `tests/browser/viewer-layout-shift.spec.ts`, `tests/browser/ui-restyle-pivots.spec.ts`, `tests/browser/stream-ui-restyle.spec.ts`

**Interfaces:**
- Produces:
  - `GridSemantics` prop `statusSlot?: HTMLElement | null` (S5-P1). With an element, the call is `createPortal(<ViewerStatus … style={{ height: STATUS_BAR_HEIGHT, lineHeight: '24px', boxSizing: 'border-box', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }} />, slot)`, which is not absolute. `STATUS_BAR_HEIGHT` stays exported, with the value 24.
  - The slot: `<div ref={setStatusSlot} data-officeview-ui="status-slot" className="ov:shrink-0 ov:bg-chrome" style={{ height: STATUS_BAR_HEIGHT }} />`. It is always rendered, including before the workbook loads, as the next sibling of the tabs wrapper.
- With a slot, the wrapper's non-`fill` height drops `+ STATUS_BAR_HEIGHT`. Standalone keeps it.
- Print: the slot sits inside `[data-officeview-sheet-screen]` (`InteractiveSheetDoc.tsx:3533`), beside the tabs, so the instance print style at `:323` already hides it. It needs no print rule of its own.
- `domClassCounts(wrapper)` (`xlsx/domCost.ts:20`) no longer counts the status element under the grid wrapper, so `other` drops. Tests that pin exact `other` counts (grep `domClassCounts`) take the new number, as a recorded edit.
- Eager: none of these files is eager. Don't import anything new into `xlsx/gridEvents.ts`.
- **Keep these pins:**
  - `xlsx-viewer-visual-review.test.tsx:114-119` (standalone: absolute, bottom 0)
  - `ui-sheet-tabs.spec.ts`
  - `interactive-viewer-capability.spec.ts:83`
  - `ui-restyle-toolbar.spec.ts:109`
  - `interactive-viewer-visual.spec.ts:223-250` (status contrast)
  - `ui-motion.test.tsx` (the status Tick fade)
  - jsdom `xlsx-viewer-viewport-integration`, `xlsx-stream-selection`, `xlsx-viewer-sort-outcome`, `xlsx-pivots-slicer-controls`

- [ ] **Step 1: Write the failing tests.**
  - `tests/xlsx-viewer-visual-review.test.tsx`:

```ts
it('#18 in the sheet viewer the status line is portalled into the slot after the worksheet tabs', …)
// slot = [data-officeview-ui="status-slot"]; slot.previousElementSibling contains the tablist;
// slot contains [data-officeview-ui="viewer-status"][role="status"]; its style.position !== 'absolute'; style.height === '24px';
// the grid wrapper contains no viewer-status
it('the status slot is reserved before the workbook loads', …)   // pending open: slot present, style.height '24px'
```

  - Update `:379` (`zoomRect`): the offset is 12, not `STATUS_BAR_HEIGHT` + 12. Record the edit.
  - `tests/stream/remote-sheet-view.test.tsx`: `'a remote sheet renders its status in the slot under the tabs'` (Review Focus 1, stream).
- [ ] **Step 2: Confirm they fail.** Run `bunx vitest run tests/xlsx-viewer-visual-review.test.tsx tests/stream/remote-sheet-view.test.tsx`.
- [ ] **Step 3: Implement** the prop, the slot, `viewportHeight = Math.max(1, pane.height - headerHeight)`, and the zoom offset `bottom: calc(env(safe-area-inset-bottom) + 12px) !important`. The CSS comment becomes "12px floating margin over the grid pane".
- [ ] **Step 4: Browser pins** (Review Focus 1):
  - `interactive-viewer-visual.spec.ts:17-30`: `|status.top − tabs.bottom| ≤ 0.5`, `|status.bottom − viewerRoot.bottom| ≤ 0.5`, `status.height === 24`, and `|pane.bottom − tabs.top| ≤ 0.5` (S2-R5 kept).
  - `:40-54`: `popup.bottom ≤ pane.bottom + 0.5`.
  - `:120-128`: `|zoom.bottom − (pane.bottom − 12)| ≤ 1`.
  - New, at 390×844 touch on `f2-1k.xlsx`:
    - The status's `clientHeight` is 24, its `white-space` is `nowrap`, and it carries the "Zoom in or inspect a cell for detail." text.
    - With the phone filter sheet open, `elementFromPoint` at the status's centre is inside the filter sheet or its scrim (Task 2 adds the scrim; until then, the sheet).
  - `ui-restyle-pivots.spec.ts:203` (docked field list at 1280):
    - `status.left === root.left` and `status.right === root.right` (±0.5);
    - `zoom.right ≤ dock.left`;
    - `|zoom.bottom − (pane.bottom − 12)| ≤ 1`.
  - `viewer-layout-shift.spec.ts`: keep CLS ≤ 0.001 over its legs. Add a sample of the slot's rect at the first frame where `[data-officeview-ui="status-slot"]` exists, which must equal its rect after the grid is ready (±0.5).
  - `stream-ui-restyle.spec.ts` (`doc=grid500x100&sheets=tiles`): the status's `top ≥ tabs.bottom − 0.5` when tabs render, otherwise `≥ pane.bottom − 0.5`.
- [ ] **Step 5: Run the checks.**
  - jsdom: `tests/xlsx-*.test.tsx`, `tests/stream/*.test.tsx`, `tests/ui-*.test.tsx`
  - browser `chromium`: `interactive-viewer*.spec.ts`, `viewer-layout-shift.spec.ts`, `ui-restyle-*.spec.ts`, `ui-sheet-tabs.spec.ts`, `ui-host-isolation.spec.ts`
  - `--project stream -g sheet`
  - tsc, the build, and the eager number (expected 36851 ± 16). This task adds no new utility (inline styles plus existing `ov:shrink-0 ov:bg-chrome`), so grep those two.
  - Expected: PASS.
- [ ] **Step 6: Commit** `feat(xlsx): the status line sits below the worksheet tabs (restyle stage 5)`.

### Task 2: Scrims behind the phone sheets (recon §2, S5-R2, S5-P2)

**Files:**
- Modify:
  - `src/components/ui/kit.ts`
  - `src/components/xlsx/pivot/PivotFieldMenu.tsx` (`PivotMenuShell`, `:48-71`; this also serves `PivotPageMenu`)
  - `src/components/xlsx/FilterDropdown.tsx` (`:134-143`)
- Test: `tests/ui-kit.test.ts`, `tests/xlsx-viewer-pivot-ui.test.tsx` (`:577` area), `tests/xlsx-viewer-filter-ui.test.tsx`; browser `tests/browser/ui-restyle-pivots.spec.ts`, `tests/browser/ui-restyle-filter.spec.ts`

**Interfaces:**
- Produces `export const sheetScrimCls = 'ov:fixed ov:inset-0 ov:z-3 ov:bg-scrim'` in `kit.ts`.
- When `bottomSheet` is set, each shell returns a fragment: first the scrim, then the unchanged sheet root (z 4).
  - The scrim is `<div aria-hidden="true" data-officeview-ui="pivot-menu-backdrop" | "filter-backdrop" className={sheetScrimCls} onPointerDown={e => { e.stopPropagation(); e.preventDefault() }} onClick={cancel} />`.
  - `cancel` is `onClose` for the pivot shell, and `life.cancel()` for the filter (the same path as Escape).
- The scrim is a sibling of the sheet, never a child. It lives inside the grid popup's z-7 context.
- Desktop (dropdown) renders exactly as today: no scrim.
- Eager: `kit.ts` and both shells are lazy; only the string constant is added.

- [ ] **Step 1: Write the failing tests.**
  - `tests/ui-kit.test.ts`: `sheetScrimCls` contains `ov:fixed ov:inset-0 ov:z-3 ov:bg-scrim`.
  - `tests/xlsx-viewer-pivot-ui.test.tsx`, for the coarse field menu and the page menu (fixture `pivot-page-field.xlsx`):

```ts
it('the phone field menu has a scrim before the sheet; a click on it cancels and focuses the invoker', …)
// backdrop = sheet.previousElementSibling with data-officeview-ui="pivot-menu-backdrop", aria-hidden="true", sheetScrimCls tokens;
// change a selection in the menu, fireEvent.pointerDown(backdrop) → menu still open; fireEvent.click(backdrop) → menu gone,
// the apply callback not called, document.activeElement === the "Filter and sort …" invoker
it('the phone page menu has the same scrim and cancel', …)
it('the desktop dropdown renders no scrim', …)
```

  - `tests/xlsx-viewer-filter-ui.test.tsx`: the same three cases for `filter-backdrop`. The invoker is the column's filter button. An unchecked value is not applied.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Browser twins** at 390×844 with `hasTouch` and `isMobile` (Review Focus 2):
  - `ui-restyle-pivots.spec.ts` (`:291-301` field-menu sheet, and the page menu with `pivot-page-field.xlsx`):
    - The backdrop's computed background equals the `--ov-color-scrim` value, and its rect is 0, 0, 390, 844.
    - `page.touchscreen.tap` at the centre of a grid cell whose rect lies wholly above `sheet.top` (computed from the sheet's rect; skip to the toolbar's More sheet actions button if no cell is above it). The menu closes, focus is on the invoker, the name box value is unchanged, and no other menu is open.
  - `ui-restyle-filter.spec.ts` (`:148`): the same paint check. Tap on the toolbar's More sheet actions button, which is above `sheet.top` (assert that first). The filter sheet closes, the More sheet actions menu is not open, and focus is on the column's filter button. The 44 px OK/Cancel pins stay.
  - `interactive-viewer-visual.spec.ts` "375px touch" #13 stays green.
- [ ] **Step 5: Run the checks.**
  - jsdom: `tests/xlsx-viewer-pivot-ui.test.tsx`, `tests/xlsx-viewer-filter-ui.test.tsx`, `tests/xlsx-pivots-*.test.tsx`, `tests/ui-*.test.ts*`
  - browser `chromium`: `ui-restyle-pivots.spec.ts`, `ui-restyle-filter.spec.ts`, `interactive-viewer-visual.spec.ts`, `ui-host-isolation.spec.ts`
  - tsc, the build, and a grep of `dist/style.css` for `ov\:z-3`, `ov\:inset-0` and `ov\:bg-scrim`
  - the eager number (unchanged)
  - Expected: PASS.
- [ ] **Step 6: Commit** `feat(xlsx): phone pivot menus and the filter sheet get a scrim that cancels on tap (restyle stage 5)`.

### Task 3: Focus rings, header cluster and touch feedback (recon §3, §7, §10; S5-R7, S5-R9, S5-P3, S5-P4)

**Files:**
- Modify:
  - `src/components/ui/kit.ts` (`insetFocusRing`; press states per variant)
  - `src/components/xlsx/GridHeaders.tsx` (`ACTION_PX` at `:26`, the `actionsPx` term at `:256`, the button classes at `:313`)
  - `src/components/xlsx/GridSemantics.tsx` (the grid element at `:385`)
  - `src/styles/officeview.css` (the `[data-ov-theme-root]` base at `:188-192`)
- Test:
  - `tests/ui-kit.test.ts`, `tests/xlsx-viewer-sort-ui.test.tsx`, `tests/ui-control-polish.test.tsx`, `tests/viewer-chrome.test.tsx`
  - browser `tests/browser/ui-control-polish.spec.ts`, `tests/browser/ui-chrome-geometry.spec.ts`, `tests/browser/ui-host-isolation.spec.ts`

**Interfaces:**
- Eager: `kit.ts`, `GridHeaders.tsx` and `GridSemantics.tsx` are lazy. The CSS change adds no JavaScript.
- Produces in `kit.ts`:
  - `export const insetFocusRing = focusRing.replace('ov:focus-visible:outline-offset-2', 'ov:focus-visible:-outline-offset-2')`
  - The press states from S5-P3, placed inside `buttonVariants` and `iconButtonCls` and the menu row base, not in `buttonBase`.
- GridHeaders: the label button and the action buttons use `buttonCls('ghost', 'icon').replace(focusRing, insetFocusRing)`, followed by the existing extras. `ACTION_PX = 16`. The 14 px glyph is centred, and the compact threshold uses `3 * ACTION_PX`.
- The grid element (`role="grid"`) gets `className={insetFocusRing}`. No other style is added.
- officeview.css: `-webkit-tap-highlight-color: transparent;` in the `[data-ov-theme-root] { … }` base rule.

- [ ] **Step 1: Write the failing tests.**
  - `tests/ui-kit.test.ts`:
    - `insetFocusRing` contains `ov:focus-visible:-outline-offset-2` and not `ov:focus-visible:outline-offset-2`.
    - `buttonCls('ghost')`, `buttonCls('outline')`, `iconButtonCls`, `menuItemCls` and `menuItemTouchCls` contain `ov:coarse:active:not-aria-pressed:bg-hover`.
    - `buttonCls('default')` and `buttonCls('destructive')` contain `ov:coarse:active:opacity-80` and no `ov:coarse:active:` background token (Review Focus 3).
  - `tests/xlsx-viewer-sort-ui.test.tsx:124-139` (recon §7): replace the weak assertion. Scope it to `within(ui.container).getAllByRole('button')`, expect exactly 4 buttons (the corner, `Select Column A`, `Cycle sort column A`, `Filter column A …`), and require each to have `parseFloat(style.minHeight || style.height) >= 44`, with no class alternative. Record the edit.
  - `tests/xlsx-viewer-sort-ui.test.tsx`: `'header buttons use the inset ring; desktop action targets are 16 px wide'`. This checks the `insetFocusRing` tokens and the absence of `ov:focus-visible:outline-offset-2` on every header button, and `style.width === '16px'` on the actions.
  - `tests/ui-control-polish.test.tsx`: `'the grid uses the inset ring on the ring token'`, checking the class tokens on `[role="grid"]`.
  - A CSS-source test in `tests/ui-css-scope.test.ts` or `tests/ui-theme-foundation.test.tsx`: the unscoped base rule `[data-ov-theme-root] {` declares `-webkit-tap-highlight-color: transparent`.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Browser pins.**
  - `ui-control-polish.spec.ts`, at 1280 on `sales-ledger.xlsx`: open "More sort options for B", press Escape, and focus returns to "…".
    - The outline rect (the box inflated by width + offset, i.e. the box itself) lies inside the header cell's rect, ±0.5.
    - The outline colour is `--ov-color-ring`: rgb(113, 113, 122) light, rgb(161, 161, 170) dark.
  - The same spec, after keyboard focus on the grid: `outline-style` is `solid` (not `auto`), the colour is the ring token, and the offset is −2px.
  - `ui-chrome-geometry.spec.ts`: the three desktop actions are 16 wide and adjacent (gap 0), and each glyph's centre is within 0.5 of its button's centre. Coarse targets stay ≥ 44.
  - `ui-host-isolation.spec.ts`, hostile leg, `isMobile` context: a viewer button's computed `-webkit-tap-highlight-color` is `rgba(0, 0, 0, 0)`. With a coarse pointer, a pressed (`page.mouse.down` over the target) ghost button's background is `--ov-color-hover`, and a pressed default button keeps the accent background with opacity `0.8` (Review Focus 3).
  - `slideshow-ui-restyle.spec.ts` (`--project slideshow`), swap host with a coarse pointer: turn Black screen on, then hold `page.mouse.down()` over it. Its background stays rgb(250, 250, 250) and its text rgb(24, 24, 27) (Review Focus 3).
- [ ] **Step 5: Run the checks.**
  - jsdom: `tests/xlsx-viewer-sort-ui.test.tsx`, `tests/ui-*.test.ts*`, `tests/viewer-chrome.test.tsx` (the `:195-225` §6.8 count is unchanged), `tests/paged-*.test.tsx`, `tests/slideshow-presenter-view.test.tsx`
  - browser `chromium`: `ui-control-polish.spec.ts`, `ui-chrome-geometry.spec.ts`, `interactive-viewer.spec.ts`, `interactive-viewer-mobile.spec.ts`, `ui-restyle-toolbar.spec.ts`, `ui-host-isolation.spec.ts`
  - browser `--project slideshow`: the Black screen press pin from Step 4
  - tsc, the build, and a grep for `ov\:focus-visible\:-outline-offset-2`, `ov\:coarse\:active\:not-aria-pressed\:bg-hover` and `ov\:coarse\:active\:opacity-80`. Each must sit under `[data-ov-theme-root]` and inside the coarse media query.
  - the eager number
  - Expected: PASS.
- [ ] **Step 6: Commit** `feat(ui): inset rings on header buttons and the grid, 16 px header actions, coarse press states, no tap flash (restyle stage 5)`.

### Task 4: Streamed Print/Present row and presenter layout at 390 px (recon §8b, §9; S5-R3, S5-R4, S5-P5, S5-P6, S5-P7)

**Files:**
- Modify:
  - `src/components/remote/RemotePrint.tsx` (`BAR.overlay` at `:45`, the chip at `:184`)
  - `src/components/remote/RemoteDocView.tsx` (`:183-189`: measure the bar, Find's wrapper `top`)
  - `src/styles/officeview.css:496-506` (the presenter panes breakpoint)
- Test:
  - `tests/stream/remote-print-ui.test.tsx` (`:494` pin, `:237-244`), `tests/stream/remote-print-ended.test.tsx`, `tests/slideshow-presenter-view.test.tsx`
  - browser `tests/browser/stream-ui-restyle.spec.ts`, `tests/browser/slideshow-ui-restyle.spec.ts`

**Interfaces:**
- `BAR.overlay` becomes `ov:absolute ov:top-2 ov:left-3 ov:flex ov:flex-wrap ov:items-center ov:gap-2 ov:max-w-[calc(100%-24px)]`. The toolbar placement is unchanged.
- The chip gains `ov:whitespace-nowrap`. The text stays `Preparing pages {done} of {total}…` in the one `aria-live` span.
- `RemoteDocView`:
  - A `ResizeObserver` watches the bar (`[data-ov-remote-chrome]` first child of the sticky float).
  - When the bar's bottom exceeds one row, Find's wrapper gets an inline `top: <bar bottom + 8>px`. Otherwise there is no inline `top`, and the `CONTROL_ROW_TOP` classes apply as today.
  - The spacer (`CONTROL_ROW_HEIGHT`) is unchanged.
  - jsdom has no `ResizeObserver`, so guard with `typeof ResizeObserver`.
- Eager: `remote/` and `slideshow/` are lazy, and the presenter change is CSS only.
- officeview.css adds `@media (max-width: 640px) { [data-ov-theme-root] [data-officeview-presenter-panes] { grid-template-columns: minmax(0, 1fr); grid-template-rows: auto auto minmax(0, 1fr) } [data-ov-theme-root] [data-officeview-presenter-current] { grid-row: auto } [data-ov-theme-root] [data-officeview-presenter-next] { max-width: 50% } }`. Keep the `@media print` presenter rules.
- **Keep these pins:** `remote-print-ui.test.tsx:237-244` (`toContain('Preparing pages…')`), `remote-print-ended.test.tsx:102-172`, `stream-print.spec.ts`, `stream-ui-restyle.spec.ts:99-150`, `slideshow-presenter.spec.ts`, and `slideshow-ui-restyle.spec.ts` at 1280.

- [ ] **Step 1: Write the failing tests.**
  - `remote-print-ui.test.tsx:494`: the overlay bar has `ov:max-w-[calc(100%-24px)]` and not `ov:max-w-[calc(50%-12px)]`. Record the edit.
  - `remote-print-ui.test.tsx`: `'the mid-print chip never wraps and holds one announced progress string'`. Hold the job with a pending `print()` promise: the chip has `ov:whitespace-nowrap`, and there is exactly one `[aria-live]` span, whose text matches `/^Preparing pages \d+ of \d+…$/`.
  - `remote-print-ui.test.tsx` (it mounts `RemoteDocView`, `:57`): `'Find moves below a bar taller than one row'` (the jsdom layout contract). Stub `ResizeObserver` and the bar's `offsetTop` 8 and `offsetHeight` 102 (float-relative), then fire the observer: Find's wrapper gets `style.top === '110px'`. With `offsetHeight` 44 (one coarse row) it has no inline `top`.
  - `slideshow-presenter-view.test.tsx`: `'the presenter stylesheet stacks the panes under 640 px'`. Read `officeview.css`: a `(max-width: 640px)` block sets the panes to `minmax(0, 1fr)`, the current pane's `grid-row: auto` and the next pane's `max-width: 50%`, and the block has no `orientation` query.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Browser twins.**
  - `stream-ui-restyle.spec.ts`, `--project stream` (S5-P7; Review Focus 4):
    - Use `page.routeWebSocket` with `connectToServer()`. Forward every frame, but after the client sends its print request, withhold the server's binary frames until the test releases them.
    - At 390×844 touch and at 320×640 touch, with Find open on `lo-tdf104788.pptx&print=cap2`, start a print. Then:
      - Find's rect doesn't intersect the chip's rect, and `0 ≤ find.top − bar.bottom ≤ 8.5` (Find directly under the bar, not lower).
      - `elementFromPoint` at Cancel's centre is Cancel.
      - The chip's `scrollWidth ≤ clientWidth`.
      - Release the frames; the job completes.
    - Repeat with the server's print reply replaced by a refusal (forward a `print-too-large` reply): Find doesn't intersect the `[data-ov-print-notice]` alert.
    - If `routeWebSocket` can't withhold frames in this harness, write the fallback that S5-R4 rules (a jsdom contract plus a real-props browser render) and say so in the report.
  - `slideshow-ui-restyle.spec.ts`, `--project slideshow`, in the swap host at 390×844 (`:125-158`):
    - `|currentPane.width − panes.clientWidth| ≤ 1` (about 366), and `currentPane.height ≈ width × 9/16` (±1).
    - `nextPane.width ≤ panes.clientWidth / 2 + 1`.
    - The notes pane's height is ≥ 96.
    - `panes.scrollWidth ≤ panes.clientWidth`.
    - At 1280×800, the computed `grid-template-columns` is `746px 498px` (±1 per track), unchanged.
- [ ] **Step 5: Run the checks.**
  - jsdom: `tests/stream/*.test.tsx`, `tests/office-file-stream.test.tsx`, `tests/slideshow-*.test.ts*`
  - browser: `--project stream`, `--project slideshow`
  - tsc, the build, and a grep for `max-w-\[calc\(100\%-24px\)\]` and `ov\:whitespace-nowrap`
  - the eager number
  - Expected: PASS.
- [ ] **Step 6: Commit** `fix(stream,slideshow): the mid-print row keeps Find clear of Cancel, and the presenter stacks its panes on phones (restyle stage 5)`.

### Task 5: Cleanup, light muted token and README (recon §5, §6, §11; S5-R5, S5-R6, S5-R8, S5-P8, S5-P9)

**Files:**
- Modify:
  - `src/components/xlsx/controlUi.ts`: delete `controlTarget`, `CONTROL_FOCUS`, `CONTROL_GAP`, `CONTROL_CLS`, `SELECT_CLS`, `CONTROL_BTN_CLS`, `CONTROL_PRIMARY_BTN_CLS` and `CHECKBOX_CLS`. Keep `failureText`, `useControlLifetime` and `ControlProps`. Don't rename the file.
  - `src/components/viewerControls.tsx:17-19,127`: the floating `ZoomControls` goes on the kit. Its buttons use `iconButtonCls` with the existing surface, and the readout uses `buttonCls('ghost', 'sm')` with `ov:tabular-nums`, keeping its `Tick`. Drop the private `FOCUS`/`ICON_BUTTON` and `font-[600]`, and keep the `TARGET` coarse floor through the kit.
  - `src/components/xlsx/pivot/PivotValueSettingsDialog.tsx:14`, `PivotFieldMenu.tsx:80`, `PivotGroupDialog.tsx:22`: `${errorAlertCls} ov:m-0`.
  - `src/styles/officeview.css:72` and `src/styles/tokens.ts:49`: light muted becomes `#6b6b74`, or a darker value if the recomputation needs one. It must be the same 7-character length, so the eager size is unchanged.
  - `README.md` theming:
    - the muted row value;
    - `header-active` reads "No longer read by the viewer (kept for compatibility)." (S5-R6);
    - the scrim row reads "Modal dialogs, the mobile field list, and the phone pivot-menu and filter sheets.";
    - the field row reads "Text inputs and selects";
    - error is "6.4:1 on the dark surface";
    - one line: slicer and timeline controls set their own `--ov-color-ring` inline, so a host's ring override does not reach them;
    - under "Host CSS isolation": viewer dialogs are z-20, and phone sheets z-3/z-4 inside the grid popup's z-7, so a host's sticky header must sit below z-20.
  - `sheetResize.tsx:164` stays semibold (S5-R8). No edit.
- Test: `tests/ui-kit.test.ts:9,190-196`, `tests/ui-control-polish.test.tsx:9,17-29`, `tests/ui-theme-foundation.test.tsx`, `tests/readme-tokens.test.ts`, `tests/viewer-chrome.test.tsx`, `tests/officeview-zoom.test.tsx`

**Interfaces:**
- Consumes `iconButtonCls`, `buttonCls` and `errorAlertCls` from the kit, with Task 3's press states.
- Produces nothing new.
- Eager: `tokens.ts` is in `EAGER_FORBIDDEN`, and the muted value keeps its 7-character length. `controlUi.ts` and `viewerControls.tsx` are lazy.

- [ ] **Step 1: Before editing,** build and save the list of `ov\:` selectors in `dist/style.css`, for the drop check in Step 5.
- [ ] **Step 2: Write the failing tests.**
  - `tests/ui-theme-foundation.test.tsx`: `'light muted text reaches 4.5:1 on every chrome background'`. Compute the WCAG ratio of light `--ov-color-muted` against surface, chrome, field, header, hover and backdrop, and of dark muted against the dark six. Each must be ≥ 4.5. The light value equals `THEME_DEFAULTS.light.muted`. (Review Focus 5: leave the ring and input pins listed there untouched.)
  - `tests/ui-kit.test.ts`:
    - Delete the `:190-196` constants test (`:183-188` already covers `inputCls`/`selectCls`) and the `:9` import.
    - Add: `controlUi` exports nothing but `failureText`, `useControlLifetime` and the `ControlProps` type, checked with `Object.keys(await import(...))`.
  - `tests/ui-control-polish.test.tsx`: delete the three constant `it`s at `:17-29` and the `:9` import. Record the edits.
  - `tests/viewer-chrome.test.tsx`: the floating zoom buttons carry the `iconButtonCls` tokens. No zoom control has `ov:font-[600]` or `ov:focus-visible:outline-offset-1`.
  - `tests/readme-tokens.test.ts` already pins the table, so it fails once the token moves. Update the README in the same step.
- [ ] **Step 3: Confirm they fail.**
- [ ] **Step 4: Implement.**
  - Recompute every muted pair in both themes and record the table in the report.
  - Grep `ov:text-error` users and confirm each paints on `bg-surface` or `bg-chrome` (S5-P9).
- [ ] **Step 5: Run the checks.**
  - jsdom: the full suite, with failures classified against the known list (corpus ENOENT, `slideshow-screens` popup, the load-only flakes `xlsx-viewer-worker-overflow`, `ui-canvas-theme` and `xlsx-viewer-paged-viewer` "unknown rows paint pending").
  - browser `chromium`: `ui-restyle-*.spec.ts`, `interactive-viewer-visual.spec.ts` (`:223-250` contrast), `ui-host-isolation.spec.ts`
  - tsc
  - The build, then diff the `ov\:` selector list against Step 1. Every dropped selector must have no remaining user in `src/`; report the list (recon §5 expects `pr-6`, `mr-1`, `mr-2`, `outline-offset-1` and `p-0.5` candidates).
  - The eager number (unchanged).
  - Expected: PASS.
- [ ] **Step 6: Commit** `refactor(ui): drop the old control constants, zoom controls and pivot alerts on the kit, darker light muted, README theming notes (restyle stage 5)`.

### Task 6: Screenshot sweep and stage evidence (recon §12; the controller opens the PR)

**Files:**
- Create: `tests/browser/ui-restyle-sweep.spec.ts` (`chromium`). Every test is skipped unless `OV_S5_EVIDENCE` is set, so CI doesn't run it.
- Modify: `tests/browser/stream-ui-restyle.spec.ts` and `tests/browser/slideshow-ui-restyle.spec.ts`. Add `OV_S5_EVIDENCE`-gated capture legs beside the existing `OV_S4_EVIDENCE` hooks.
- Evidence: `.superpowers/sdd/stage5/evidence/s5-<surface>-<1280|390>-<light|dark>.png`, plus `.superpowers/sdd/stage5/evidence/sweep.md` (an index: surface, file, notes).

- [ ] **Step 1: Resolve the unverified paths before writing the spec.** Report what was found for each:
  - the S12 stale-mark fixture and its trigger
  - the S18 timeline fixture `ui-restyle-pivots.spec.ts` serves as `restyle-controls.xlsx`
  - the S22 paged print-notice trigger at `ui-restyle-paged.spec.ts:348`
- [ ] **Step 2: Capture S1–S27** from the recon §12 table at 1280×800 (fine pointer) and 390×844 (`hasTouch`, `isMobile`), in light and dark. S28 (the site) is excluded (S5-R1). The surfaces:
  - **Toolbar:**
    - S1 sheet toolbar and notice line
    - S2 the More sheet actions menu
    - S3 the name box alert
    - S4 tabs and overflow
    - S5 the status line in its new place, and the `idb-quota` error text
  - **Headers:**
    - S6 the header cluster (quiet, hover, applied dot, focus ring, compact at 50 %)
    - S7 the touch header lane
  - **Filter and sort:**
    - S8 the filter dropdown and phone sheet with its scrim, the condition editor and Inspect
    - S9 the sort dialog
    - S10 the resize guide and chip
    - S11 the floating zoom
  - **Pivots:**
    - S12 the stale mark
    - S13 and S14 the pivot field and page menus, with scrims on 390
    - S15 the field list, docked and as a phone sheet
    - S16 Value Field Settings
    - S17 Group
    - S18 slicer and timeline controls
  - **Paged:**
    - S19 and S20 the paged toolbars and More
    - S21 Present options
    - S22 the print notice
  - **Streamed:**
    - S23 the streamed document: overlay, notice, Find, the range dialog, the mid-print chip with Find open (Task 4's hold), the present notice, the ended alert
    - S24 the streamed sheet
  - **Presenter:**
    - S25 the swap-host presenter at 390, stacked
    - S26 the presenter popup, grid and notes
  - S27 the host-isolation page

  In each capture, record console errors and warnings, and flag any borderless or illegible control, or text below 4.5:1, in `sweep.md`. Fix nothing in this task. A defect goes back to its owning task's implementer as a fix commit, or it is logged as a follow-up for the controller.
- [ ] **Step 3: Gates.**
  - `~/.claude/trust-kit/hooks/stop-gate.sh --all`
  - `bun run build && bun scripts/eager-budget.ts` (≤ 38720; report the number against the 36851 baseline)
  - `OV_MODULE_MAP=1 bun run build && bun scripts/check-eager.ts`
  - `tests/ui-eager-graph.test.ts`
  - The full jsdom suite, classified against the known flakes listed in Task 5.
  - Browser: `--project chromium`, `--project stream` and `--project slideshow`. WebKit baselines can't be generated locally; say so.
- [ ] **Step 4: Report:**
  - the results
  - each task's CSS-grep list
  - every edited test `file:line`
  - the `sweep.md` findings
  - the follow-ups for the controller's log: the site (S5-R1), the mirror crop (S5-R3), and anything the sweep found

  The controller writes the PR (evidence-pr). The 0.12.0 release follows separately.
