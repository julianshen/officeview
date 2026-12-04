# Viewer restyle, Stage 4: paged chrome, streamed views, presenter window Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Put the rest of the viewer chrome on the kit, so it matches the spreadsheet and pivot surfaces from Stages 1–3:
- the paged toolbar (Word, PowerPoint, RTF, page view), its More and Present menus, the status line and the print notice
- the streamed views' Print and Present buttons, print-range dialog, floating Find bar and notices
- the presenter window's controls and layout

**Architecture:**
- Extend `src/components/ui/menu.tsx` with opt-in pieces the paged menus need: a checkbox item, a disabled item that stays reachable by arrows, a no-refocus item, refocus on an outside click, and 44 px rows on any pointer. Every default keeps today's Stage 2 behaviour.
- `MoreMenu` and the Present split menu become thin wrappers over `Menu`. Their exported shape (`MoreMenu({items, buttonClass})`, `MoreItem`) stays the same.
- The toolbar, the remote chrome and the presenter swap hand-written class strings, inline `CSSProperties` and plain-CSS control rules for kit classes.
- The presenter view becomes a nested theme root forced to dark, so kit classes read the dark tokens on its fixed dark surface.

**Tech Stack:** React 19, Tailwind v4 (prefix `ov`, `--*: initial`; grep `dist/style.css` for every new utility), lucide-react, Vitest (jsdom), Playwright (`playwright.viewer.config.ts`: projects `chromium`, `stream`, `slideshow`).

**Spec:** `docs/superpowers/specs/2026-12-02-viewer-restyle-shadcn-design.md`: Goals §5 and §6, "Surfaces in scope" (Paged, Streamed, Slideshow), call 5 (slideshow) and call 6 (eager budget).
- Earlier plans:
  - `docs/superpowers/plans/2026-12-02-viewer-restyle-shadcn.md` (Stage 1, rulings R1–R12; Stage 4 outline)
  - `docs/superpowers/plans/2026-12-02-viewer-restyle-s2.md` (S2-R1–R4)
  - `docs/superpowers/plans/2026-12-03-viewer-restyle-s3.md` (S3-R1–R3)
- Recon, with a file:line map of every control and pin: `.superpowers/sdd/stage4-recon/recon.md`.

**Branch:** `feature/viewer-restyle-s4`, stacked on the Stage 3 work (head `a95a81f0`). Review covers only this stage's commits.

## Global Constraints

- **Stages 1–3 constraints:**
  - No new dependency.
  - Eager budget ≤ 38720 (`bun run build && bun scripts/eager-budget.ts`; currently 36853).
  - Import the kit, `menu.tsx`, lucide and motion only from lazy modules: `src/components/paged/` (except `metrics.ts`), `src/components/remote/`, `src/slideshow/`, `src/components/viewerControls.tsx`.
  - Don't edit `OfficeDoc.tsx`, `paged/metrics.ts` or `present.ts`. `PAGED_TOOLBAR_HEIGHT` stays `{ regular: 40, compact: 48 }`, and `PAGED_STATUS_HEIGHT` stays `24`. The toolbar root keeps its inline `style.height` from them.
  - Focus outlines use the kit `focusRing` (`outline-ring`, offset 2).
  - Transitions carry `ov:motion-reduce:transition-none`.
  - Text inputs use `border-input`.
  - Lucide icons are outline only, through `Icon`, never with `fill={undefined}`. Sizes are 14, 16 or 20.
- **Tailwind `--*: initial`:** only mapped utilities exist. After every build, grep `dist/style.css` for each utility class the task added (the escaped selector, e.g. `ov\:aria-pressed\:bg-hover`). List them in the task report. A missing one means an unmapped theme value.
- **One class per CSS property:** never put two unconditional utilities that set the same property on one element. The stylesheet order wins, not the class order. To change a kit value, build from a kit piece that lacks it (this plan adds `inputBaseCls` for that), or use `.replace()` on the kit string, as Stage 3 did for `ov:text-error`. Two kinds of overlap are allowed:
  - a variant (`aria-pressed:`, `disabled:`, `hover:`) over a base value;
  - identical-value overlaps of `ov:min-h-11`/`ov:min-w-11` with their `coarse:` twins.
- **§6.8 host isolation:** every button, input and select declares `ov:` colour, background, padding (`p-*`, or both `px-*` and `py-*`) and border (`ov:border` or `ov:border-0`) utilities. Kit classes satisfy this. No plain-CSS attribute rule may set a control's box or colours. There are two exceptions: the base reset at `officeview.css:194-199`, and the presenter grid thumbnails' existing rules (`li button` geometry: display, flex, gap, width, height; the `aria-current` border colour; the `data-hidden` opacity). Those thumbnails still carry their own `ov:` colour, background, padding and border utilities.
- **Coarse targets:** at least 44 × 44 on `pointer: coarse`, through `ov:coarse:min-h-11 ov:coarse:min-w-11`, never inline sizes. The compact paged toolbar and its menus are 44 px on **any** pointer, because compact is decided by width: `ov:min-h-11 ov:min-w-11`, unconditionally.
- **Reduced motion:** `tests/browser/ui-motion.spec.ts:57-65` needs at least one `[data-ov-motion]` element while the paged More menu is open. The zoom readout's `<Tick>` supplies it, so the readout keeps its `Tick`.
- **Tokens:** this plan adds none. If a task finds it needs one, it goes in all three CSS blocks (light, `[data-ov-theme=dark]`, the `system` block in `@media (prefers-color-scheme: dark)`), in `src/styles/tokens.ts` `THEME_DEFAULTS` and in the README token table. `tests/ui-theme-foundation.test.tsx` and `tests/readme-tokens.test.ts` must stay green.
- **Accessible names, roles, test ids and data hooks stay the same,** except the deliberate changes below. That covers:
  - `Document toolbar`, `More options`, `Present`, `Present options`, `From beginning`, `From current slide`, `Presenter View`
  - `Previous page|slide`, `Next page|slide`, `Zoom out`, `Reset zoom`, `Zoom in`, `Fit to width`, `Find`, `Search document`, `Copy selection`, `Copy blocked — press ⌘C`, `Print`, `Dismiss print notice`
  - every `data-ov-control` key (`prev`, `next`, `zoom-*`, `fit`, `find`, `copy`, `print`, `more`, `present`, `present-more`); the `COUNTERPART` focus handoff depends on them
  - every `data-testid="officeview-*"`
  - in the remote views: `data-ov-print-button`, `data-ov-present-button`, `data-ov-print-notice`, `data-ov-present-notice`, `data-ov-remote-chrome`, `data-officeview-notice`, `data-stream-error`, `role=dialog` with `aria-label="Print pages|sheets"`, the `From` and `To` labels
  - the presenter's aria-labels: `Pause timer`, `Resume timer`, `Reset timer`, `Previous slide`, `Next slide`, `Black screen`, `See all slides`, `Go to slide`, `Swap displays`, `Use both screens`, `Show audience view`, `End show`, `Smaller notes text`, `Larger notes text`, `Close all slides`, and every `data-officeview-presenter-*` hook
- **Deliberate changes, and only these:**
  - (a) Two streamed-view strings are reworded (S4-R6). Update `tests/stream/remote-print-ended.test.tsx:92,:165` and `tests/office-file-stream.test.tsx:49,:60`. Tests that import `TEXT_UNAVAILABLE` need no edit.
  - (b) Paged menus lose their 160 ms `Pop` drop. They now open like the Stage 2 ⋯ menu (S4-R2).
  - (c) The streamed print-range dialog gains a scrim backdrop (S4-R5).
  - (d) The presenter's Fluent greys become the zinc dark tokens (S4-R7).
  - (e) On a fine pointer, three targets shrink to the kit's 30 px: the `Dismiss print notice` button and the regular toolbar's `Present options` rows (both were 44 px everywhere), and the regular toolbar's buttons (28 to 30 px). Coarse pointers and the compact toolbar keep 44 px.
  - (f) The pressed `Fit to width` shows the grey active state (`hover`), not `header-active` with accent text.
- **Test edits:** change an existing test only where a structure change deliberately breaks a pin. Keep its intent, and list every edited `file:line` in the task report. Each task names the pins it must keep.
- **Local Playwright:**
  - Run with `IV_HARNESS_PORT=4273 OV_STREAM_PORT=4381` and a temporary config (in the scratchpad) that extends `playwright.viewer.config.ts`. Set its `launchOptions.executablePath` to `~/Library/Caches/ms-playwright/chromium_headless_shell-1255/chrome-headless-shell-mac-arm64/chrome-headless-shell`.
  - Projects route specs by filename. `stream-*.spec.ts` runs only in `--project stream`, `slideshow-*.spec.ts` only in `--project slideshow`, and everything else in `chromium` (and `webkit`).
  - Don't put a leading `VAR=` in a background until-loop (rtk rewrites it). Inline the variables in the command.
- **Commits by path:** `git commit -- <paths>`. Never a bare `git commit`; the worktree may hold another agent's staged files.

**Rulings made in planning (planner calls: each can be overridden):**
- **S4-R1 (planner call): the menu additions are opt-in.**
  - Defaults keep Stage 2: disabled items are skipped, an outside click doesn't refocus, rows are 30 px (44 px coarse).
  - `tests/ui-menu.test.tsx:114` and `:134` stay unchanged.
  - Cost if wrong: two menu styles of dismissal coexist (sheet ⋯ menu vs paged menus). That is today's behaviour.
- **S4-R2 (planner call): the kit `Menu` stays un-animated.**
  - The paged More and Present menus drop their `Pop` drop.
  - The kit menu clamps its position with an inline `transform`, which motion's `y` would overwrite. Animating it means reworking the placement code and its Stage 2 pins (`ui-menu.test.tsx:159-211`).
  - Cost if wrong: a later kit-wide motion change, done once for every menu.
- **S4-R3 (planner call): the Present split converts to `Menu` too.** The chevron is the `Menu` trigger, and the trigger's `onClick` runs `preload(e)` first and then the kit's `onClick`. The main Present button stays a sibling button. Cost if wrong: none; it removes a third hand-rolled roving implementation.
- **S4-R4 (planner call): the paged toolbar keeps dividers as `aria-hidden` spans (no `role="separator"`), and the compact layout still drops them.** This means no change for screen-reader users and none to the 375 px budget.
- **S4-R5 (planner call): the streamed print-range dialog uses the full Stage 3 modal shell.**
  - It already claims `aria-modal="true"` and traps Tab, so `dialogBackdropCls` wraps `dialogPanelCls`.
  - It stays mounted where it is: inside `data-ov-remote-chrome`, so print CSS still hides it. A `fixed` backdrop escapes the sticky zero-height strip, and the strip's `z-index: 6` stays above the pages.
  - A click on the backdrop does nothing (no close). Escape and Cancel close it, and focus returns to Print, as today.
  - Cost if wrong: the page behind can't be clicked while the dialog is open, which is the modal contract it already announces.
- **S4-R6 (planner call): reword the two debug-looking streamed strings.**
  - `TEXT_UNAVAILABLE` becomes `Text selection and search aren't available in this view.`
  - `Viewing session ended ({code}).` becomes `This viewing session has ended.` The code stays in `data-stream-error`, and hosts still get it through `onStreamNotice`.
  - `src/stream/remote/remote-doc.ts:177`, the error message of a rejected promise, isn't UI and stays.
  - Cost if wrong: one constant and one string.
- **S4-R7 (planner call): the presenter is forced dark.**
  - `<section data-officeview-presenter-view>` gets `data-ov-theme-root="" data-ov-theme="dark"`. That one element covers both hosts, the popup and the single-screen swap box. `window.ts` stays at `system`.
  - Its literal greys map to existing dark tokens:

    | Literal | Becomes |
    | --- | --- |
    | `#201f1e` view | `var(--ov-color-chrome)` |
    | `#201f1e` grid, `#2b2a29` notes, `#3b3a39` drag hint | `var(--ov-color-surface)` + `1px solid var(--ov-color-border)` |
    | `#605e5c` | `var(--ov-color-border)` |
    | `#c8c6c4`, `#a19f9d` | `var(--ov-color-muted)` |
    | `#fff` | `var(--ov-color-text)` |

  - `#000` stays on the slide panes, the end card and the thumbnails: it is the slide letterbox, not chrome.
  - Body text stays 14 px (it is read from a distance), and the elapsed time and clock stay 20 px.
  - Cost if wrong: the nested root re-declares the tokens, so a host's `--ov-color-*` rebrand set on its own theme root no longer reaches the swap-host presenter. A host that wants it there must target `[data-officeview-presenter-view]`.
- **S4-R8 (planner call): the presenter's button variants.**
  - `Next` is `buttonCls('default')`, the primary action. `Previous`, `Black screen`, `See all slides`, `Swap displays`, `Use both screens`, `Audience view` and `End show` are `buttonCls('outline')`.
  - `Pause`/`Resume`, `Reset`, `A−` and `A+` are `buttonCls('ghost', 'sm')`. `Close` in the grid and the drag hint's `Dismiss` are `buttonCls('outline', 'sm')`.
  - Visible text stays as it is.
- **S4-R9 (planner call): the remote Print and Present buttons depend on where they are placed.**
  - The floating bar over the pages uses `buttonCls('outline', 'sm')` with a 14 px icon (`Printer`, `Presentation`) and the visible label.
  - Inline in the sheet toolbar, they use `${buttonCls('ghost')} ov:shrink-0` with the label `ov:coarse:sr-only`, the Stage 2 toolbar pattern.
  - `useRemotePrint`'s `bar?: CSSProperties` option becomes `placement?: 'overlay' | 'toolbar'`. It is internal; no public prop changes.
- **S4-R10 (planner call): `PagedStatus` keeps its classes.** It is already muted 12 px on `bg-chrome` with a top border (recon §1). This stage only pins that with a test. The duplicated position (toolbar `1 / 3`, status `Page 1 of 3`) stays; removing it isn't a wording fix.

## Review Focus

1. **A disabled item in the compact More menu:** with no selection, `Copy selection` is reachable by the arrows, carries `aria-disabled="true"`, and Enter or a click does nothing and leaves the menu open (Task 1, Task 2).
2. **375 px on a fine pointer with a 3-digit page count** (a 100-page document, as built at `paged-toolbar.spec.ts:294`, at zoom `250%`): the compact toolbar is no wider than it was on the base commit `a95a81f0`, nothing's right edge passes 375, every control is ≥ 44 px, and the open More menu stays inside the viewport. Seven 44 px buttons leave about 50 px for the position text, so Task 3 measures the base commit first and records the number (Task 3, Task 6).
3. **Presenter under a light OS theme** (`prefers-color-scheme: light`), in both the popup and the swap host: the view background is rgb(9, 9, 11), and the text and every control are legible. No control keeps a Fluent grey (Task 5, Task 6).
4. **A hostile host sheet** (`.app button { padding: 20px; background: red; border: 3px solid red }`) on a page holding the streamed view and the swap-host presenter: no remote or presenter control changes its box or colours (Task 4, Task 5, Task 6).
5. **The print-range dialog on a 390 px phone:** the panel fits the viewport, Cancel and Print are visible, Tab and Shift+Tab stay inside the dialog, and Escape returns focus to Print (Task 4, Task 6).

---

### Task 1: Menu additions (opt-in) and kit pieces

**Files:**
- Modify: `src/components/ui/menu.tsx`, `src/components/ui/kit.ts`
- Test: `tests/ui-menu.test.tsx`, `tests/ui-kit.test.ts`

**Interfaces:**
- Produces:

```ts
// menu.tsx
export interface MenuProps {
  label: string; trigger: (p: MenuTriggerProps) => ReactElement; children: ReactNode; align?: 'start' | 'end'
  /** An outside pointerdown also returns focus to the trigger (default false: Stage 2 behaviour). */
  refocusOnOutside?: boolean
  /** Rows are 44 px on any pointer (menuItemTouchCls), for menus opened from the compact toolbar (default false). */
  touch?: boolean
}
export interface MenuItemProps {
  onSelect: () => void; disabled?: boolean; icon?: ReactNode; description?: string; descriptionVisible?: boolean; children: ReactNode
  /** With `disabled`: render aria-disabled="true" instead of the disabled attribute, so arrows still reach it; activation does nothing and the menu stays open. */
  focusableWhenDisabled?: boolean
  /** The action moves focus itself (a show start): close without refocusing the trigger. */
  keepFocus?: boolean
}
export function MenuCheckboxItem(props: {
  checked: boolean; onCheckedChange: (next: boolean) => void; icon?: ReactNode
  disabled?: boolean; focusableWhenDisabled?: boolean; children: ReactNode
}): ReactElement   // role="menuitemcheckbox", aria-checked; a 14 px Check (Icon name "check") right-aligned (ov:ml-auto) when checked; activation calls onCheckedChange(!checked), closes and refocuses
// kit.ts
export const menuItemTouchCls: string   // menuItemCls with ov:min-h-11 in place of the coarse pair (no ov:coarse:min-h-11 / min-w-11 tokens)
export const inputBaseCls: string       // inputCls without ov:w-full; inputCls === `${inputBaseCls} ov:w-full`
export const errorAlertCls: string      // alertCls.replace('ov:text-text', 'ov:text-error')
```

- `menuItemCls` (and so `menuItemTouchCls`) gains `ov:aria-disabled:text-muted ov:aria-disabled:opacity-50 ov:aria-disabled:cursor-default`.
- The roving selector `ITEMS` stays `[role^=menuitem]:not(:disabled)`. An `aria-disabled` item has no `disabled` attribute, so it stays in the roving order without a change.
- `Menu` passes `touch` to its items through `MenuCtx`, next to `close`.
- Don't refactor the three Stage 3 `alertCls.replace(...)` copies in this stage (Stage 5 polish).

- [ ] **Step 1: Write the failing tests** in `tests/ui-menu.test.tsx`. Leave the existing tests unchanged.

```ts
it('MenuCheckboxItem exposes menuitemcheckbox with aria-checked, draws a check when on, toggles, closes and refocuses', …)
it('focusableWhenDisabled: the item is aria-disabled, arrows reach it, Enter and click do not fire and the menu stays open', …)  // Review Focus 1
it('keepFocus: activating closes without moving focus to the trigger', …)   // activeElement !== trigger
it('refocusOnOutside: an outside pointerdown closes and focuses the trigger; without it focus is not moved', …)
it('touch: every row carries ov:min-h-11 and no coarse-only floor', …)       // className.split(' ') contains 'ov:min-h-11'
```

  In `tests/ui-kit.test.ts`:
  - `inputCls === \`${inputBaseCls} ov:w-full\``, and `inputBaseCls` has no `ov:w-` token.
  - `menuItemTouchCls` contains `ov:min-h-11` and not `ov:coarse:min-h-11`.
  - `errorAlertCls` contains `ov:text-error` and not `ov:text-text`.
  - Add `menuItemTouchCls` and `inputBaseCls` to the §6.8 builder list (`:132`).
- [ ] **Step 2: Confirm they fail.** Run `bunx vitest run tests/ui-menu.test.tsx tests/ui-kit.test.ts`. Expected: FAIL (missing exports).
- [ ] **Step 3: Implement** the props and exports above.
- [ ] **Step 4: Run the checks.**
  - `bunx vitest run tests/ui-menu.test.tsx tests/ui-kit.test.ts tests/xlsx-viewer-toolbar.test.tsx tests/ui-*.test.tsx`: the Stage 2 ⋯ menu users are unchanged.
  - `bunx tsc --noEmit`
  - The build, plus a grep of `dist/style.css` for `aria-disabled\:opacity-50`, `aria-disabled\:text-muted` and `aria-disabled\:cursor-default`.
  - The eager budget.
  - Expected: PASS.
- [ ] **Step 5: Commit** `feat(ui): menu checkbox items, reachable disabled items, keep-focus items and touch rows (restyle stage 4)`.

### Task 2: More menu and Present split on the kit menu

**Files:**
- Modify: `src/components/paged/MoreMenu.tsx`, `src/components/paged/PagedToolbar.tsx` (only `PresentMenu`, lines 71–208, and the `MENU_ITEM` constant)
- Test: `tests/paged-toolbar.test.tsx`, `tests/paged-present-button.test.tsx`

**Interfaces:**
- Consumes `Menu`, `MenuItem`, `MenuCheckboxItem` (`touch`, `refocusOnOutside`, `focusableWhenDisabled`, `keepFocus`) from Task 1.
- Produces the unchanged exports `MoreMenu({ items, buttonClass }: { items: readonly MoreItem[]; buttonClass: string })` and `MoreItem`.
- **MoreMenu:**
  - It is `<Menu label="More options" align="end" touch refocusOnOutside trigger={t => <button {...t} type="button" aria-label="More options" data-ov-control="more" className={buttonClass}><Icon icon={Ellipsis} name="ellipsis" /></button>}>`.
  - Each item maps as follows:
    - `checked !== undefined` → `MenuCheckboxItem` (`onCheckedChange={() => item.onSelect()}`)
    - otherwise → `MenuItem`
    - `disabled` → `disabled` + `focusableWhenDisabled`
    - `takeFocus` → `keepFocus`
    - `icon` → `icon`
  - No `description`: the label text must equal `item.label` (pinned at `paged-toolbar.test.tsx:192`).
  - Remove `ITEM`, `Pop`, `Presence` and the hand-written key and outside-click code.
- **PresentMenu:**
  - It is `<Menu label="Present options" align="start" touch={false} refocusOnOutside>`. The trigger is the chevron with `title`, `data-ov-control="present-more"`, `onPointerEnter={preload}`, `onFocus={preload}` and `onClick={e => { preload(e); t.onClick() }}`.
  - The three items are `MenuItem keepFocus` with a 14 px `Presentation` icon.
  - The main Present button is unchanged, apart from the toolbar's class (Task 3).
  - Remove `MENU_ITEM` and the hand-rolled roving code.
- **Keep these pins unchanged:**
  - `tests/paged-toolbar.test.tsx:192` (item texts, first-item focus, wrap, Escape refocus, outside-click refocus, `menuitemcheckbox` `aria-checked`), `:400` and `:411`
  - `tests/ui-owner-document.test.tsx:34,:45` (`MoreMenu` rendered directly with `buttonClass=""`, owner-document outside click, arrows on the menu element)
  - `tests/paged-present-button.test.tsx:57,:73,:111,:128,:148,:167,:184`
  - `tests/ui-icon-fill.test.tsx:28`
  - If `:111` or `:128` changes its preload count because `refocusOnOutside` focuses the chevron, report it. Don't adjust the count to pass: suppress the duplicate instead.

- [ ] **Step 1: Write the failing tests** in `tests/paged-toolbar.test.tsx`:

```ts
it('compact More: Copy with no selection is aria-disabled, reachable, and does nothing on Enter', …)   // Review Focus 1
it('compact More: Fit is a checkbox item with a right-aligned check when fit is on; rows use the kit panel', …)  // menu has ov:rounded-panel, ov:shadow-popover; svg[data-icon="check"] only when checked
```

  In `tests/paged-present-button.test.tsx`, add:

```ts
it('Present options is a kit menu: items carry the menu row class and the panel the popover classes', …)
```

- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.**
  - jsdom: `tests/paged-*.test.tsx`, `tests/ui-owner-document.test.tsx`, `tests/ui-icon-fill.test.tsx`, `tests/viewer-chrome.test.tsx`, `tests/ui-menu.test.tsx`
  - browser `chromium`: `paged-toolbar.spec.ts` (`:176`, `:412`, `:575`, `:594`), `ui-motion.spec.ts`, `ui-icon-fill.spec.ts`
  - tsc and the eager budget
  - Expected: PASS.
- [ ] **Step 5: Commit** `feat(paged): More and Present menus on the kit menu (restyle stage 4)`.

### Task 3: Paged toolbar row, status line and print notice

**Files:**
- Modify: `src/components/paged/PagedToolbar.tsx` (constants at lines 54–63 and the JSX at 295–381), `src/components/paged/PagedChrome.tsx` (print notice, lines 141–147)
- Test: `tests/paged-toolbar.test.tsx`, `tests/paged-print-notice.test.tsx`, `tests/viewer-chrome.test.tsx`

**Interfaces:**
- Consumes `iconButtonCls`, `buttonCls`, `errorAlertCls` and `alertCls` from the kit.
- **Button classes:**
  - `button(compact)` returns:
    - regular: `${iconButtonCls} ov:shrink-0 ov:aria-pressed:bg-hover ov:aria-pressed:text-text ov:disabled:text-muted`
    - compact: the same plus `ov:min-h-11 ov:min-w-11`
  - Remove `BASE`, `FOCUS` and `MOTION`. `iconButtonCls` already carries the motion, focus and disabled styles.
  - Remove `aria-pressed:bg-header-active` and `aria-pressed:text-accent`. The pressed Fit now uses the grey active state, as the sheet toolbar's toggles do.
- **Zoom readout ("Reset zoom"):** `${buttonCls('ghost', 'sm')} ov:shrink-0 ov:min-w-11 ov:tabular-nums`, keeping the `<Tick>`. Remove `font-[600]`. When compact, it is `buttonCls('ghost', 'sm').replace('ov:px-2', 'ov:px-1')` plus the same extras and `ov:min-h-11`, so it is no wider than today's `px-1` (Review Focus 2).
- **Copy** (regular only; it grows to show "Copied"): `btn` with `ov:size-(--ov-control-height) ov:p-0` replaced (`.replace`) by `ov:h-(--ov-control-height) ov:min-w-(--ov-control-height) ov:px-1.5 ov:py-0`, plus `ov:data-[state=copied]:text-text`. The "Copied" span is `ov:text-sm ov:text-text`.
- **Page navigation:** Prev, position and Next stay in one `ov:flex ov:items-center ov:gap-0.5` group. The position span is `ov:px-1 ov:text-sm ov:text-text ov:tabular-nums ov:whitespace-nowrap`.
- **Zoom group:** `officeview-zoom-controls` keeps its test id, with `ov:gap-0.5`.
- **Title:** `ov:font-medium` replaces `ov:font-[600]`. It keeps `ov:truncate`.
- **Root:**
  - regular: `ov:gap-1 ov:px-2 ov:py-0`
  - compact: `ov:gap-0 ov:px-1 ov:py-0`
  - shared: `ov:flex ov:items-center ov:shrink-0 ov:min-w-0 ov:bg-chrome ov:text-text ov:border-b ov:border-border ov:text-base`
  - The inline `style.height` is unchanged (40 or 48).
- **Dividers** follow S4-R4. The class stays `ov:w-px ov:h-5 ov:mx-1 ov:shrink-0 ov:bg-border`.
- **Print notice** (`PagedChrome.tsx`):
  - The box keeps its inline position style (pinned at `paged-print-notice.test.tsx:21`). When a notice is shown, its class is `${alertCls} ov:flex ov:items-center ov:gap-2 ov:bg-surface ov:shadow-popover`.
  - Dismiss uses `iconButtonCls` with the `X` icon, so it is 30 px, or 44 px on a coarse pointer. It keeps its name and its empty text.
- **PagedStatus:** no change (S4-R10). The test below pins it.
- **Keep these pins:**
  - `tests/paged-toolbar.test.tsx:73` (title `ov:truncate`, `1 / 3`, status text), `:147` (40, 48 and 24 heights), `:171` (`/ov:(coarse:)?min-h-11/` on every compact button), `:200-226` (Find and Cmd-F focus), `:417` (no digits while pending)
  - `tests/viewer-chrome.test.tsx:185-210`: the count stays exactly `3 + 3 + 3*8 + 6 + 3`. Add no tabbable controls.
  - `tests/officeview-zoom.test.tsx`
  - `tests/paged-print-notice.test.tsx:15-25`
  - browser `paged-toolbar.spec.ts`: `:91`, `:115` (placeholder = bar, CLS ≤ 0.001), `:176`, `:208-233` (the Tab order `['Next page','Reset zoom','Zoom in','Fit to width','Search document','Print','Document viewer']` and the outline contrast), `:356` (hostile host), `:412`, `:611`
  - `ui-chrome-geometry.spec.ts` (`PAGED_COMPACT` ≥ 44 coarse, the host-isolation block)
  - `ui-host-isolation.spec.ts`

- [ ] **Step 0: Measure the base.** On `a95a81f0`, record the compact toolbar's `scrollWidth` and its rightmost control's right edge at 375 px on a fine pointer, with a 100-page document at zoom 250%. Put both numbers in the report; Task 6 asserts the new bar is no wider.
- [ ] **Step 1: Write the failing tests** in `tests/paged-toolbar.test.tsx`:

```ts
it('regular toolbar: every button but Copy and Reset zoom is a kit ghost icon button (ov:size-(--ov-control-height)); no ov:h-7, ov:font-[600] or ov:outline-offset-1 anywhere in the bar', …)
it('Copy grows to show Copied: it has ov:min-w-(--ov-control-height) and no ov:size-(--ov-control-height)', …)
it('Fit pressed uses the grey active state: ov:aria-pressed:bg-hover, never ov:aria-pressed:bg-header-active', …)
it('compact toolbar: every button has unconditional ov:min-h-11 and ov:min-w-11', …)
it('the status line is muted 12 px on the chrome background', …)   // classes ov:text-sm ov:text-muted ov:bg-chrome ov:border-t; style.height '24px'
```

  In `tests/paged-print-notice.test.tsx`, add: the shown notice box has `ov:bg-surface`, and Dismiss has the `iconButtonCls` tokens.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Run the checks.**
  - jsdom: `tests/paged-*.test.tsx`, `tests/viewer-chrome.test.tsx`, `tests/officeview-zoom.test.tsx`, `tests/ui-*.test.tsx`
  - browser `chromium`: `paged-toolbar.spec.ts`, `ui-chrome-geometry.spec.ts`, `ui-host-isolation.spec.ts`, `ui-motion.spec.ts`, `paged-charts.spec.ts`
  - tsc; the build and a grep of `dist/style.css` for `aria-pressed\:bg-hover`, `data-\[state\=copied\]\:text-text`, `min-w-\(--ov-control-height\)`, `px-1\.5` and `gap-0\.5`
  - the eager budget
  - Expected: PASS.
- [ ] **Step 5: Commit** `feat(paged): one compact row of kit icon buttons; status and print notice on the kit (restyle stage 4)`.

### Task 4: Streamed views' chrome

**Files:**
- Modify:
  - `src/components/remote/RemotePrint.tsx`: `BAR`, `SURFACE` and `BUTTON` become classes, plus the dialog and the `placement` option.
  - `src/components/remote/RemoteDocView.tsx`: lines 101 and 170–175.
  - `src/components/remote/RemoteSheetView.tsx`: lines 55–78.
  - `src/components/remote/textUnavailable.ts`
  - `src/components/viewerControls.tsx`: only the `floating` branch of `SearchBar`.
- Test:
  - `tests/stream/remote-print-ui.test.tsx`, `tests/stream/remote-print-ended.test.tsx`, `tests/stream/remote-sheet-view.test.tsx`, `tests/office-file-stream.test.tsx`
  - `tests/viewer-chrome.test.tsx`
  - new `tests/browser/stream-ui-restyle.spec.ts`

**Interfaces:**
- Consumes `buttonCls`, `inputBaseCls`, `iconButtonCls`, `errorAlertCls`, `footnoteCls`, `dialogBackdropCls`, `dialogPanelCls`, `dialogTitleCls` and `focusRing` from the kit.
- `useRemotePrint(doc, o: { allowPrint; title?; themeRoot; lead?; noun?; placement?: 'overlay' | 'toolbar' })`: the default is `'overlay'`, and `bar?: CSSProperties` is removed.
- `export function remoteButtonCls(placement: 'overlay' | 'toolbar'): string`, in `RemotePrint.tsx`, replaces the exported `BUTTON`:
  - overlay: `buttonCls('outline', 'sm')`
  - toolbar: `${buttonCls('ghost')} ov:shrink-0`
- **The bar:**
  - overlay: `ov:absolute ov:top-2 ov:left-3 ov:flex ov:flex-wrap ov:items-center ov:gap-2 ov:max-w-[calc(50%-12px)]`
  - toolbar: `ov:relative ov:flex ov:flex-wrap ov:items-center ov:gap-1`
- **Print and Present** follow S4-R9, with a 14 px icon and the label `Print` or `Present` as text. In the toolbar, the label is wrapped in `ov:coarse:sr-only`, so the accessible names are unchanged.
- **Progress:**
  - A chip `ov:inline-flex ov:items-center ov:gap-2 ov:rounded-control ov:border ov:border-border ov:bg-surface ov:px-2 ov:py-0.5 ov:text-sm ov:text-muted`.
  - It holds the `aria-live` text and Cancel (`buttonCls('ghost', 'sm')`).
- **Print notice:** `role="alert"` with `${errorAlertCls} ov:bg-surface`.
- **Range dialog** (S4-R5):
  - The backdrop (`dialogBackdropCls`) contains the panel. The panel is `role="dialog" aria-modal aria-label`, with `onKeyDown` and the ref, and the class `dialogPanelCls`.
  - Title: `<h2 className={dialogTitleCls}>Print {noun}</h2>`.
  - The From and To labels are `ov:inline-flex ov:items-center ov:gap-2 ov:text-sm`. Their inputs are `${inputBaseCls} ov:w-20`.
  - The limit lines use `footnoteCls`.
  - The footer row is `ov:flex ov:justify-end ov:gap-2 ov:pt-3`, with Cancel (`buttonCls('outline')`) then Print (`buttonCls('default')`).
  - The Tab trap, Enter-to-submit, Escape and focus return are unchanged.
- **RemoteDocView:**
  - The status line becomes `role="status"` with `ov:text-sm ov:text-muted ov:px-3`. It keeps the inline `minHeight: '1lh'`.
  - The present notice and the ended alert use `${errorAlertCls} ov:mx-3 ov:my-1 ov:bg-surface`.
  - The ended text follows S4-R6. RemoteSheetView's ended alert gets the same class and text.
- **Floating SearchBar** (only RemoteText uses it):
  - The arrows become `${iconButtonCls} ov:shrink-0`.
  - The input becomes `${inputBaseCls} ov:w-37 ov:min-w-0 ov:shrink ov:basis-24 ov:grow ov:max-w-37`. This drops `h-7`, `text-[14px]`, `outline-none`, `focus-visible:border-accent` and the own `FOCUS`.
  - The container keeps every pinned class and swaps `SURFACE` for `ov:rounded-panel ov:border ov:border-border ov:bg-surface ov:shadow-popover`.
  - Remove `ICON_BUTTON` and `FOCUS` if nothing else uses them; `ZoomControls` keeps its own until Stage 5.
- **Keep these pins:**
  - `tests/viewer-chrome.test.tsx:150-157` (floating: `ov:max-w-[calc(100%-24px)]`, `ov:box-border`, `ov:flex-wrap`, input `ov:min-w-0`) and `:166-176` (coarse pair on every labelled control, input `ov:w-37`)
  - `tests/stream/remote-print-ui.test.tsx` (`style[data-ov-print-guard]`, role and name lookups)
  - `tests/stream/remote-present-start.test.tsx` (`button[data-ov-present-button]`)
  - `tests/stream/remote-text.test.tsx`, `tests/stream/remote-sheet-view.test.tsx:105`
  - browser: `stream-print.spec.ts` (`getByLabel('From'|'To')`, the button named `Print` inside the dialog), `stream-viewer.spec.ts:38`, `stream-sheet.spec.ts:146`
- **Update (deliberate change a):** `tests/stream/remote-print-ended.test.tsx:92,:165` and `tests/office-file-stream.test.tsx:49,:60` get the S4-R6 strings.

- [ ] **Step 1: Write the failing tests.**
  - `tests/stream/remote-print-ui.test.tsx`:

```ts
it('the range dialog is the kit modal shell: scrim backdrop, panel, h2 title, Cancel then Print with kit classes', …)
it('Tab from Print wraps to From and Shift+Tab from From wraps to Print; Escape returns focus to the Print button', …)   // Review Focus 5
it('no remote control carries an inline style; each declares ov: colour, background, padding and border utilities', …)  // Review Focus 4, the viewer-chrome §6.8 regexes
it('toolbar placement renders ghost toolbar buttons; overlay placement renders outline sm buttons', …)
```

  - `tests/stream/remote-print-ended.test.tsx`: the ended alert reads `This viewing session has ended.` with `data-stream-error="revoked"`, and has `ov:text-error`.
  - `tests/stream/remote-sheet-view.test.tsx`: `TEXT_UNAVAILABLE` equals the S4-R6 sentence.
  - `tests/viewer-chrome.test.tsx`: the floating arrows contain the `iconButtonCls` tokens, and the floating input has no `ov:h-7`.
- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Browser twin, `tests/browser/stream-ui-restyle.spec.ts`** (the `stream` project, which needs the stream harness):
  - Open with `doc=lo-tdf104788.pptx&print=cap2`, the `stream-print.spec.ts` pattern.
  - Print and Present are ≥ 30 px high and have a 1 px border.
  - The open dialog at 390 × 844 with touch has its panel inside the viewport. Its backdrop's computed background equals `--ov-color-scrim`.
  - In dark mode, the panel background is rgb(24, 24, 27). Use the harness's theme parameter if `src/debug/stream-viewer.html` has one. Otherwise use `emulateMedia({ colorScheme: 'dark' })` with the default `system` theme; if neither reaches the root, add a `theme` query parameter to the debug harness.
- [ ] **Step 5: Run the checks.**
  - jsdom: `tests/stream/*.test.tsx`, `tests/office-file-stream.test.tsx`, `tests/xlsx-stream-a11y.test.tsx`, `tests/viewer-chrome.test.tsx`, `tests/officeview-search.test.tsx`, `tests/xlsx-viewer-chrome-glyphs.test.tsx`
  - browser: `--project stream` (`stream-*.spec.ts`, which covers the 12 px status line's reserved `1lh`)
  - tsc, the CSS grep and the eager budget
  - Expected: PASS.
- [ ] **Step 6: Commit** `feat(stream): streamed views' print, present, find and notices on the kit (restyle stage 4)`.

### Task 5: Presenter window on the kit (S4-R7, S4-R8)

**Files:**
- Modify:
  - `src/slideshow/presenter/PresenterView.tsx` (the section at line 348, controls at 354, 358 and 378–386)
  - `src/slideshow/presenter/notes.tsx:78-79`
  - `src/slideshow/presenter/grid.tsx:150,177`
  - `src/slideshow/presenter/screens.ts` (the drag hint's `Dismiss`, about line 273: `dismiss.className = buttonCls('outline', 'sm')`)
  - `src/styles/officeview.css` (the presenter block, lines 441–671)
- Test: `tests/slideshow-presenter-view.test.tsx`, `tests/slideshow-screens.test.ts` (the drag hint), new `tests/browser/slideshow-ui-restyle.spec.ts`

**Interfaces:**
- Consumes `buttonCls`, `inputBaseCls` and `focusRing` from the kit. Import them from `../../components/ui/kit`; this is allowed because `slideshow/` is lazy. Don't import `menu.tsx` or lucide here.
- **The section:** `<section data-officeview-presenter-view="" data-ov-theme-root="" data-ov-theme="dark" …>`.
- **Controls** follow S4-R8.
  - The `Go to slide` input: `${inputBaseCls} ov:w-20`.
  - `Black screen`: `${buttonCls('outline')} ov:aria-pressed:bg-accent ov:aria-pressed:text-on-accent`.
  - Grid thumb buttons: `ov:border ov:border-border ov:bg-surface ov:text-text ov:p-1 ov:rounded-control ov:cursor-pointer ov:hover:bg-hover ${focusRing}`.
- **CSS:**
  - Delete the generic rule `[data-officeview-presenter-view] button, … input` (lines 569–578) and its `button`, `:disabled` and `[aria-pressed="true"]` siblings (579–589).
  - Narrow the focus rule (line 590) to `[data-ov-theme-root] [data-officeview-presenter-view] [tabindex]:not(button):focus-visible, [data-ov-theme-root] [data-officeview-presenter-view]:focus-visible`, with `outline: 2px solid var(--ov-color-ring); outline-offset: 2px`.
  - In the grid's `li button` rule, keep only the geometry properties (display, flex, align, gap, width, height). Padding moves to the class (`ov:p-1`).
  - Replace the literal colours as S4-R7 says. The view's `font` becomes `14px/1.4 var(--ov-font-family)`.
  - Keep every `@media print` presenter rule.
- **Keep these pins:**
  - `tests/slideshow-presenter-view.test.tsx`: every aria-label, the notes' inline `fontSize`/`userSelect`, the key rules, `:509` and `:627` (print CSS)
  - `tests/slideshow-presenter-window.test.tsx:358,:421`
  - `tests/stream/remote-show-presenter-*.test.tsx`, `tests/slideshow-session.test.tsx`
  - browser `slideshow-presenter.spec.ts` (its clicks by aria-label, and `:108`/`:122` `officeview.css` in the popup's `styleSheets`), `stream-present.spec.ts`

- [ ] **Step 1: Write the failing tests** in `tests/slideshow-presenter-view.test.tsx`:

```ts
it('the presenter view is a dark theme root', …)   // section[data-ov-theme-root][data-ov-theme="dark"]
it('every presenter control carries kit classes and the §6.8 colour, background, padding and border utilities', …)  // Review Focus 4: all buttons + the input in the view, grid and notes
it('Next is the primary button, Pause and Reset are ghost, Black screen shows its pressed state through aria-pressed utilities', …)
it('the presenter stylesheet has no Fluent greys and no generic control rule', …)
// reads officeview.css: the presenter block contains none of #201f1e #2b2a29 #3b3a39 #605e5c #c8c6c4 #a19f9d,
// and no selector "[data-officeview-presenter-view] button,"
```

  In `tests/slideshow-screens.test.ts`, the drag hint's `Dismiss` carries the `buttonCls('outline', 'sm')` tokens.

- [ ] **Step 2: Confirm they fail.**
- [ ] **Step 3: Implement.**
- [ ] **Step 4: Browser twin, `tests/browser/slideshow-ui-restyle.spec.ts`** (the `slideshow` project; reuse the `startWithPopup` pattern from `slideshow-presenter.spec.ts:47-54`):
  - Under `emulateMedia({ colorScheme: 'light' })`, the popup's view background is rgb(9, 9, 11) and its text is rgb(250, 250, 250). `Next slide` has background rgb(250, 250, 250). `Previous slide` has a 1 px rgb(39, 39, 42) border (Review Focus 3).
  - Clicking `Black screen` sets its background to the accent rgb(250, 250, 250).
  - Keyboard focus on `Next slide` draws a 2 px solid outline.
- [ ] **Step 5: Run the checks.**
  - jsdom: `tests/slideshow-*.test.tsx`, `tests/stream/remote-show*.test.tsx`, `tests/ui-theme-foundation.test.tsx`
  - browser: `--project slideshow`, plus `--project stream -g present`
  - tsc, the CSS grep and the eager budget
  - Expected: PASS.
- [ ] **Step 6: Commit** `feat(slideshow): presenter window controls and layout on the kit, forced dark (restyle stage 4)`.

### Task 6: Stage evidence (the controller opens the PR)

**Files:**
- Create: `tests/browser/ui-restyle-paged.spec.ts` (the `chromium` project)
- Evidence: `.superpowers/sdd/stage4/evidence/s4-*.png` (a new directory beside `stage4-recon/`)

- [ ] **Step 1: Write `ui-restyle-paged.spec.ts`.** Use `src/debug/viewer-e2e.html` with a DOCX and a PPTX built as in `ui-motion.spec.ts:59-61`.
  - **Desktop, 1280, fine pointer:**
    - The toolbar is one row: every visible child is centred on one line, ±1 px.
    - Its height is 40, and every icon button is 30 × 30.
    - The status line's font size is 12 px, its colour is `--ov-color-muted`, and its background is `--ov-color-chrome`.
  - **Phone, 390, touch (`hasTouch`, `isMobile`):**
    - Every toolbar control and every open More-menu row is ≥ 44 × 44.
    - Nothing's right edge passes 390.
    - Repeat at 375 on a fine pointer with a 100-page document at zoom 250%. The bar's `scrollWidth` is ≤ the base number from Task 3 Step 0 (Review Focus 2).
  - **Light and dark (`theme` query or `emulateMedia`):**
    - The More menu panel background is `--ov-color-surface`: rgb(255, 255, 255) in light, rgb(24, 24, 27) in dark.
    - The pressed Fit background is `--ov-color-hover`: rgb(244, 244, 245) in light, rgb(39, 39, 42) in dark.
  - **Host isolation:** with `?host=first|last` (the `ui-chrome-geometry.spec.ts` hostile sheet), the toolbar buttons' and menu rows' box, colours and padding equal the clean run.
  - **Reduced motion:** with the More menu open under `reducedMotion: 'reduce'`, no animation runs longer than 1 ms, and every `[class*="ov:motion-reduce:transition-none"]` computes `transition-property: none`.
- [ ] **Step 2: Screenshots,** in light and dark, at 1280 and at 390 with touch. Save them as `s4-*.png` in `.superpowers/sdd/stage4/evidence/`:
  - the DOCX toolbar and status
  - the compact toolbar with More open
  - the PPTX toolbar with Present options open
  - the print notice
  - the streamed deck's Print and Present bar, the range dialog and the floating Find (from `stream-ui-restyle.spec.ts`)
  - the presenter popup and the swap host (from `slideshow-ui-restyle.spec.ts`)

  Record console errors and warnings, and flag any borderless or illegible control.
- [ ] **Step 3: Gates.**
  - `~/.claude/trust-kit/hooks/stop-gate.sh --all`
  - `bun run build && bun scripts/eager-budget.ts` (≤ 38720; report the number)
  - `OV_MODULE_MAP=1 bun run build && bun scripts/check-eager.ts`
  - `tests/ui-eager-graph.test.ts`
  - The full jsdom suite, with failures classified against the known list: corpus ENOENT, the `slideshow-screens` popup, and the load-only flakes `xlsx-viewer-worker-overflow`, `ui-canvas-theme` and `xlsx-viewer-paged-viewer` "unknown rows paint pending".
  - Browser: `--project chromium` (paged, `ui-*`), `--project stream` and `--project slideshow`. WebKit baselines can't be generated locally; say so.
- [ ] **Step 4: Report** the results, the CSS-grep lists from each task, and every edited test `file:line`. The controller writes the PR (evidence-pr).
