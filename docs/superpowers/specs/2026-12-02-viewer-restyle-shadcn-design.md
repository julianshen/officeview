# Viewer restyle: the shadcn look (design)

Status: approved by the owner, 2026-12-02. Mockups shown and chosen in the visual companion:
`.superpowers/brainstorm/55578-1796146585/content/` (`look-density.html`, `palette.html`, `toolbar.html`).

## Intent

The owner finds the viewer's interface unprofessional. The trigger was the spreadsheet sort and filter menu:

- Every action is a large bordered button.
- Internal status text ("Resolved source range.") shows up in the menu.
- Labels are misplaced: "Search" sits after the Filter method select.
- Each value row has an "Inspect" button.
- The title says "Filter column C" instead of the column's name.

The aim is a clean, professional, streamlined interface across the **whole viewer**, in the visual language of shadcn/ui.

"Done" means the owner opens any viewer surface and it looks like one coherent product, on a par with Linear, Notion or a shadcn-built app.

## Decisions made by the owner

| Question | Decision |
| --- | --- |
| Scope | The whole viewer's interface (every surface listed below), not only sort and filter. |
| Approach | **A: shadcn's look, built into our own components.** No Radix, and no new runtime dependencies. |
| Density | **Compact** (Linear or Notion density, close to Excel). |
| Colour | **Neutral: pure shadcn.** Zinc greys, a near-black primary that flips to near-white in dark mode, grey active states, no blue accent in the chrome. |
| Spreadsheet toolbar | **One row, with worksheet tabs along the bottom of the grid**, as in Excel. |

### Approaches considered

- **A: shadcn look, our own components (chosen).**
  - The tokens move to shadcn's values.
  - A small internal kit (`src/components/ui`) replaces the ad-hoc class strings.
  - Each surface is relaid on the kit.
  - Keeps today's tested keyboard and screen-reader behaviour and adds no dependency.
  - Cost: every surface is reworked.
- **B: real shadcn, with Radix in the library.** Rejected:
  - Every installer would get a new runtime dependency, roughly 10–25 KB gzipped.
  - Radix portals render outside the scoped theme root, which breaks shadow-DOM hosts.
  - It would replace keyboard handling that already has tests.
- **C: tokens only.** Rejected: it doesn't fix the layout and wording problems that prompted the request.

## Goals

1. **One visual language across all surfaces**, using the shadcn component conventions:
   - Buttons in four variants: `default` (primary), `outline`, `ghost` and `destructive`, and two sizes, `default` and `icon`.
   - Input, Select, Checkbox, Separator, Label.
   - A menu: a popover with rows, row icons, separators, section labels and a right-aligned shortcut or check.
   - A dialog shell: title, optional description, body, and a footer with actions on the right.
   - A tabs strip.
2. **Compact metrics:**
   - Controls are 30 px high, with 6 px radius on controls and 10 px on popovers and dialogs.
   - Body text is 13 px; muted and secondary text is 12 px.
   - Menu rows are 30 px high with 8 px horizontal padding.
   - A 4 px spacing grid.
   - On coarse pointers (`ov:coarse:`), every interactive target stays at least 44 × 44 px, as today.
3. **Neutral palette** (light, then dark), following shadcn's zinc theme:
   - Surfaces: white, and `#09090b`/`#18181b`.
   - Border: `#e4e4e7`, and `#27272a`.
   - Text: `#09090b`, and `#fafafa`.
   - Muted text: `#71717a`, and `#a1a1aa`.
   - Hover and active: `#f4f4f5`, and `#27272a`.
   - Primary: `#18181b` with text `#fafafa`; in dark mode, `#fafafa` with text `#18181b`.
   - Focus ring: neutral grey (`#a1a1aa`, and `#71717a`), a 2 px outline with offset.
   - Popover shadow: soft and layered, as in shadcn.
   - **Canvas colours do not change:**
     - the green cell selection
     - the find highlight colours
     - white paper in both themes
     - the pending and freeze colours
4. **The spreadsheet toolbar is one row:**
   - A name box that shows the active cell and jumps to an A1 address on Enter. It replaces the "Go To cell" input and its Go To button.
   - Copy and Print.
   - The Find field on the right, with its next and previous controls.
   - A ⋯ menu holding "Cell addresses: Displayed cell / Original cell" (today's "Address space" select) and "Reset column sizes".
   - The Pivot fields toggle stays in the toolbar whenever the sheet has pivots.
   - Worksheets move from the select to a **tabs strip under the grid**:
     - The active tab is raised.
     - The strip scrolls horizontally when tabs overflow, with scroll buttons at the ends.
     - A tab shows the sheet name and truncates long names, with the full name available as its accessible name and tooltip.
5. **The paged toolbar** (Word, PowerPoint, RTF and the PDF-style page view) gets the same treatment:
   - one compact row of ghost icon buttons
   - page navigation and zoom grouped
   - less-used actions in the existing More menu, restyled as a kit menu
   - The status bar becomes muted 12 px text on the chrome background.
6. **Content and wording fixes on the way.** Each surface reads as a product, not as a debugging aid:
   - Menus and dialogs are titled with the user's terms: the column's header text when it has one, otherwise "Column C".
   - Internal status lines such as "Resolved source range." are not shown. Progress and errors still are, as a muted line or an inline alert.
   - Every function stays.

## Surfaces in scope (inventory)

**Spreadsheet** (`src/components/xlsx`):

- **Toolbar and navigator:**
  - `sheet-toolbar`, `sheet-navigator` (`SheetNavigator.tsx`), `sheet-actions`, `sheet-search`, `sheet-zoom`
  - The new tabs strip replaces the worksheet select.
- **Column header lane:** the filter and sort buttons (`header-actions`, `GridHeaders.tsx`), with restyled icons and states.
- **Filter menu** (`FilterDropdown.tsx`) and condition editor (`ConditionEditor.tsx`), laid out as in the mockup:
  1. Title row: the column name, with a close button.
  2. Sort rows (ghost menu rows with icons) and a separator.
  3. Filter method select ("Filter by values" or custom conditions).
  4. Search field, with "Use wildcards" as a small checkbox under it.
  5. A bordered, scrollable value list: a "(Select all)" row, the value rows, then "(Blanks)", and next-page loading for long lists.
  6. Footer: "Clear filter" (ghost) on the left; Cancel (outline) and OK (primary) on the right.
  - "Clear all filters" moves to a muted row in the menu.
  - **"Inspect"** (it reveals a value's full text) becomes a per-row affordance shown on row hover and focus, or the full text in the row's tooltip. It never appears as a column of buttons.
- **Sort dialog** (`SortDialog.tsx`): kit dialog shell.
- **Pivot surfaces** (`pivot/`):
  - field menu, page menu, value-settings dialog, group dialog
  - the field list (docked panel on desktop, bottom sheet on touch), with kit chips and the Actions menu as a kit menu
  - pivot buttons (`PivotButtonLayer.tsx`)
- **Slicer and timeline layers:** only their DOM controls are restyled. What a slicer or timeline *draws* follows the workbook's styles and does not change.
- **`ViewerStatus.tsx`** and stale marks: muted text and inline alerts.
- **Resize handles and guide:** neutral colours.

**Paged documents** (`src/components/paged`): `PagedToolbar.tsx`, `MoreMenu.tsx`, `PagedStatus.tsx`, `PagedChrome.tsx`.

**Streamed views** (`src/components/remote`): any chrome they render uses the kit.

**Slideshow chrome:** the presenter window's existing controls use the kit (see call 5 below). The slides themselves are untouched.

## Non-goals

- No change to anything drawn on canvas: document content, cell selection, find highlights, conditional formatting, charts, slicer or timeline drawings, slides.
- No new features. Per-value counts in the filter list (shown in an early mockup) are **out**: the filter session does not supply them.
- No change to the website (`site/`), which may get its own pass later.
- No change to public props, callbacks or exports.

## Anti-goals (failures even if it "works")

- A new runtime dependency, or Radix or another primitive library in the published package.
- Breaking the eager budget. The ceiling is `EAGER_BUDGET` = 38,720 B gzip of `dist/index.js`; 0.11.0 is at 36,853 B. The kit must live in lazy chunks wherever the surfaces using it are lazy.
- Styles leaking out of the theme root. Today's scoping stays: no preflight, utilities scoped to `[data-ov-theme-root]` by `scripts/postcss-ov-scope.ts`, and the `ov` prefix.
- A regression in keyboard or screen-reader behaviour:
  - focus order
  - roving focus in menus
  - Escape closes
  - focus returns to the opener
  - `aria-*` names (except deliberate wording changes, which are listed in the plan and updated in tests)
- Touch targets under 44 px on coarse pointers.
- A host's rebranding stops working. The public `--ov-color-*` token names stay; only their default values change. New tokens are allowed; removing or renaming tokens is not.

## Constraints

- Styling is Tailwind v4 in `src/styles/officeview.css`:
  - prefix `ov`
  - semantic theme mapped to `--ov-*` tokens
  - `@custom-variant coarse`
  - token defaults mirrored in `src/styles/tokens.ts` and kept in step by `tests/ui-theme-foundation.test.tsx`
- Icons are Lucide (`lucide-react`, already a dependency). Use the outline style; the PR #14 lesson was to never pass `fill={undefined}`.
- Dark mode uses the existing `data-ov-theme` (`light`, `dark`, `system`).
- The project rules for user-facing changes apply:
  - runtime-verify evidence, as screenshots of every surface in light and dark at desktop and phone width
  - an evidence PR
  - a different-family reviewer
- PRs stay reviewable (about 400 changed lines when not mechanical), so the work ships in stages.

## Staging (proposal; the plan fixes it)

**Release cadence (owner, 2026-12-02):** each stage merges to `main` after review, and one release (0.12.0) ships when all five stages are in. Between stages, `main` may look half-converted. That is accepted, and no stage keeps the old look as a compatibility layer.


1. **Foundation:**
   - new token values
   - the radius, shadow and type scale
   - the `src/components/ui` kit, with tests for its keyboard behaviour
   - Ship with one surface converted (the filter menu), to prove the kit.
2. **Spreadsheet:**
   - the toolbar row with name box and ⋯ menu, the worksheet tabs strip, the header lane
   - sort dialog, condition editor, status
3. **Pivot surfaces.**
4. **Paged toolbar, More menu, status, streamed views, slideshow controls.**
5. **Polish:**
   - a consistency pass with screenshots of every surface
   - remove the old class constants (`controlUi.ts`)
   - CHANGELOG and README notes on the new look and the new token defaults

## Calls made in the design (controller's, for owner review)

These came out of the builder check. Each is my call, not the owner's, and can be overridden.

1. **Tokens:**
   - `accent` becomes the neutral primary: `#18181b`, or `#fafafa` in dark mode, with `on-accent` set to match.
   - `header-active` is neutralised to `#e4e4e7`, or `#3f3f46` in dark mode.
   - One new token, `ring`, holds the focus colour.
   - So a host that sets `--ov-color-accent` to its brand colour gets branded primary buttons and active states, which is the expected behaviour of a rebrand hook.
   - No token is removed or renamed.
   - `accent` and `header-active` are defined in one place, but they currently drive some markings beyond buttons: the active column header, focus outlines and toggled states. In the neutral theme those become grey, which is the chosen look.
2. **Filter menu title:**
   - The title is the header cell's text when the resolved range has `headerRows ≥ 1` and that cell's text is at hand. Otherwise it is "Column C".
   - Until the range resolves, the title is "Column C"; it then changes in place, without moving focus.
   - Stream mode uses the header text only when the stream already holds it, so no new plumbing is needed.
   - The dialog's accessible name stays "Column filter".
3. **Name box:**
   - It shows the active cell (not the range), as Excel's name box does, in the address space chosen in the ⋯ menu. It is empty when nothing is selected.
   - It stays a `<form>`, and Enter jumps to the address.
   - The invalid-address message ("Enter a valid cell address through XFD1048576.") appears as a small inline alert under the box. It is also sent through `onNotice`, as today.
   - The control's accessible name changes from "Go To cell" to "Name box", a deliberate wording change.
   - The active cell is passed down from `InteractiveSheetDoc` to the navigator; this is internal, not a public prop.
4. **Status lines in the filter menu:**
   - A line is dropped only if it describes the viewer's internal state and nothing about the result. "Resolved source range." is the known case.
   - Lines that state an outcome or a limit stay, as a muted 12 px footnote above the footer. Examples:
     - "OK will replace the previous filter range"
     - "Showing first 10,000"
     - "File's saved hidden rows remain hidden"
     - "View-only sort applied; formulas unchanged"
   - Errors appear as an inline alert.
5. **Slideshow:**
   - There is no on-slide control bar today, and none is added.
   - Only the presenter window's existing buttons (Previous, Next, Pause, Reset) and its layout are restyled with the kit, as far as its stylesheet reaches.
   - The draft's "dark-glass control bar" was wrong and is withdrawn.
6. **Eager budget:**
   - The kit is imported only from lazy modules: the paged chrome, the interactive sheet and the remote views.
   - Each stage runs `bun run build && bun scripts/eager-budget.ts`.
   - If an eager module ever needs a kit piece, that stage stops and asks the owner.

## Left to the builder

- The exact component APIs of the internal kit, and whether menus share one roving-focus hook.
- Lucide icon choices per action.
- Motion: keep the existing reduced-motion-aware transitions, retimed to shadcn's short ease-out.
- How the tabs strip shows hidden sheets. It must not show sheets the viewer hides today.
- Whether the "Inspect" affordance is a hover button or a tooltip, as long as keyboard users can reach the full text.
