# Document tools and LLM assistant Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Let a developer's LLM agent read the open document and drive the viewer visibly, through vendor-neutral tools and an optional assistant UI with an animated pencil.

**Architecture:** The main library gains `OfficeViewerHandle.controller()`, which lazy-loads a `ViewerController` per viewer path (legacy, interactive sheet, streamed). A new workspace package `@officeview/assistant` turns the controller into JSON-Schema tools and provides `<OfficeAssistant>` (floating pencil + chat) and the in-show callout. The pencil is SVG + CSS keyframes designed by Codex.

**Tech Stack:** TypeScript, React 18+, Vite library build, Vitest + jsdom + Testing Library, Bun workspaces (`packages/*`).

**Spec:** `docs/superpowers/specs/2026-12-13-llm-assistant-design.md`

## Global Constraints

- officeview never calls an AI service and never holds API keys.
- Every tool reads or navigates; nothing edits a document.
- Tool definitions are plain JSON Schema (`{ name, description, input_schema }`), no vendor SDK dependency in any package.
- Tool inputs and results are 1-based for pages, slides, matches; the controller is 0-based.
- `run` never throws for tool errors; errors are results `{ error: code, message }`.
- Reads never move the view; explicit agent moves do; nothing moves the view back on its own.
- Effective `allowCopy === false` (prop or `X-OfficeView-Protection: no-copy`): no text from `text`/`cells`, `search` without snippets, outline without titles/headings.
- Streamed docs: text reads only through the server `copy` op and its policy; no new wire field.
- Main library eager bundle stays within `scripts/eager-budget.ts` (`EAGER_BUDGET = 38720` gz bytes); all controller logic loads lazily.
- No comments on members/props in `src/components/present.ts` (the library build keeps them verbatim).
- Pencil: original character, no Microsoft names or art; recognisable as still frames; `prefers-reduced-motion` shows stills and short cross-fades only; no sound.
- In a show: summon with `A` or the corner menu's "Assistant" item; one callout; show keys inert while the callout input has focus.

## Review Focus

1. The person scrolls or uses the find bar while the agent works: the controller reports the person's position, `showMatch` after the person changed the query returns `search-changed` (Task 3).
2. `showToolbar={false}`: navigation and match reveal still work (Task 2, Task 3).
3. A document swapped or unmounted while a controller call is pending: the call resolves `{ error: 'document-changed' }`, it never writes into the new document (Task 3).
4. A copy-protected document: no text leaks through `text`, `search` snippets or outline titles (Task 3, Stage 3 tools).
5. Out-of-range input (page 0, page > count, empty query): a clear error result, no throw, no scroll (Task 3).

---

## Stages

Each stage is its own PR. Stage 1 is detailed below; Stages 2–5 get detailed task lists (same format) when they start, written from this outline and the spec.

| Stage | Delivers | Spec parts |
|---|---|---|
| 1 | `controller()` on the handle; legacy viewer controller (docx/odt/rtf, pptx): outline, text, search, showMatch, clearSearch, goTo, where, on | A, C (local) |
| 2a | Controller for default xlsx pages and interactive/worker-backed sheets: `cells`, `{ sheet }` targets, workbook find, `not-ready` | A, C (local sheets) |
| 2b | Controller for streamed docs: units (server search, policy-gated copy, page/slide navigation) and tiles-mode sheets | A, C (streamed) |
| 3 | `packages/assistant` (`@officeview/assistant`): `createDocumentTools`, definitions, `run`, caps, errors, protection; build/publish setup copied from `packages/omml` | B, C |
| 4 | `<OfficeAssistant>`: floating pencil + chat popover, docked option, history with tool steps, Stop, start-slideshow button; placeholder pencil stills; runtime-verify evidence | D, E |
| 5 | Codex pencil (design note + SVG/CSS states, owner approval) and the in-show summon: corner menu, `A` key, callout inside the show host | E2, F |

Codex pencil design (Stage 5's art) starts in parallel with Stage 1: it needs only the spec's Part F state table.

---

## Stage 1: viewer controller, legacy path

**Files:**
- Modify: `src/components/present.ts` (handle type)
- Create: `src/components/controller/types.ts` (public controller types)
- Create: `src/components/controller/bridge.ts` (the small eager bridge type)
- Create: `src/components/controller/legacy.ts` (lazy implementation)
- Modify: `src/components/OfficeDoc.tsx` (LegacyOfficeDoc: bridge + handle; outer OfficeDoc: `controller()` rejecting for sheet/remote until Stage 2)
- Modify: `src/components/paged/PagedChrome.tsx` (tracking and match reveal hoisted out of `VisibleChrome`)
- Create: `src/components/paged/useMatchReveal.ts`
- Modify: `src/index.ts` (export controller types)
- Test: `tests/viewer-controller.test.tsx`, `tests/paged-tracking-headless.test.tsx`

### Task 1: Controller types and handle method

**Interfaces:**
- Produces (in `src/components/controller/types.ts`, re-exported from `src/index.ts`):

```ts
export type ViewerKind = 'document' | 'slides' | 'sheets'
export type ViewerTarget = { page: number } | { slide: number } | { sheet: string }   // 0-based page/slide
export interface ViewerOutline {
  kind: ViewerKind
  count: number                                   // pages, slides, or sheets
  titles?: Array<{ slide: number; text: string }> // slides; omitted when copy is off
  headings?: Array<{ level: number; text: string }> // document; omitted when copy is off
  sheets?: string[]
  copyAllowed: boolean
}
export interface ViewerMatch { index: number; page: number; snippet?: string }      // 0-based; snippet omitted when copy is off
export interface ViewerSearchResult { query: string; total: number; matches: ViewerMatch[] }
export interface ViewerPosition { kind: ViewerKind; page: number; count: number; presenting: boolean }
export type ViewerError = { error: 'no-such-page' | 'no-such-match' | 'search-changed' | 'text-unavailable' | 'not-supported' | 'document-changed' | 'empty-query'; message: string }
export type ViewerEvent =
  | { type: 'navigate'; page: number; source: 'user' | 'controller' }
  | { type: 'search'; query: string; total: number; source: 'user' | 'controller' }
export interface ViewerController {
  outline(): Promise<ViewerOutline>
  text(target: ViewerTarget, opts?: { reveal?: boolean }): Promise<{ text: string } | ViewerError>
  search(query: string, opts?: { caseSensitive?: boolean; limit?: number }): Promise<ViewerSearchResult | ViewerError>
  showMatch(index: number): Promise<{ page: number } | ViewerError>
  clearSearch(): void
  goTo(target: ViewerTarget): Promise<ViewerPosition | ViewerError>
  where(): ViewerPosition
  on(listener: (e: ViewerEvent) => void): () => void
}
```

- Produces (in `present.ts`): `OfficeViewerHandle.controller(): Promise<ViewerController>`.

- [ ] **Step 1: Write the failing test** in `tests/viewer-controller.test.tsx`: `test('the handle exposes controller() resolving to a controller for a docx')` mounts `<OfficeDoc ref={ref} document={docx} />` (use `buildDocx` from `src/testdata/ooxml-builders`, as `tests/officeview-search.test.tsx` does) and asserts `typeof (await ref.current!.controller()).outline === 'function'`. Second test: `test('controller() on an interactive sheet rejects not-supported until stage 2')` expects a rejected plain `Error` whose `message` starts with `not-supported`.
- [ ] **Step 2: Run** `bunx vitest run tests/viewer-controller.test.tsx` → FAIL (`controller is not a function`).
- [ ] **Step 3: Implement** the types, the handle member (no comment on it), and a `controller()` in `LegacyOfficeDoc`'s `useImperativeHandle` that does `import('./controller/legacy').then(m => m.createLegacyController(bridgeRef))`. The outer `OfficeDoc` handle (OfficeDoc.tsx:978) rejects with `new Error('not-supported: controller for sheets and streamed documents arrives in stage 2')`.
- [ ] **Step 4: Run** the test → PASS. Run `bun run build && bun scripts/eager-budget.ts` → prints within budget; record the new figure in the commit message.
- [ ] **Step 5: Commit** `feat(viewer): controller() on the viewer handle`.

### Task 2: Page tracking and match reveal work without the toolbar

Today `usePageTracking` and the active-match reveal effect live in `VisibleChrome` (PagedChrome.tsx:156-180) and unmount with `showToolbar={false}`.

**Interfaces:**
- Produces: `PagedChrome` accepts `tracking: { current: number; goTo(i: number): void; reveal(y: number): void }` from its parent; `useMatchReveal(containerRef, layout, transform, match, reveal)` in `src/components/paged/useMatchReveal.ts` holds the reveal logic moved verbatim from the effect. `LegacyOfficeDoc` calls `usePageTracking` and `useMatchReveal` itself and passes `tracking` down.

- [ ] **Step 1: Write the failing test** `tests/paged-tracking-headless.test.tsx`: `test('page tracking survives hiding the toolbar')`: a 3-page docx (≈1200 words, as in the page-spanning test of `tests/officeview-search.test.tsx`); hide the toolbar, set the scroll container's `scrollTop` to page 3's offset (`pageOffsets` from `src/components/scrollPan.ts`), show the toolbar again, expect the page counter in `PagedStatus` to read 3. (Match reveal with the toolbar hidden is pinned in Task 3 through the controller.)
- [ ] **Step 2: Run** → FAIL (counter shows 1: tracking restarted).
- [ ] **Step 3: Implement** the hoist. `VisibleChrome` takes `tracking` from props instead of calling the hook. Keep the existing comment's point that the headless print service never mounts these: `LegacyOfficeDoc` is the visible viewer, the print service does not render it.
- [ ] **Step 4: Run** the new test and `bunx vitest run tests/officeview-search.test.tsx tests/paged-*.test.tsx` → PASS.
- [ ] **Step 5: Commit** `refactor(viewer): page tracking and match reveal live with the viewer, not the toolbar`.

### Task 3: Legacy controller

**Interfaces:**
- Consumes: Task 1 types; Task 2 `tracking`.
- Produces: `src/components/controller/bridge.ts`:

```ts
export interface LegacyBridge {
  epoch: number                                   // bumps when the document (owner) changes
  kind: ViewerKind
  document: LocalDocSource
  copyAllowed(): boolean                          // effective allowCopy
  pageCount(): number
  current(): number
  goTo(page: number): void
  ensureIndex(): Promise<TextIndex>
  query(): string
  setQuery(q: string): void
  matches(): SearchMatch[]
  setActive(i: number): void
  presenting(): boolean
  subscribe(fn: () => void): () => void           // called after each render that changed current/query/matches
}
```

`LegacyOfficeDoc` keeps a `bridgeRef` updated every render (plain object of closures; no new state). `src/components/controller/legacy.ts` exports `createLegacyController(bridge: RefObject<LegacyBridge>): ViewerController`.

Behaviour the tests pin (each a `test(...)` in `tests/viewer-controller.test.tsx`):

- [ ] **Step 1: Write failing tests:**
  - `outline of a docx`: two paragraphs with `outlineLevel` 0 and 1 → `{ kind: 'document', count: 1, headings: [{level:1,text:...},{level:2,text:...}], copyAllowed: true }` (level = outlineLevel + 1; headings come from `paragraph.outlineLevel` on the model, and from the paragraph style's outline level as resolved in `src/docx/styles.ts`).
  - `outline of a pptx`: `buildPptxDeck` with titled slides → `titles` with 0-based `slide` and each title placeholder's text (`placeholder.type` `title` or `ctrTitle`).
  - `outline with allowCopy=false omits titles and headings` and `copyAllowed: false`.
  - `text of page 2` equals `textForRange` over that page's index lines; `reveal: false` leaves `scrollTop` unchanged; `reveal: true` calls tracking `goTo(1)`.
  - `text with allowCopy=false` → `{ error: 'text-unavailable' }`.
  - `search sets the visible find state`: after `await c.search('beta')`, the find bar input (`showSearch` on) has value `beta`, the result has `total` equal to `findMatches(index,'beta').length`, matches carry `snippet` ≤ 80 chars containing the match, `limit` default 20 caps `matches` but not `total`.
  - `search with allowCopy=false` has no `snippet` fields.
  - `empty query` → `{ error: 'empty-query' }`, find state untouched.
  - `showMatch(n)` with `showToolbar={false}` sets the active match and the reveal scrolls it into view; `showMatch(total)` → `no-such-match`.
  - `showMatch after the person retyped the query` → `{ error: 'search-changed' }` and the person's active match is unchanged.
  - `goTo({page: 2})` scrolls to page 3 and resolves `where()`; `{page: -1}` and `{page: count}` → `no-such-page`, no scroll; `{sheet:'x'}` on a docx → `not-supported`.
  - `events`: `goTo` emits `navigate` with `source: 'controller'`; a manual scroll emits `source: 'user'`; a person's query emits `search` `source: 'user'`.
  - `document swapped mid-call`: start `c.text({page:0})` while `ensureIndex` is pending, rerender with a new document → resolves `document-changed`.
- [ ] **Step 2: Run** `bunx vitest run tests/viewer-controller.test.tsx` → FAIL.
- [ ] **Step 3: Implement** the bridge in `LegacyOfficeDoc` and `createLegacyController`. Search runs `findMatches(await ensureIndex(), query, {caseSensitive})` itself (same result the viewer's effect computes) and calls `setQuery`; it remembers the query it set, and `showMatch` compares it with `bridge.query()` for `search-changed`. Event `source`: a navigation is `controller` when it lands on the page the controller last asked for within 1 s, else `user`. Snippet: up to 40 chars either side of the match from the match's line text, whitespace collapsed.
- [ ] **Step 4: Run** the controller tests, then the full suite `bunx vitest run` and `bun run build && bun scripts/eager-budget.ts` → all pass, within budget.
- [ ] **Step 5: Commit** `feat(viewer): legacy viewer controller (outline, text, search, show match, go to)`.

### Task 4: Stage 1 evidence and PR

- [ ] **Step 1:** runtime-verify: a demo page (`src/demo/`) button set calling the controller on a docx and a pptx (go to page, search, show match), screenshots of highlight + scroll with the toolbar hidden; console clean.
- [ ] **Step 2:** evidence-pr: verifier pass, Codex review (w9:pJ), "Not verified" section (sheets and streamed docs are Stage 2).

---

## Stage 2a: sheets (default xlsx pages, interactive and worker-backed sheets)

Split from the outline's Stage 2 (ruling 2026-12-14): sheets and streamed documents share no viewer code; 2b (streamed) gets its own detailed tasks when it starts.

**Files:**
- Modify: `src/components/controller/types.ts` (cells, sheet position, error codes)
- Modify: `src/components/controller/legacy.ts` (default xlsx: `{ sheet }` targets, `cells`; `not-ready`)
- Modify: `src/components/controller/bridge.ts` (add `SheetBridge`, types only)
- Create: `src/components/controller/sheet.ts` (lazy controller for `InteractiveSheetDoc`)
- Modify: `src/components/xlsx/InteractiveSheetDoc.tsx` (`@internal controllerRef` prop publishing a `SheetBridge`)
- Modify: `src/components/OfficeDoc.tsx` (interactive path: pass the ref, lazy `controller()`; remote still `not-supported`, now a `ViewerError`)
- Modify: `src/demo/main.tsx` (`?controller` panel: sheet target + cells range)
- Test: `tests/viewer-controller.test.tsx` (legacy xlsx), Create: `tests/sheet-controller.test.tsx`

**Stage-wide rules (on top of Global Constraints):**
- Lesson from #181: every `await` in a controller re-validates what the code after it relies on (epoch, find query, copy permission, active sheet, match identity). Each task's report carries an await table: line, what can change during the wait, what is rechecked.
- `cells` is bounded in the controller (a read bound, not the Stage 3 text cap): at most `CELLS_MAX = 5000` non-empty cells per call; beyond that the result says `truncated: true`. Worker reads pass an `AbortSignal` and stop at the bound.
- Hidden rows and columns are skipped, as copy skips them: the agent reads what the person can see.
- Copy protection: effective `allowCopy === false` → `cells` and `text` return `text-unavailable`; `search` returns locations without snippets; `outline` keeps sheet names.
- Eager: only types and one prop pass-through in `OfficeDoc.tsx`; all logic in lazy `sheet.ts` / `legacy.ts`. Run `bun run build && bun scripts/eager-budget.ts` (≤ 38720) and `OV_MODULE_MAP=1 bun run build && bun scripts/check-eager.ts` in every task that touches `OfficeDoc.tsx`.

### Task 1: Types, `not-ready`, legacy xlsx sheets and cells

**Interfaces (Produces):**
- `ViewerTarget` sheet form: `{ sheet: string | number }` (name, or 0-based index).
- `ViewerPosition` gains `sheet?: string` (name of the current sheet when kind is `sheets`) and `cell?: string` (A1 of the active cell, interactive only).
- `ViewerMatch` gains `sheet?: string; cell?: string` (A1).
- `interface ViewerCells { sheet: string; range: string; cells: Array<{ ref: string; text: string }>; truncated: boolean }` — non-empty visible cells in row-major order, `ref` in A1, `text` as displayed.
- `ViewerController.cells(sheet: string | number, range: string, opts?: { reveal?: boolean }): Promise<ViewerCells | ViewerError>`.
- New error codes: `not-ready` (viewer still loading; retry), `not-a-spreadsheet`, `no-such-sheet`, `bad-range`.
- `legacy.ts`: `ready()` returns `not-ready` (not `not-supported`) when the viewer is not ready in time.

- [ ] **Step 1: failing tests** in `tests/viewer-controller.test.tsx` on a `buildXlsx` fixture with two sheets ("Data", "Notes"), values with number formats, one hidden row:
  - `outline()` → `{ kind: 'sheets', count: 2, sheets: ['Data', 'Notes'] }`.
  - `goTo({ sheet: 'Notes' })` and `goTo({ sheet: 1 })` → position `{ page: 1, sheet: 'Notes' }`; `goTo({ sheet: 'Nope' })` → `no-such-sheet`.
  - `cells('Data', 'A1:C3')` → displayed text (formatted, e.g. `"1,234.50"`), hidden row absent, empty cells absent; `cells('Data', 'B2')` single cell; `cells('Data', 'Z')` → `bad-range`; `cells(5, 'A1')` → `no-such-sheet`.
  - A range over `CELLS_MAX` non-empty cells → `truncated: true`, `cells.length === CELLS_MAX`.
  - On a docx: `cells(...)` → `not-a-spreadsheet`; `goTo({ sheet: 'x' })` → `not-a-spreadsheet`.
  - `allowCopy={false}`: `cells` → `text-unavailable`, `outline().sheets` still listed.
  - `cells(..., { reveal: true })` moves to that sheet page; without `reveal` the page does not change.
  - A controller call on a viewer that never lays out pages → `not-ready` (was `not-supported`).
- [ ] **Step 2:** run, see them fail.
- [ ] **Step 3: implement.** Range parsing with `parseA1Range` (`xlsx/view/coordinates.ts`); cell text with `cellDisplayText` (`xlsx/render.ts`), applying `sheet.regionStyles` over the cell style the same way the painter does (CF number formats are not applied on this path; record it for the PR's Not verified). Hidden rows/cols from the sheet model.
- [ ] **Step 4:** controller test files + `tsc --noEmit -p .` + eager budget pass.
- [ ] **Step 5:** commit.

### Task 2: Interactive sheet bridge and handle

**Interfaces:**
- Produces (`bridge.ts`, types only):
```ts
export interface SheetBridge {
  epoch: number
  sheets(): Array<{ id: string; name: string }>
  activeSheet(): string                      // sheet id
  activate(id: string): void                 // same path as a tab click
  activeCell(): { row: number; col: number } | undefined
  copyAllowed(): boolean
  /** Displayed text of non-empty visible cells in rect, row-major, stopping at `max`; in-memory and worker-backed alike. */
  readCells(id: string, rect: { top: number; left: number; bottom: number; right: number }, max: number, signal: AbortSignal): Promise<{ cells: Array<{ row: number; col: number; text: string }>; truncated: boolean }>
  /** Brings a cell into view on the active sheet (the Go To path, without selecting hidden targets). */
  reveal(id: string, row: number, col: number): void
  cellInView(id: string, row: number, col: number): boolean
  // find (Task 4 fills these)
  query(): string
  setQuery(q: string): void
  hits(): ReadonlyArray<{ sheetId: string; row: number; col: number; text: string }>
  totalKnown(): number | undefined
  complete(): boolean
  activeHit(): number
  setActiveHit(i: number): void
  subscribe(fn: () => void): () => void
}
```
- `InteractiveSheetDoc` gains `/** @internal */ controllerRef?: MutableRefObject<SheetBridge | null>`; publishes a fresh bridge in a layout effect after each commit (Stage 1 pattern: stable listener set from `useState`, epoch bumps on document/source change, cleared on unmount).
- `readCells` reuses the copy path's display-text formatting (`styleForCell` + `cellDisplayText`, CF effective style included) and the visibility the copy path uses; worker-backed reads go through `source.store(id)` with the signal.
- `OfficeDoc.tsx`: the sheet handle's `controller()` lazy-imports `controller/sheet.ts` with the ref when the path is interactive; the handle's deps follow `sheet`/`remote`; for remote it rejects with a `ViewerError`-shaped `not-supported` (Stage 2b).

- [ ] **Step 1: failing tests** `tests/sheet-controller.test.tsx` (in-memory workbook with `interactiveSheets`, and a worker-backed paged workbook the way existing interactive tests build one): handle `controller()` resolves; `outline()` lists sheets; `where()` → `{ kind: 'sheets', page: 0, sheet: 'Data' }`; remote handle rejects `not-supported`; StrictMode remount keeps the bridge.
- [ ] **Step 2–4:** fail, implement (bridge + minimal `sheet.ts` with `outline`/`where`/`on` stub), pass; eager budget and `check-eager`.
- [ ] **Step 5:** commit.

### Task 3: Sheet controller: goTo, cells, text, events

- `goTo({ sheet })` activates the sheet (`navigate` event `source: 'controller'`); `goTo({ page })` treats page as sheet index; unknown → `no-such-sheet`.
- `cells(sheet, range, { reveal })` via `readCells` (bound `CELLS_MAX`, abort on epoch change); `reveal` activates the sheet and reveals the range's top-left cell, verified with `cellInView`, else `not-moved`.
- `text(target)` on an interactive sheet → `not-supported` with a message pointing to `cells`.
- `navigate` events on tab changes by the person (`source: 'user'`) and the controller.
- Copy protection as in the stage rules.

- [ ] **Step 1: failing tests** (both in-memory and worker-backed): formatted display text incl. a CF number format; hidden row skipped; `truncated` at the bound; `reveal` switches sheet and the cell is in view; person clicks a tab → `navigate` with `source: 'user'`; document swapped during a worker read → `document-changed`, nothing written; `allowCopy={false}` → `text-unavailable`.
- [ ] **Step 2–4:** fail, implement, pass. Await table in the report.
- [ ] **Step 5:** commit.

### Task 4: Sheet search, showMatch, clearSearch

- `search(query)` sets the viewer's find query (highlights as if typed), waits for the first find page, returns up to `limit` (default as legacy) matches `{ index, page: sheetIndex, sheet, cell, snippet? }` and `total` (`totalKnown`, or the loaded count with the page incomplete).
- `caseSensitive: true` → `not-supported` (the sheet find is case-insensitive today).
- `showMatch(n)` within the loaded find page: sets the active hit (the viewer reveals it), verifies the hit's sheet is active and its cell is in view, else `not-moved`; `n` beyond the loaded page → `no-such-match` saying how many are loaded.
- Person-wins: query captured before every wait; a person-typed query during the wait → `search-changed`, the person's query kept; match identity is `(sheetId,row,col,start)`, never the array index.
- `clearSearch()` clears the query.

- [ ] **Step 1: failing tests**: highlights + result shape; snippet withheld with `allowCopy={false}`; showMatch across sheets reveals; person types during search wait → `search-changed`; person types during showMatch wait → `search-changed`; `search` events labelled correctly.
- [ ] **Step 2–4:** fail, implement, pass. Await table in the report.
- [ ] **Step 5:** commit.

### Task 5: Demo panel and Stage 2a evidence

- [ ] **Step 1:** `?controller` panel gains a sheet input (name or index) for Go to, and a "Cells" button with a range input; works with the xlsx sample and `interactiveSheets`.
- [ ] **Step 2:** runtime-verify: default xlsx (outline, goTo sheet, cells), interactive xlsx (search across sheets + showMatch, cells with reveal, protected sample), console clean.
- [ ] **Step 3:** evidence-pr: verifier pass, Codex review (w9:pJ), Not verified (streamed = 2b; CF formats on the default-xlsx path; case-sensitive sheet find).
