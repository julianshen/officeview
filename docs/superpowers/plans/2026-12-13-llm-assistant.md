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
| 2b | Controller for streamed docs: units (server search, policy-gated copy, page/slide navigation) and tiles-mode sheets (detailed below) | A, C (streamed) |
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

---

## Stage 2b: streamed documents (units mode and tiles-mode sheets)

A streamed document (`RemoteOfficeDoc`, painted by the lazy `RemoteDocView`) gets a controller. Two viewer paths:
- **Units mode** (docx, pptx, and xlsx opened with `streamSheets: 'units'`): `RemoteUnitsView` + `useRemoteText` (`src/components/remote/`). Pages/slides are units (`manifest.units.list`); search is the server's (`doc.search`, positions only); text is the server `copy` op (`doc.copy(range)`). There is no page tracking and no toolbar today.
- **Tiles mode** (`doc.sheets` set): `RemoteSheetView` mounts `InteractiveSheetDoc` over a `StreamWorkbook`, so the Stage 2a sheet controller and `SheetBridge` apply, except cell reads (the stream store has no cells; text comes only from the server `copy`, as TSV).

**Files:**
- Create: `src/components/controller/remoteBridge.ts` (`RemoteBridge` type; **no imports at all**, like `sheetBridge.ts`)
- Create: `src/components/controller/remoteText.ts` (pure helpers: page range, TSV → cells, stream error mapping; imports only types from `remoteBridge.ts`/`types.ts`)
- Create: `src/components/controller/remote.ts` (lazy units controller; delegates tiles sessions to `createSheetController`)
- Modify: `src/components/controller/types.ts` (error codes)
- Modify: `src/components/remote/RemoteDocView.tsx`, `src/components/remote/RemoteText.tsx` (publish a `RemoteBridge`; `scrollToUnit`/`currentUnit` lifted out of `useRemotePresent`; presenting flag)
- Modify: `src/components/remote/RemoteSheetView.tsx` (pass `controllerRef` to `InteractiveSheetDoc`)
- Modify: `src/components/xlsx/InteractiveSheetDoc.tsx` (stream branch of `controllerRead` through `source.copy`)
- Modify: `src/components/controller/sheet.ts` (no snippet from an empty hit text)
- Modify: `src/components/OfficeDoc.tsx` (remote `controller()`; ref pass-through; host flag for remote)
- Modify: `src/demo/main.tsx` (`?controller` panel on a streamed sample, if the demo can open one; else the stream harness page)
- Test: Create `tests/stream/remote-controller.test.tsx`, extend `tests/sheet-controller.test.tsx` or Create `tests/stream/remote-sheet-controller.test.tsx`, extend `tests/office-file-stream.test.tsx`; Create `server/test/client-controller.test.ts` (real server)

**Stage-wide rules (on top of Global Constraints and the Stage 2a rules):**
- **Purity:** nothing under `src/stream/remote` or `src/components/remote` may statically reach `src/core/search.ts` or `src/core/selection.ts`, type imports included (`server/test/client-text.test.ts` "remote path purity"). The remote views import only `controller/remoteBridge.ts`, `controller/sheetBridge.ts`, `controller/sheetHub.ts` (import-free) and `controller/types.ts`. `remote.ts` is reached only by dynamic `import()` from `OfficeDoc.tsx`. Run **both** `npx vitest run` and `cd server && bun test` before every push.
- **Await audit up front** (lesson from #183's seven Codex rounds): before the first commit of each task, write the await table (line, what can change, what is rechecked) into the report, and test each row. What can change during a streamed wait: the `doc` identity (swap), `doc.ended` (revoked/expired/closed), a resume (`onManifestChange`: `can.copy` may flip; in-flight copies reject `session-rotated`), the person's find query/case (by revision, not text), the active hit, the scroll position.
- **One search owner:** the server silently supersedes a sid's running units-mode search (the older one resolves as a normal `truncated` result). The controller never calls `doc.search` itself; it sets the view's find state through the bridge, and the view's existing effect issues the one search.
- **Every agent read is a person's copy:** `text`/`cells` call the same `copy` op (audited, counted against `caps.copy` and the 60 text ops/minute rate). One copy op per `text` or `cells` call, never more; no extra copy to build snippets or titles.
- `copyAllowed` is read live from `doc.manifest.can.copy` (tiles: `can.copy && sheetView === 1`), never cached across an await.
- Page indices are **unit indices** (what the view lays out, hidden slides included), everywhere in the controller: outline count, `goTo`, `where`, matches. The slideshow's own slide numbering (shown slides only) is not the controller's concern.
- Eager: `OfficeDoc.tsx` gains at most the remote `controller()` branch and one ref pass-through; budget ≤ 38720 (`OV_MODULE_MAP=1 bun run build && bun scripts/eager-budget.ts && bun scripts/check-eager.ts`) in every task touching it. Headroom at start: ~161 B.

**Spike (2026-12-15, real server, before the plan was approved):** `doc.copy` with the page's corner points returns exactly that page's text: a paragraph crossing a page break is split at the break (no duplication); a slide's text boxes come back top-to-bottom by position, not XML order; table cells in reading order. Task 1's server test pins these three.

**Rulings for this stage** (record in the ledger; the PR's Rulings section):
- New error codes `too-large` (`copy-too-large`), `quota-exhausted` (`copy-quota-exhausted`), `rate-limited` (`rate-limited`), `bad-query` (query over the 256-unit limit), `sorted-view` (tiles `cells` while a sort is active). `not-supported` stays reserved for permanent refusals (Stage 3 maps it that way). `copy-timeout` and `session-rotated` → `not-ready` (retry). A terminal session end (`doc.ended` settled, or any `StreamSessionError` whose code is a close code) → `document-changed`. `text-unavailable` passes through. Anything else → `not-ready` with the server's code in the message.
- Streamed outlines carry no titles or headings (the wire has none; reading them would spend copy quota).
- Units-mode xlsx (`streamSheets: 'units'`): kind `sheets`, pages are the server's per-sheet units, no sheet names; `cells` and `{ sheet }` targets → `not-supported` ("this stream serves sheets as pages; use text").
- Tiles mode without `sheetView === 1`: `cells`, `search` → `not-supported` ("this stream does not serve sheet text"); outline/goTo/where work.
- Tiles `cells` under an active 4c sort → `sorted-view` ("clear the sort first"): a source A1 rect is not contiguous in a sorted view. Filters (hidden rows) are fine.
- Tiles `caseSensitive: true` → `not-supported`, as in 2a (the viewer's find is case-insensitive). Units mode supports it (the server does), via a case flag in the view's find state that a person's typing resets (Stage 1 pattern).

### Task 1: Units bridge, outline/where/goTo/text, events, handle

**Interfaces (Produces):**
```ts
// controller/remoteBridge.ts — no imports
export interface RemoteHit { unit: number; rects: ReadonlyArray<{ x: number; y: number; w: number; h: number }> }
export interface RemoteBridge {
  epoch: number
  kind(): 'docx' | 'pptx' | 'xlsx'
  units(): ReadonlyArray<{ w: number; h: number; hidden?: true }>
  ended(): boolean
  copyAllowed(): boolean
  /** The server copy op (doc.copy); rejects with the session's error object. */
  copy(range: { anchor: { unit: number; x: number; y: number }; focus: { unit: number; x: number; y: number } }): Promise<string>
  currentUnit(): number
  scrollToUnit(unit: number): void
  unitInView(unit: number): boolean
  presenting(): boolean
  // find (Task 2)
  query(): string
  queryRev(): number
  caseSensitive(): boolean
  setQuery(q: string, caseSensitive: boolean): void   // opens the bar with q, as if typed; bumps queryRev
  /** True once the search for the current queryRev has its final answer (or failed); false from the moment the query or case changes. */
  searchSettled(): boolean
  hits(): ReadonlyArray<RemoteHit>                     // sorted by unit, as the bar's "n of m"
  searchDone(): { total: number; truncated: boolean } | undefined
  searchError(): string | undefined
  activeHit(): number
  setActiveHit(i: number): void                        // the bar's next/prev path (reveals)
  hitInView(i: number): boolean
  subscribe(fn: () => void): () => void
}
```
- `remoteText.ts`: `pageRange(units, n): RemoteRange` (`{anchor:{unit:n,x:0,y:0}, focus:{unit:n,x:w,y:h}}`); `viewerErrorOf(e: unknown): ViewerError` (the ruling's mapping).
- Discriminant: `RemoteBridge.type: 'units'`; `SheetBridge` gains `type: 'sheet'` (in `sheetBridge.ts`, still import-free).
- `remote.ts`: `createRemoteController(ref: RefObject<RemoteBridge | SheetBridge | null>, host: SheetHost): ViewerController` — **one** controller object for a remote viewer that dispatches **per call** on the published bridge's `type` (a units→tiles or tiles→units swap under a held controller answers `document-changed` for calls spanning it, then works on the new bridge; it emits one `document` event). The tiles half reuses `sheet.ts`'s functions (export what it needs from `sheet.ts`; do not copy them). Waiting for the first bridge uses the Stage 2a host-generation rules.
- Epoch: `RemoteUnitsView` is **not** remounted per `doc`, so its epoch comes from `doc` identity (a layout effect keyed on `doc` bumps `hubOf(ref).epoch`), and also bumps when `doc.ended` settles.
- `RemoteUnitsView` publishes the bridge in a layout effect after each commit through `hubOf(controllerRef)` (epoch per `doc`, bumped when `doc.ended` settles too; cleared on unmount); `RemoteDocViewProps` gains `/** @internal */ controllerRef?`. `currentUnit`/`scrollToUnit` are the existing `currentSlide`/`scrollToSlide` logic lifted to the view (own scroller only, never `scrollIntoView`). `presenting` follows the show's `onStart`/`onEnd` (and resets on `doc.ended`).
- `OfficeDoc.tsx`: remote `controller()` lazy-imports `controller/remote.ts` with the shared ref and host; `host.up` is true while a remote or sheet viewer is mounted. The cached controller promise (`ctrlRef`) is per path family: when the path changes between local-sheet and remote, the cache is dropped, the held controller emits `document` and answers `document-changed` from then on, and `controller()` hands out a new one.

- [ ] **Step 0: eager first.** Make the `OfficeDoc.tsx` edit (stubbed `remote.ts`) and measure: `OV_MODULE_MAP=1 bun run build && bun scripts/eager-budget.ts` ≤ 38720, `check-eager` ok. If it does not fit, stop and report the number before writing anything else.
- [ ] **Step 1: failing tests** `tests/stream/remote-controller.test.tsx` (reuse `fakeDoc` from `tests/stream/remote-text.test.tsx` / `remote-present-start.test.tsx`; mount through `<OfficeDoc document={fakeDoc} ref>`):
  - `controller()` resolves on a docx stream; `outline()` → `{ kind: 'document', count: 3, copyAllowed: true }` with no `titles`/`headings`; pptx with one hidden unit → `kind: 'slides'`, `count` = all units.
  - `where()` → `{ kind, page: 0, count, presenting: false }`; after the scroller scrolls to unit 2 → `page: 2` and a `navigate` event `source: 'user'`.
  - `goTo({ page: 2 })` → scroller's own `scrollTop` moves, `navigate` `source: 'controller'`, no `user` event for it; `goTo({ page: 9 })` → `no-such-page`; `goTo({ sheet: 'x' })` on docx → `not-a-spreadsheet`; a scroller that cannot scroll → `not-moved`.
  - `text({ page: 1 })` → `doc.copy` called once with `pageRange` of unit 1, returns `{ text }`; the view did not scroll; `{ reveal: true }` scrolls to unit 1.
  - `can.copy: false` → `text` → `text-unavailable` without calling `doc.copy`; `outline().copyAllowed === false`.
  - `can.copy` flips to false by a resume while `doc.copy` is pending → `text-unavailable`, text not returned.
  - Error mapping: `doc.copy` rejects `copy-too-large` / `copy-quota-exhausted` / `rate-limited` / `session-rotated` → `too-large` / `quota-exhausted` / `rate-limited` / `not-ready`.
  - Swap `document` to another fake during a pending `copy` → `document-changed` and one `document` event; `doc.ended` resolving during a call → `document-changed`.
  - A show started through the handle (fake platform) → `slideshow` `started`, `where().presenting === true`; its end → `ended`.
  - `cells(...)` on docx → `not-a-spreadsheet`; on a units-mode xlsx → `not-supported`.
  - `<OfficeFile>` over a stream (`tests/office-file-stream.test.tsx` rig): `controller()` resolves to a working units controller.
  - Held controller across path families: local interactive sheet → stream → local sheet, and units stream → tiles stream: the held controller emits `document`, answers `document-changed`; a fresh `controller()` works on the new path.
- [ ] **Step 2: failing real-server test** `server/test/client-controller.test.ts` (harness from `client-text.test.ts`: `start`, `open`, `paragraphsDoc`, `capped`): `doc.copy(pageRange(units, n))` returns exactly page n's text for a multi-page docx; a paragraph crossing the break is split at it; a pptx slide's boxes in top-to-bottom order; a docx table's cells in reading order (the spike's findings); `capped(maxParagraphs)` → `viewerErrorOf` gives `too-large`; policy `copy: false` → `text-unavailable`.
- [ ] **Step 3:** run, see them fail.
- [ ] **Step 4: implement.** Await table in the report.
- [ ] **Step 5:** both suites, `tsc --noEmit -p .`, eager budget + `check-eager`, purity test passes.
- [ ] **Step 6:** commit.

### Task 2: Units search, showMatch, clearSearch

- View change (`useRemoteText`): hits/done/failure are cleared **synchronously** when the query or case changes (today they clear inside the 200 ms debounce timer, so a reader sees the previous query's hits); the effect depends on case too; a settled revision is recorded when `done` or a failure lands for the revision that issued it.
- Same text and case as the current settled search → no new server search (the current answer is returned; saves a text op). A case-only change → a new search.
- `search(query, { caseSensitive, limit })`: `setQuery` (opens the bar; highlights as if typed), wait until `searchSettled()` for this query revision, return matches `{ index, page: unit }` (no `snippet`; positions only) in the bar's order, `total` from `searchDone().total`. Empty query → `empty-query`; over 256 UTF-16 units (the bar's `MAX_QUERY_UNITS`) → `bad-query`. `!can.search` → `text-unavailable`.
- `showMatch(n)`: hit identity is `(unit, first rect)` captured at `search` time, never the array index alone; `setActiveHit(n)` (the bar's next/prev path); verify `hitInView(n)` else `not-moved`; `n` out of range → `no-such-match`.
- Person-wins by revision: a query or case typed by the person during any wait → `search-changed`, their query kept; only the controller's latest `search`/`clearSearch` writes the query (per-controller sequence, as 2a).
- `clearSearch()`: closes the bar and clears the query (labelled `controller`).
- `search` events: `user` for the person's typed queries, `controller` for the controller's.
- The bar's reveal today uses `scrollIntoView`, which may scroll host ancestors. `setActiveHit` from the controller reveals through the view's own scroller instead (scroll so the hit's unit rect is centred); the person's next/prev keeps its current behaviour.

- [ ] **Step 1: failing tests** (same file): search B straight after a settled search A returns B's hits, never A's; a same-text repeat sends no second `doc.search` and returns the same result; a case flip sends a new one; result shape and order match the bar's "n of m"; `caseSensitive: true` passes `caseSensitive` to `doc.search` and the person's typing resets it; `doc.search` called exactly once per controller search (no parallel request: the one-owner rule); the person types during the search wait → `search-changed`; the person retypes the **same** text during the wait → `search-changed` (revision, not text); the person types during the `showMatch` wait → `search-changed`; `showMatch(1)` scrolls hit 1 into the scroller's view and the status shows "2 of N"; a `clearSearch` after an older pending `search` → that search answers `search-changed`; `can.search` false → `text-unavailable`; `doc.search` rejecting `rate-limited` → `rate-limited`.
- [ ] **Step 2–4:** fail, implement, pass. Await table in the report.
- [ ] **Step 5:** commit.

### Task 3: Tiles-mode sheets

- `RemoteSheetView` passes `controllerRef` (the same ref `OfficeDoc` hands `RemoteDocView`) to `InteractiveSheetDoc`; `createRemoteController` delegates to `createSheetController` when the published bridge is a `SheetBridge`.
- `controllerRead` stream branch (when the source is a `StreamWorkbook`): clip the rect to the layout's `used` extent and to at most `CELLS_MAX` visible cells (rows × visible columns, whole rows; `truncated: true` when clipped); one `source.copy(sheetId, selection)` with a single range; parse the TSV with `parseSheetTsv` in `remoteText.ts`; map fields back to source cells using the same visibility the local branch uses (hidden rows, zero-width columns are absent from the TSV); empty fields are dropped; no `unavailable`. The bound is an **area** bound here (requested visible cells), not a non-empty-cell bound: say so in the type comment and the CHANGELOG.
- Capture the sheet's `viewGen` and visibility (row/column masks) before the `copy`; after it, if either changed, or the TSV's row × column shape differs from the expected visible shape (merged cells included), answer `not-ready` — never return shifted refs.
- `controllerStylesReady` for a `StreamWorkbook` source: check what it returns (the server formats the text, so no local styles are needed) and make the stream branch not wait on local table/pivot styles; test it. An active sort → `sorted-view` (ruling).
- `parseSheetTsv(tsv: string): string[][]`: rows split on `\n`, fields on `\t`, a field starting with `"` is quoted with `""` escapes and may contain tabs and newlines (the format `src/xlsx/view/copy.ts` `serializeSelection` writes).
- `sheet.ts`: a hit with empty `text` gets no `snippet` (stream hits are positions only).
- `copyAllowed` on the stream: `can.copy && sheetView === 1`, re-read live (the view already re-renders on manifest change).

- [ ] **Step 1: failing tests** (`remote-sheet-view.test.tsx` rig with `sheetView = 1` and `sheets.view = { find, copy, ... }` mocks): `controller()` on a tiles stream resolves; `outline()` lists sheet names; `goTo({ sheet: 1 })` switches tab; `cells('Sheet2', 'A1:C3')` calls `view.copy` once with one range and returns refs/texts mapped from the TSV, a hidden row and a zero-width column skipped, a quoted field with a tab and a newline kept whole; a TSV of the wrong shape → `not-ready`; `viewGen` changing during the copy → `not-ready`; a range larger than `CELLS_MAX` → `truncated: true` and the request clipped; `can.copy: false` → `text-unavailable` without sending; `sheetView` absent → `cells`/`search` `not-supported`; `search('x')` → matches with `sheet`/`cell`, no `snippet`; `showMatch` reveals across sheets; sorted view → `sorted-view`; swap during `copy` → `document-changed`.
- [ ] **Step 2: failing real-server test** (`server/test/client-controller.test.ts`): a tiles session on a fixture workbook with a hidden row, a hidden column, a merged range and a cell containing a tab and a newline: `parseSheetTsv` + the mapping returns the same refs/texts the person's copy would.
- [ ] **Step 3–4:** fail, implement, pass. Await table in the report.
- [ ] **Step 5:** both suites, purity, eager budget; commit.

### Task 4: Demo and Stage 2b evidence

- [ ] **Step 1:** the `?controller` panel works on a streamed document (demo stream mode if the demo has one; otherwise the stream harness page served with the dev server). Buttons as in 2a plus the error text.
- [ ] **Step 2:** runtime-verify against a local server: streamed docx (outline, goTo, text with policy `copy: true`, text-unavailable with the default policy, search + showMatch), streamed pptx with a hidden slide (goTo, where while presenting started by a real click), tiles xlsx (outline, goTo sheet, cells, search + showMatch). Console clean.
- [ ] **Step 3:** evidence-pr: verifier pass, Codex review (w9:pJ), Not verified (units-mode xlsx sheet names; sorted tiles `cells`; the server audit row not distinguishing agent reads, by design; page-boundary paragraphs per the Task 1 server test).

---

## Stage 3: tools (`@officeview/assistant`)

Spec Parts B, C and the tool half of D. Stages 1–2b gave every viewer path a `ViewerController`. This stage turns it into tools a developer hands to their own model: `createDocumentTools(viewerRef)` with `definitions` and `run`. No UI (Stage 4), no AI call, no vendor SDK.

```ts
import { createDocumentTools } from '@officeview/assistant'
const tools = createDocumentTools(viewerRef)            // ref to <OfficeDoc> or <OfficeFile>
tools.definitions                                       // [{ name, description, input_schema }]
const result = await tools.run('get_text', { page: 2 }) // JSON-serialisable; never throws for tool errors
```

### Rules for this stage

- The package has no runtime dependency. It imports **types only** from `officeview` (peer dependency), and no React: `viewerRef` is `{ readonly current: OfficeViewerHandle | null }`.
- `run` acquires `viewerRef.current.controller()` on every call (hosts and viewers swap documents; a held controller goes stale). It never caches a controller across calls.
- `run` resolves, never rejects, for anything the model or the document can cause: unknown tool, bad input, every `ViewerError`, both `controller()` rejection shapes (`Error('not-ready: …')` from `OfficeFile`, `{ error, message }` objects), a `SlideShowError`. A programming error inside the package may still throw.
- 1-based at the tool boundary: `page`, `slide`, `match`, and a numeric `sheet`. Results are 1-based too. A sheet may also be named.
- Results are plain JSON: no `undefined` members, no class instances.
- Main-library change is limited to Task 1 (slideshow access through the controller). Eager budget 38720 B gz; headroom is ~117 B, so Task 1's code must live in lazy chunks. If it cannot, stop and report the byte cost before going on.
- Remote path purity (server test) still holds.

### Rulings made while planning

- **Slideshow control goes through the controller.** A show the person started from the toolbar must be drivable by the agent (Stage 5's in-show summon depends on it), and `present()` hands its `SlideShowSession` only to its caller. `ViewerController` gains `slideshow(): ViewerShow | null`, the running show of this viewer or null. `ViewerShow` is a small type of its own in `controller/types.ts` (no import of `present.ts`, which keeps the remote path pure), and it speaks the controller's page numbers: a streamed show counts only the shown slides while the controller's pages include hidden ones, so each lazy controller maps between the two. Cost if wrong: one more public member.
- **`slideshow start` without a UI answers `needs-user`**, and so does a hook that has not settled after `limits.slideshowStartMs` (120000); a late `'started'` is then ignored by that call. `createDocumentTools(ref, { requestSlideshow })` takes an optional hook `(opts: { from?: number }) => Promise<'started' | 'dismissed'>` (0-based `from`); Stage 4's assistant supplies it (the "Start slideshow" button). Without the hook the tool answers `needs-user` and the message tells the model to ask the person to press Present. The tools never call `present()` themselves: outside a click it rejects `gesture-required`.
- **Caps** (spec: builder's call), all overridable through `createDocumentTools(ref, { limits })`:
  - `get_text`: 8000 characters per call; input `offset` (characters, default 0) continues; result carries `truncated` and, when cut, `next_offset` and `total_chars`. A continuation reads the page again and cuts: nothing is cached, because cached text would outlive a revoked copy permission or a document change. On a streamed document every call, continuations included, is one server copy op (quota, rate limit, audit); the description and README say so.
  - `search`: 20 matches per call plus `total`; each snippet at most 160 characters.
  - `get_cells`: 500 cells per call; `truncated: true` when cut (by this cap or the controller's own).
  - `get_outline`: at most 200 headings / slide titles, with `truncated`.
- **Tool-level error codes** added to the controller's: `unknown-tool`, `bad-input`, `needs-user`, `busy`, `not-a-presentation`, `not-presenting`, `no-viewer` (the ref is empty), `viewer-error` (the viewer failed in a way that has no code).
- **View-moving calls run one at a time, in the order received** (`go_to`, `show_match`, `search`, a `reveal` read, a `slideshow` action): models often send several tool calls in one turn, and failing the second would make them retry. Reads without `reveal` run concurrently. `busy` is answered only when 8 view-moving calls are already waiting. Cost if wrong: a slow call delays the ones behind it.
- **Schemas stay flat** (`type`, `properties`, `required`, `enum`, `minimum`, `additionalProperties: false`; no `oneOf`, no union types): some providers refuse or ignore the rest. "Exactly one of" is enforced by the validator and stated in the description. A sheet is `sheet` (name) or `sheet_number` (1-based).
- **The package typechecks with the DOM lib** (`lib: ["ES2020", "DOM"]`): `officeview`'s handle types use DOM types.
- **Owner steps this stage cannot do itself:** a new workspace package changes `bun.lock`, CI installs with `--frozen-lockfile`, and running `bun install` is not allowed here, so the owner runs it once after Task 2's package files exist (Task 2 stops for it). The peer range `officeview >=0.13.0` names the next, unreleased version; the owner confirms the number at release.
- **`not-ready` carries `retry: true`** and `rate-limited` too, so a model (or a host loop) can tell "try again" from "give up".
- **Publishing:** the package is set up like `packages/omml` (build script, packed smoke test, CI steps, a tag-triggered publish workflow), version `0.1.0`, `private: true` in the workspace as omml is. Nothing is published in this stage; a release is the owner's step.

### File map

- `packages/assistant/package.json`, `tsconfig.json`, `tsconfig.build.json`, `tsconfig.test.json`, `vitest.config.ts`, `README.md`
- `packages/assistant/src/index.ts`: exports `createDocumentTools`, types
- `packages/assistant/src/definitions.ts`: the seven tool definitions (name, description, JSON Schema)
- `packages/assistant/src/validate.ts`: a small validator for the flat schemas (type, required, enum, minimum, integer, no extra keys) plus each tool's "exactly one of" rule
- `packages/assistant/src/run.ts`: dispatch, controller acquisition, error normalisation, the view-moving queue
- `packages/assistant/src/tools/{outline,text,cells,search,navigate,slideshow}.ts`: one mapper each (1-based mapping, caps)
- `packages/assistant/tests/*.test.ts`: against a fake `ViewerController` (node environment); `packages/assistant/tests/integration.test.tsx` against a real `<OfficeDoc>` (jsdom, run from the root vitest config)
- `packages/assistant/scripts/{build-package.ts,smoke-pack.ts}`; root `package.json` scripts `build:assistant`, `smoke:assistant`, `test:assistant`, `typecheck:assistant`; `.github/workflows/ci.yml` steps; `.github/workflows/publish-assistant.yml`
- Main library (Task 1 only): `src/components/controller/{types.ts,bridge.ts,remoteBridge.ts,legacy.ts,remote.ts,sheet.ts}` and the component that owns the running show on each path
- `src/demo/`: the `?controller` panel gains a "Tools" mode that calls `tools.run` (Task 6)

### Task 1: `controller.slideshow()` in the main library

**Files:** `src/components/controller/types.ts`, the legacy and units bridges and controllers, `sheet.ts`; tests `tests/viewer-controller.test.tsx`, `tests/stream/remote-controller.test.tsx`, `tests/sheet-controller.test.tsx`.

**Produces** (in `controller/types.ts`, no import from `present.ts`):

```ts
/** The running slideshow of this viewer, in the controller's page numbers (0-based, hidden slides counted). */
export interface ViewerShow {
  readonly page: number
  next(): void
  previous(): void
  /** A hidden or out-of-range page answers `no-such-page` and does not move the show. */
  goTo(page: number): ViewerError | undefined
  exit(): void
  readonly ended: Promise<void>
}
// ViewerController gains: slideshow(): ViewerShow | null
```

- [ ] **Step 1 (spike, no commit):** find where each path keeps the running `SlideShowSession` (local pptx, streamed pptx), how the bridge's `presenting()` is derived from it, how `session.slideIndex` relates to the controller's page on each path when the deck has hidden slides, and what `session.goTo` does today for a hidden slide on a local deck. Write the findings in the report.
- [ ] **Step 2: failing tests.** Local pptx: `slideshow()` is null before a show; after `present()` resolves it is a `ViewerShow` whose `page` equals `where().page`; `next()` moves both; after `exit()` and `ended` it is null. A docx and a sheet controller return null. Streamed pptx: the same assertions. Hidden slides, both paths (a deck whose second slide is hidden): `page` after `next()` from the first slide is 2, not 1; `goTo(1)` answers `no-such-page` and the show stays; `goTo(2)` lands on the third slide; `goTo(99)` answers `no-such-page`. After a document swap a held controller returns null, and a `ViewerShow` obtained before the swap does nothing.
- [ ] **Step 3:** implement: the bridge gains `show(): SlideShowSession | null`; each controller wraps it as a `ViewerShow` with the page mapping (null when the bridge is gone, ended, or of another epoch).
- [ ] **Step 4:** `npx tsc --noEmit -p .`; the three test files; `cd server && bun test test/client-text.test.ts` (remote path purity); `OV_MODULE_MAP=1 bun run build && bun scripts/eager-budget.ts` and record the number (must stay ≤ 38720).
- [ ] **Step 5:** CHANGELOG ("**Behaviour change for hosts that implement or mock the controller:** `slideshow()` is a new required member"). Commit.

### Task 2: package skeleton, definitions, validation

**Produces:**

```ts
export interface ToolDefinition { name: string; description: string; input_schema: Record<string, unknown> }
export type ToolError = { error: string; message: string; retry?: true }
export interface DocumentToolsLimits { textChars: number; searchMatches: number; snippetChars: number; cells: number; outlineItems: number; slideshowStartMs: number }
export interface DocumentToolsOptions { limits?: Partial<DocumentToolsLimits>; requestSlideshow?: (opts: { from?: number }) => Promise<'started' | 'dismissed'> }
export interface DocumentTools { readonly definitions: readonly ToolDefinition[]; run(name: string, input: unknown): Promise<unknown> }
export function createDocumentTools(viewerRef: { readonly current: OfficeViewerHandle | null }, opts?: DocumentToolsOptions): DocumentTools
```

Tool inputs (all objects, `additionalProperties: false`):

| Tool | Input |
|---|---|
| `get_outline` | `{}` |
| `get_text` | exactly one of `page`, `slide` (integer ≥ 1); `offset?` (integer ≥ 0); `reveal?` (boolean) |
| `get_cells` | exactly one of `sheet` (string, the name), `sheet_number` (integer ≥ 1); `range` (string); `reveal?` |
| `search` | `query` (string), `case_sensitive?` |
| `show_match` | `match` (integer ≥ 1) |
| `go_to` | exactly one of `page`, `slide`, `sheet`, `sheet_number` |
| `slideshow` | `action` (`start`, `next`, `previous`, `go_to`, `exit`), `slide?` (integer ≥ 1; required for `go_to`, optional for `start`) |

- [ ] **Step 1:** package files as `packages/omml` has them (tsconfig `lib: ["ES2020", "DOM"]`, `types: []`; `peerDependencies: { officeview: ">=0.13.0" }`; types reach the main library through a tsconfig `paths` entry to `../../src/index.ts`, as the root does for omml). Root scripts `test:assistant`, `typecheck:assistant`. **Then stop and report:** the owner runs `bun install` to update `bun.lock` before the branch can pass CI; continue with Step 2 meanwhile (tests and typecheck do not need the lockfile).
- [ ] **Step 2: failing tests** (`tests/definitions.test.ts`): seven definitions with the names above, unique; every `input_schema` is `type: 'object'` with `additionalProperties: false`; each schema, walked in full, uses only `type` (a single string), `properties`, `required`, `enum`, `minimum`, `description`, `additionalProperties`; `JSON.parse(JSON.stringify(definitions))` deep-equals `definitions`; every description is 1–600 characters and names what the tool costs (text read, view move, or neither).
- [ ] **Step 3: failing tests** (`tests/validate.test.ts`): per tool, one valid input and these invalid ones → `{ error: 'bad-input', message }` naming the field: a string page, `page: 0`, `page: 1.5`, both `page` and `slide`, neither, an extra key, `slideshow go_to` without `slide`, a non-string `query` (an empty string passes validation: `empty-query` is the controller's answer). `run('nope', {})` → `unknown-tool` listing the valid names. `run` with input `null` or an array → `bad-input`.
- [ ] **Step 4:** implement `definitions.ts`, `validate.ts`, and `run` up to validation (tools answer `not-ready` until Task 3). Descriptions follow the spec: what it does, what it costs, when to prefer another ("use `search` before reading pages one by one"; "`get_text` returns at most 8000 characters; pass `next_offset` to continue").
- [ ] **Step 5:** `bun run typecheck:assistant && bun run test:assistant`. Commit.

### Task 3: read tools (`get_outline`, `get_text`, `get_cells`) and error normalisation

Tests use a fake controller built by a helper `fakeViewer(overrides)` returning `{ ref, calls }`.

- [ ] **Step 1: failing tests, mapping.**
  - `get_outline` on slides: titles' `slide` becomes 1-based; result has `kind`, `count`, `copy_allowed`; `sheets` passed through; 250 headings → 200 and `truncated: true`.
  - `get_text { page: 2 }` calls `text({ page: 1 }, { reveal: false })`; `{ slide: 3, reveal: true }` calls `text({ slide: 2 }, { reveal: true })`.
  - A 20000-character text: first call returns 8000 characters, `truncated: true`, `next_offset: 8000`, `total_chars: 20000`; `offset: 16000` returns the last 4000 with `truncated: false` and no `next_offset`; `offset` past the end → `bad-input`. A cut never splits a surrogate pair (test with an emoji across the boundary), and an `offset` that lands inside a pair starts at the pair's first unit. Each call, continuations included, calls the controller's `text` exactly once (the test counts).
  - `limits: { textChars: 100 }` is honoured.
  - `get_cells { sheet_number: 2, range: 'A1:B2' }` calls `cells(1, 'A1:B2', { reveal: false })`; `{ sheet: 'Data' }` passes the name; both or neither → `bad-input`; 800 cells → 500 and `truncated: true`; the controller's own `truncated: true` is kept; `unavailable` passed through.
- [ ] **Step 2: failing tests, errors.** Each `ViewerError` code comes back unchanged with its message; `not-ready` and `rate-limited` gain `retry: true`. `controller()` rejecting with `Error('not-ready: loading')` → `{ error: 'not-ready', retry: true }`; rejecting with `{ error: 'not-supported', message }` → that object; rejecting with any other `Error` → `{ error: 'viewer-error', message }`. `viewerRef.current === null` → `no-viewer`. A copy-protected viewer: `get_text` and `get_cells` → `text-unavailable`, and `get_outline` returns `copy_allowed: false` with no titles or headings (the controller already withholds them; the test pins that the tool adds none).
- [ ] **Step 3:** implement. `run` acquires the controller per call.
- [ ] **Step 4:** typecheck, tests. Commit.

### Task 4: `search`, `show_match`, `go_to`, the view-moving queue

- [ ] **Step 1: failing tests.**
  - `search { query: 'x', case_sensitive: true }` calls `search('x', { caseSensitive: true })`. Result `{ query, total, matches: [{ match, page | slide | sheet, cell?, snippet? }] }`: `match` and `page` 1-based; on `kind: 'slides'` the member is `slide`; on sheets `sheet` (name) and `cell`. 45 matches → 20 and `total: 45`, `truncated: true`. A 400-character snippet → 160 with an ellipsis. No `snippet` member when the controller gave none (copy off, streams).
  - `show_match { match: 3 }` calls `showMatch(2)`; result page/slide 1-based; `no-such-match` and `search-changed` pass through.
  - `go_to { page: 5 }` → `goTo({ page: 4 })`; `{ slide }`, `{ sheet: 'Notes' }`, `{ sheet_number: 2 }` → `{ sheet: 1 }`. Result is the position, 1-based, with `presenting`.
  - Order: with `go_to` pending, a second `go_to` and a `show_match` wait and then run in the order received (the fake records call order); `get_text` without `reveal` during a pending `go_to` runs at once; `get_text` with `reveal` waits its turn. A call that fails or whose controller rejects does not block the next. With 8 view-moving calls waiting, the next answers `busy` at once.
- [ ] **Step 2:** implement. **Step 3:** typecheck, tests. Commit.

### Task 5: `slideshow`

- [ ] **Step 1: failing tests** (fake controller with `slideshow()` and a fake session recording calls).
  - Not a deck (`outline().kind !== 'slides'`) → `not-a-presentation` for every action; an `outline()` error (for example `not-ready` while a deck loads) passes through instead.
  - `next`, `previous`, `exit` with no running show → `not-presenting`. With one: the `ViewerShow` method is called once; `next`/`previous`/`go_to` return `{ slide, presenting: true }` (1-based, from `show.page` after the call); `exit` awaits `ended` and returns `{ presenting: false }`.
  - `go_to { slide: 4 }` calls `show.goTo(3)`; its `no-such-page` answer (hidden or out of range) is returned.
  - `start` when a show already runs → `{ slide, presenting: true, already: true }`.
  - `start` without `requestSlideshow` → `needs-user`. With a hook resolving `'started'`: the hook receives `{ from: slide - 1 }` (or `{}`), and the result is `{ slide, presenting: true }` read from `controller.slideshow()`; resolving `'dismissed'` → `needs-user`; a hook that rejects (including a `SlideShowError`) → `{ error: code or 'needs-user', message }`; `'started'` but no show appears → `needs-user`; a hook still pending after `slideshowStartMs` (fake timers) → `needs-user`, and the next view-moving call then runs.
  - `slideshow` actions take their turn with the other view-moving calls.
- [ ] **Step 2:** implement. **Step 3:** typecheck, tests. Commit.

### Task 6: integration, build, demo, docs

- [ ] **Step 1: integration test** (`packages/assistant/tests/integration.test.tsx`, jsdom, included from the root vitest config): mount `<OfficeDoc>` with the sample docx and call `get_outline`, `get_text { page: 1 }`, `search`, `show_match { match: 1 }`, `go_to`; with the sample xlsx `get_cells`; with `allowCopy={false}` `get_text` → `text-unavailable` and `search` without snippets; with the sample pptx `slideshow next` → `not-presenting`. This pins the package against the real controller, not the fake.
- [ ] **Step 2:** `scripts/build-package.ts` and `scripts/smoke-pack.ts` after omml's (ESM + `.d.ts`; the smoke test packs, installs into a temp project and calls `createDocumentTools` with a fake ref); root scripts `build:assistant`, `smoke:assistant`; CI steps next to omml's; `.github/workflows/publish-assistant.yml` after `publish-omml.yml` with tag `assistant-v*`.
- [ ] **Step 3:** demo: the `?controller` panel gains a "Tools" toggle: a tool-name select, a JSON input box and Run, showing `tools.run`'s result; `requestSlideshow` shows a "Start slideshow" button in the panel that calls `present()` in its click handler.
- [ ] **Step 4:** `packages/assistant/README.md`: the three-line example, the tool table, caps, error codes, a 30-line "tool loop" example written against a generic `callModel` function (no vendor SDK), the copy-protection and streamed-policy notes, and the host requirement that the viewer has a height. Root README gets one paragraph and a link. CHANGELOG.
- [ ] **Step 5:** full checks: `npx vitest run`, then `cd server && bun test` (alone), `bun run typecheck:assistant && bun run test:assistant && bun run smoke:assistant`, the eager build and number.

### Task 7: Stage 3 evidence and PR

- [ ] **Step 1:** runtime-verify in the demo (Chromium): through the Tools panel on a docx (`get_outline`, `get_text` with a cut and `next_offset`, `search`, `show_match`, `go_to`), a pptx (`slideshow start` → button → click → started; `next`, `go_to`, `exit`; `start` with the panel's hook dismissed → `needs-user`), an xlsx (`get_cells`, `go_to { sheet }`), a copy-protected sample, and one streamed document. Console clean.
- [ ] **Step 2:** evidence-pr: verifier pass, Codex review (w9:pJ), "Not verified" (no real model was driven; non-Chromium browsers; the publish workflow never ran; anything exercised only against the fake controller).

### Review focus for this stage

1. A model sends wrong input (strings for numbers, 0-based numbers, both `page` and `slide`, extra keys): a `bad-input` result naming the field, never a throw, never a view move (Task 2).
2. A long page: no call returns more than the cap, the continuation reaches the end exactly, and no character is lost or doubled at a boundary (Task 3).
3. The document changes between two tool calls: the second call uses the new document's controller (per-call acquisition) and 1-based numbers refer to it (Tasks 3, 6).
4. Copy protection and the streamed default policy: no text through any tool, including snippets and outline titles (Tasks 3, 4, 6).
5. `slideshow start` with nobody to click: `needs-user` after the timeout, and the calls queued behind it run (Task 5).
6. A deck with hidden slides: every slide number a tool takes or returns is the deck's number, on local and streamed shows alike (Tasks 1, 5).

---

## Stage 4: the assistant UI (`<OfficeAssistant>`)

Spec Parts D (the "Start slideshow" button) and E, with Part F's states shown by placeholder stills. Stage 3 gave `createDocumentTools`. This stage adds the optional UI a developer drops next to the viewer: a floating pencil that opens a chat popover (or a docked panel), shows the agent's reply and every tool step, has Stop, and puts up "Start slideshow" when the agent asks for a show. The in-show summon (Part E2) and the Codex pencil art are Stage 5.

```tsx
import { OfficeAssistant } from '@officeview/assistant/ui'
<OfficeFile ref={viewer} data={file} />
<OfficeAssistant viewer={viewer} agent={myAgent} />
```

### Rules for this stage

- The UI lives in the same package under a subpath export `@officeview/assistant/ui`. The core (`@officeview/assistant`) stays free of React. `react` and `react-dom` are optional peer dependencies used only by `/ui`.
- The UI talks to the viewer only through `createDocumentTools` and the controller. It never reaches into viewer internals. One tools object per mounted assistant, disposed on unmount and recreated when `viewer` changes.
- Styling uses the viewer's tokens. The viewer sets `data-ov-theme` on its own root, so a sibling does not inherit it. The assistant root is therefore its own theme root (`data-ov-theme-root`, `data-ov-theme` from a `theme` prop, default `'system'`), and `officeview.css` (which hosts already import) gives it the same tokens. Fallback values in the styles are the light defaults. Class names are prefixed `ov-assistant-`. The stylesheet is a string injected once per document. There are no CSS files, because the package build and the smoke test ship JS only.
- No change to the main library's eager bundle (budget 38720 B gz). Task 1's controller addition is lazy code plus types.
- Accessibility: keyboard reachable, visible focus, the conversation is an `aria-live="polite"` log, the pencil button has a name and `aria-expanded`, Stop is reachable while a turn runs, and Esc closes the popover and returns focus to the pencil. `prefers-reduced-motion` shows stills only.
- No AI call, no vendor SDK, no network request made by the package.
- Agent reply text is rendered as plain text only (no HTML, no Markdown, no auto-links): a document can steer the model's output.
- Importing and rendering must not touch `document` or `window` at module load or during render (server rendering); the stylesheet is injected in an effect.
- During a full-screen slideshow the assistant is not visible (the show covers it) until Stage 5's in-show summon.

### Rulings made while planning

- **`Agent` contract** (spec Part E, verbatim shape): `(turn: { message, history, tools, signal }) => AsyncIterable<string> | Promise<string>`. `tools` is the `DocumentTools` the UI records. `history` is `AssistantMessage[]`:

  ```ts
  type AssistantStep = { tool: string; input: unknown; result: unknown }
  type AssistantMessage =
    | { role: 'user'; text: string }
    | { role: 'assistant'; text: string; steps: AssistantStep[]; status: 'done' | 'stopped' | 'failed' }
    | { role: 'event'; event: 'document-changed' }
  ```

  Results in `steps` are the tool results as returned (already capped by the tools). The UI keeps an ordered list of parts per assistant turn (text runs and steps, in the order they happened) for rendering, and derives `history` from it (`text` = the concatenated text runs).
- **Document swaps:** when the viewer opens another document between turns or during one (the tools' `document` listener sees it), the conversation is kept and a `{ role: 'event', event: 'document-changed' }` message is added, shown as a divider ("A different document is open now"), so page numbers from earlier turns are not misread. A turn running at that moment continues; its tool calls answer `document-changed` as Stage 3 defines.
- **Step lines** are written by the UI from the tool name, input and result (for example "Searching for 'Q3 revenue'… 3 matches", "Reading page 2", "Going to slide 4", "Couldn't read page 2: copying is not allowed"). They are plain-text templates, one per tool and outcome, in one module so Stage 5 and translations can reuse them. They never include document text.
- **Pencil states** (spec Part F): `idle`, `listening` (input has text and focus), `thinking` (turn started and no text and no step running), `working` (a tool call is running), `pointing` (a step that moved the view just finished, for 1.5 s; or the start-slideshow button is up), `done` (turn ended, 2 s, then idle), `unsure` (the turn failed or the last step returned an error, 3 s, then idle). One pure reducer computes the state from events and is shared with Stage 5.
- **Placeholder pencil:** a static SVG pencil with a per-state accent (a small badge glyph and colour), built from theme tokens. Reduced motion means no animation. The Codex art replaces the SVG in Stage 5 under the same `state` prop.
- **Start slideshow:** the UI supplies the tools' `requestSlideshow`. It shows a "Start slideshow" button in the conversation (the pencil is in `pointing`) and a "Not now" button. Clicking calls `viewer.present({ from })` synchronously inside the click handler. `from` comes from Task 1's optional `controller.presentFrom?(page)`, computed when the hook is asked; a controller without it (a host's mock) gets `from` unchanged. The UI removes the buttons when the hook's `signal` aborts.
- **Stop** aborts the turn's `signal`, calls `return()` on the reply iterator, ends the turn with status `stopped`, and disposes the tools object, so queued moves answer `disposed` and a pending start prompt is dismissed. The next turn gets a fresh tools object. Each turn's agent gets its own `tools` wrapper: calls through a finished or stopped turn's wrapper answer `{ error: 'stopped' }` and add no step anywhere.
- **Errors:**
  - An agent that throws or rejects ends the turn `failed`, with a generic message in the conversation ("The assistant ran into a problem."). The thrown text is passed to `onError` and never shown, because it may carry provider details.
  - An agent that returns no text ends the turn `done`, showing only its steps.
- **Placement:** `placement: 'floating' | 'docked'` (default `floating`).
  - Floating: the pencil is absolutely positioned in the bottom-right of the nearest positioned ancestor (the host wraps viewer and assistant in a `position: relative` box), and the popover opens above it, 360 × min(520 px, 70%) of the box.
  - Docked: a column the host places, filling its container's height.
- **Props:** `viewer` (ref), `agent`, `placement?`, `theme?`, `title?` (default "Assistant"), `placeholder?`, `limits?` (passed to the tools; compared by value, so an inline object does not recreate them), `onError?`, `open?` / `onOpenChange?` (controlled or uncontrolled), `className?`. Nothing else.

### File map

- `src/components/controller/{types.ts,legacy.ts,remote.ts,sheet.ts}`: `presentFrom` (Task 1)
- `packages/assistant/src/ui/index.ts`: exports `OfficeAssistant`, `Pencil`, types
- `packages/assistant/src/ui/{session.ts,steps.ts,pencilState.ts,styles.ts,Pencil.tsx,OfficeAssistant.tsx}`
- `packages/assistant/tests/ui/*.test.ts(x)`: jsdom, root vitest config (like the integration test)
- `packages/assistant/{package.json,scripts/build-package.ts,scripts/smoke-pack.ts}`: the `./ui` export, a second bundle, peer deps
- `src/demo/`: an "Assistant" mode in the `?controller` panel with a scripted fake agent
- `packages/assistant/README.md`, CHANGELOG

### Task 1: `controller.presentFrom(page)`

**Produces:** an optional member `ViewerController.presentFrom?(page: number): number | ViewerError` (optional, so hosts that mock the controller are not broken). It is synchronous and returns the `from` value `present()` takes for the deck's 0-based `page`.
- Local deck: the page itself.
- Streamed deck: the page's index among the shown slides, or `no-such-page` for a hidden or out-of-range page.
- A viewer that is not a deck: `{ error: 'not-supported' }`. A controller whose document changed: `document-changed`.

- [ ] **Step 1: failing tests** in `tests/viewer-controller.test.tsx` and `tests/stream/remote-controller.test.tsx`:
  - local deck with a hidden slide 2 (0-based 1): `presentFrom(2) === 2`, `presentFrom(1) === 1`;
  - streamed deck with unit 1 hidden: `presentFrom(2) === 1`, `presentFrom(1)` → `no-such-page`, `presentFrom(9)` → `no-such-page`;
  - docx and sheet controllers → `not-supported`;
  - after a swap → `document-changed`.
- [ ] **Step 2:** implement on the three real controllers (lazy code). CHANGELOG (a new optional member).
- [ ] **Step 3:** tsc; the controller test files; purity (`cd server && bun test test/client-text.test.ts`); eager build + number (≤ 38720). Commit.

### Task 2: headless session (`session.ts`, `steps.ts`, `pencilState.ts`)

**Produces:**

```ts
export type PencilState = 'idle' | 'listening' | 'thinking' | 'working' | 'pointing' | 'done' | 'unsure'
export interface AssistantSession {
  messages(): readonly AssistantMessage[]          // with the running turn's partial text and steps
  pencil(): PencilState
  running(): boolean
  slideshowPrompt(): null | { slide: number; start(): void; dismiss(): void }   // start() must be called inside a click
  send(text: string): void                          // ignored while running or when text is blank
  stop(): void
  setTyping(typing: boolean): void
  subscribe(listener: () => void): () => void       // for useSyncExternalStore
  dispose(): void
}
export function createAssistantSession(opts: { viewer: { readonly current: OfficeViewerHandle | null }; agent: Agent; limits?: Partial<DocumentToolsLimits>; onError?: (e: unknown) => void; now?: () => number; setTimer?: typeof setTimeout; clearTimer?: typeof clearTimeout }): AssistantSession
export function describeStep(step: AssistantStep, phase: 'running' | 'done'): string
export function nextPencil(state: PencilMachine, event: PencilEvent): PencilMachine   // pure
```

- [ ] **Step 1: failing tests** (`packages/assistant/tests/ui/session.test.ts`, node environment, fake viewer from `tests/fake.ts`):
  - **Turns:**
    - `send` runs the agent once with `message`, `history` (earlier turns only) and `tools`. A streamed reply's chunks append in order. A `Promise<string>` reply appears whole.
    - A tool call through `tools.run` adds a step: "running" while pending, "done" with the result after. Steps keep call order.
    - `history` for turn 2 contains turn 1's user and assistant messages, with its steps.
  - **Stop:**
    - Aborts `signal` and ends the turn `stopped` with the text so far.
    - Later agent output is ignored, and a later `tools.run` answers `{ error: 'stopped' }` and adds no step.
  - **Errors:** an agent that throws → `failed`, the generic message, `onError` called with the error, and the thrown text not in `messages()`.
  - **Pencil:**
    - Sequence for a turn with one `search` → `thinking` → `working` → `pointing` (search moved the view) → `thinking` → `done` → `idle` after 2 s (fake timers).
    - A failed step → `unsure`, then `idle` after 3 s.
    - `setTyping(true)` while idle → `listening`.
  - **Slideshow:**
    - The agent calls `slideshow start` → `slideshowPrompt()` is set with the 1-based slide and the pencil is `pointing`.
    - `start()` calls `present({ from: controller.presentFrom(page) })` synchronously, using a fake handle that records the call.
    - `dismiss()` resolves the hook `'dismissed'`.
    - When the hook's signal aborts, the prompt clears.
  - **Step text:** for every tool and outcome, `describeStep` gives the template text, uses 1-based numbers, and never contains a snippet or cell text (use a fake result containing a marker string; it must not appear).
  - **Stop details:** Stop with a `go_to` queued behind a slow call → the queued call answers `disposed` and the fake controller's `goTo` is never called; Stop during a start prompt → the prompt clears and the hook resolves; a late `tools.run` from turn 1 during turn 2 → `stopped`, no step in either turn; the reply iterator's `return()` is called.
  - **Order:** text, step, text renders as three parts in that order; `history` joins the text.
  - **Document swap:** a `document` event between turns adds one `document-changed` event message (and it appears in the next turn's `history`).
  - **Lifetime:** `dispose()` disposes the tools, stops a running turn and clears timers.
- [ ] **Step 2:** implement. **Step 3:** `bun run typecheck:assistant`, `bun run test:assistant`. Commit.

### Task 3: `Pencil` and `OfficeAssistant` components

- [ ] **Step 1: failing tests** (`packages/assistant/tests/ui/assistant.test.tsx`, jsdom, Testing Library):
  - **Pencil:** `<Pencil state>` renders an `img` role with an accessible name per state ("Assistant is thinking"…).
  - **Floating:**
    - The pencil button has `aria-expanded=false`. A click opens the popover, which has a `dialog` role with the title, a log (`role="log"`, `aria-live="polite"`) and a labelled textarea, and focus moves to the textarea.
    - Enter sends. Shift+Enter adds a newline. Esc closes the popover and returns focus to the pencil.
  - **Turn rendering:** the user message, streamed text, step lines (running then done) and a Stop button while running. Stop ends the turn and the button goes away.
  - **Slideshow:**
    - The "Start slideshow" and "Not now" buttons appear for a `slideshow start`.
    - Clicking Start calls `present` inside the click (spy on a fake handle).
    - The buttons go when the hook's signal aborts.
  - **Placement and theming:**
    - `placement="docked"` renders the panel without the floating pencil button.
    - The stylesheet is injected once for two assistants, and the root carries `data-ov-theme` from the nearest themed ancestor.
  - **Lifetime:**
    - Unmount disposes the session.
    - Changing `viewer` recreates the tools, and the old ones are disposed.
  - **Reduced motion:** with `matchMedia('(prefers-reduced-motion: reduce)')` true, no element has an animation.
  - **Errors:** the agent error message is shown, and the thrown text never appears.
  - **Controlled `open`:** it follows the prop and reports changes through `onOpenChange`.
  - **Plain text:** a reply containing `<img src=x onerror=…>` and a URL renders as text: no element, no link.
  - **StrictMode:** under `<StrictMode>` the mount/unmount/mount cycle leaves a working session (a send works).
  - **Server rendering:** `renderToString(<OfficeAssistant …/>)` succeeds with `document` undefined in a node-environment test, and the stylesheet is injected only after mount.
  - **`limits` identity:** re-rendering with a new but equal inline `limits` object does not recreate the tools (count `controller()` acquisitions or tools creations).
  - **Theme as a sibling:** the assistant beside a viewer with `theme="dark"`, given `theme="dark"`, has `data-ov-theme="dark"` and `data-ov-theme-root` on its root.
- [ ] **Step 2:** implement with `useSyncExternalStore` over the session. **Step 3:** typecheck, tests. Commit.

### Task 4: packaging, demo, docs

- [ ] **Step 0 (first commit of the stage, before Task 2):** `package.json` gains `exports["./ui"]` and optional peers `react` and `react-dom` (`peerDependenciesMeta`). The owner runs `bun install` after it (lockfile).
- [ ] **Step 1:**
  - The build emits a second bundle (`dist/ui.js`, `.d.ts`). The bundle check allows bare imports of `react`, `react/jsx-runtime`, `react-dom` and `officeview` in `ui.js` only. The core bundle stays import-free.
  - The smoke test imports `@officeview/assistant/ui` in Node with React installed from the smoke's temp cache (`--ignore-scripts`). If that cannot run offline, check the declarations only and say so.
- [ ] **Step 2: demo.**
  - The `?controller` panel gains an "Assistant" mode: an `<OfficeAssistant>` over the open viewer, with a scripted fake agent.
  - The fake agent understands a few typed commands ("outline", "find <word>", "read page N", "present", "go to slide N") and calls the tools, streaming a short reply.
  - A placement toggle switches floating/docked.
- [ ] **Step 3: docs.** README `/ui` section: the example, props, the `Agent` contract and `history` shape, step lines, pencil states, theming, accessibility notes, and a 20-line adapter sketch from `history` to a generic chat message list. CHANGELOG.
- [ ] **Step 4:** full checks: tsc; `typecheck:assistant`; `test:assistant`; root vitest including `packages/assistant/tests/ui`; `npx vitest run` once; `cd server && bun test` alone; `build:assistant`; `smoke:assistant`; the eager build + number; `git status --short` clean.

### Task 5: Stage 4 evidence and PR

- [ ] **Step 1: runtime-verify** in the demo (Chromium), light and dark, floating and docked:
  - On a docx: open, type "find <word>", see the step line and highlight, Stop mid-turn, then Esc and Tab focus order.
  - On a pptx: "present" → Start slideshow → the show starts.
  - On an xlsx: "outline".
  - Reduced motion (emulated).
  - Screenshots of every pencil state; console clean.
- [ ] **Step 2:** evidence-pr: verifier, Codex review (w9:pJ), "Not verified" (no real model; the placeholder pencil; the assistant is hidden during a full-screen show until Stage 5; only Chromium; screen readers not run).

### Review focus for this stage

1. Stop pressed mid-turn: nothing the agent does afterwards shows up or moves the view (Task 2).
2. The "Start slideshow" click: `present()` is called inside the click, so the browser allows full screen, and on a streamed deck with hidden slides it opens the right slide (Tasks 1, 2, 3).
3. No document text in step lines when copying is not allowed (Task 2).
4. Keyboard only: open, type, send, Stop, Start slideshow and close all work, and focus returns to the pencil (Task 3).
5. Dark theme and a host that re-brands the tokens: the assistant follows (Task 3).

---

## Stage 5: the pencil art and the in-show assistant

Spec Parts E2 and F. Stage 4 shipped the assistant UI with a placeholder pencil; it is hidden during a full-screen show. This stage puts in Codex's pencil (owner-approved, with two fixes) and lets the person summon the assistant inside a running show.

### Rules for this stage

- Owner decision (2026-12-17): Codex's draft pencil (`.worktrees/_prompts/pencil/`: `pencil.svg`, `pencil.css`, `design.md`) is approved with two fixes:
  - the barrel gets its own yellow in both themes instead of borrowing `--ov-color-find` (which turns olive in dark mode);
  - `pointing` turns only the graphite point and its rays toward the target, and the face stays upright (no whole-pencil rotation).
- The pencil keeps the Stage 4 contract: `<Pencil state size>`, an `img` role with the same accessible names, the seven states, still frames that read at 48–96 px, and reduced motion meaning no animation.
- Eager budget 38720 B gz (now 38611): all show-side code stays in the lazy slideshow chunks (`src/slideshow/**`, `src/stream/remote/show.ts`); `present.ts` and `controller/types.ts` get types only.
- Remote path purity holds.
- The in-show layer and menu never appear in the presenter window's audience preview, in a captured slide or in print.
- While focus is in the in-show assistant's input, the show's keys do not act on the show; Esc leaves the input first (the input's own Esc), and only a second Esc reaches the show. Agent steps (`next`, `go_to`) still play.

### Rulings made while planning

- **Show-side API, on `ViewerShow`** (lazy, both local and streamed shows):
  - `layer(): HTMLElement | null`: a container inside the show's host element, above the slide, so full screen includes it. It is created on first call and removed when the show ends.
  - `onSummon(listener: () => void): () => void`: while at least one listener is registered, the show offers summoning. Pressing `A` (no modifier, and not inside a text control) calls the listeners, and so does the "Assistant" item of the corner menu.
- **The corner menu** (spec E2, "my call"):
  - A small button appears in the show's bottom-left corner when the pointer moves, and hides after 3 s without movement or when the pointer leaves.
  - It opens a menu with one item, "Assistant", shown only while a summon listener is registered. With no listener the menu is not rendered.
  - It is keyboard reachable (Tab from the show focuses it) and is never in the presenter preview or captures.
- **In-show assistant:**
  - `OfficeAssistant` registers `onSummon` while a show runs, and renders a portal into `layer()` when summoned.
  - The portal holds the pencil (56 px) in the bottom-right and one callout: the latest assistant text or step line, any "Start slideshow"-type prompt buttons, and the input with Send/Stop.
  - It holds no history; the full conversation is still there after the show.
  - `A` again, or Esc from the input when it is empty, hides it. The session is the same object, so a turn continues across summon and hide.
- **`A` while the callout's input has focus** types the letter (the input keeps its keys).

### File map

- `packages/assistant/src/ui/Pencil.tsx`, `styles.ts` (the art, the fixes) — Task 1
- `src/components/controller/{types.ts,show.ts,legacy.ts,remote.ts}`, `src/slideshow/player/{session.ts,...}`, `src/stream/remote/show.ts`, a new lazy `src/slideshow/player/corner-menu.ts` — Task 2
- `packages/assistant/src/ui/{OfficeAssistant.tsx,ShowCallout.tsx}` — Task 3
- demo, README, CHANGELOG, evidence — Task 4

### Task 1: the pencil art

- [ ] **Step 1: failing tests** (`packages/assistant/tests/ui/pencil.art.test.tsx`):
  - each of the seven states renders its distinguishing element (rays, scribble, thought dots, listen strokes, star + done mouth, unsure bubble + mouth, nothing extra for idle);
  - `data-state` is on the root;
  - the barrel fill does not reference `--ov-color-find`;
  - in `pointing` with `data-point="left" | "up" | "down"`, the face group has no rotation and the point group does;
  - under reduced motion, no element has an animation;
  - the accessible names are unchanged from Stage 4;
  - the 3:1 contrast of the face ink on the barrel, light and dark, using token defaults.
- [ ] **Step 2:** port the SVG and CSS into `Pencil.tsx`/`styles.ts` (scoped under `.ov-assistant`, no `@import`), apply the two fixes, and keep the size prop. `Pencil` gains an optional `point?: 'left' | 'up' | 'down'` (default `down`).
- [ ] **Step 3:** typecheck, tests, build + smoke. Commit.

### Task 2: show layer and summon (main library)

- [ ] **Step 1 (spike, no commit):** find in the local show (`src/slideshow/player/session.ts`) and the streamed show (`src/stream/remote/show.ts`):
  - the host element;
  - how keys are routed (focused controls inside the host already keep their keys);
  - what the presenter preview and the capture paths render, so a layer inside the host stays out of them;
  - how `ViewerShow` (`src/components/controller/show.ts`) reaches the session.

  Report how `layer()` and `onSummon()` reach both shows with no eager bytes.
- [ ] **Step 2: failing tests** (`tests/viewer-controller.test.tsx`, `tests/stream/remote-controller.test.tsx`, a new `tests/slideshow-corner-menu.test.tsx`):
  - `layer()` returns an element inside the show host and the same element on later calls; it is removed when the show ends, and `layer()` is then null.
  - With a summon listener, pressing `A` on the show calls it. `A` inside an input in the layer does not. Without listeners, `A` does nothing.
  - With a listener, the corner menu appears on pointer move and has an "Assistant" item that calls the listener; after 3 s idle it hides; without listeners there is no menu.
  - Unsubscribing removes the item.
  - Space, N and P typed into an input inside the layer do not advance the show.
  - The layer and the menu are absent from the presenter preview and from a captured slide.
  - Both paths are covered.
- [ ] **Step 3:** implement; tsc; controller and slideshow tests; purity; eager build + number (≤ 38720). Commit.

### Task 3: the in-show callout

- [ ] **Step 1: failing tests** (`packages/assistant/tests/ui/show.test.tsx`, with a fake `ViewerShow` that has `layer()` and `onSummon()`):
  - While a show runs, `OfficeAssistant` registers one summon listener, and unregisters it when the show ends or the assistant unmounts.
  - A summon renders a portal in the layer with the pencil and one callout showing the latest assistant text or step, and the input. Sending works, and the step lines update the callout.
  - The "Start slideshow" prompt is not shown in a show (a show is already running); other prompts are.
  - Esc in an empty input hides the callout; `A` from the show (a summon) toggles it.
  - Focus moves to the input on summon and back to the show host on hide.
  - Reduced motion is respected.
  - Leaving the show removes the portal, and the floating pencil returns.
- [ ] **Step 2:** implement (`ShowCallout.tsx`, portal, the same session). **Step 3:** typecheck, tests, build + smoke. Commit.

### Task 4: demo, docs, evidence, PR

- [ ] **Step 1:** the demo's Assistant mode works in a show: start a show, press `A`, type "next slide", and see it play.
- [ ] **Step 2:** README (in-show section: `A`, the corner menu, Esc behaviour, what is hidden in the presenter preview), CHANGELOG (both packages), and the pencil design note (its state table) in the README.
- [ ] **Step 3:** full checks (tsc, typecheck:assistant, test:assistant, root vitest, the server suite alone, build + smoke, eager).
- [ ] **Step 4:** runtime-verify in Chromium:
  - pencil states, light and dark, at 48 and 96 px, with reduced motion;
  - in a local show: the corner menu, `A`, a turn while presenting, Esc;
  - a streamed show;
  - the presenter window preview without the layer, if a popup can be opened.
- [ ] **Step 5:** evidence-pr: verifier, Codex review (w9:pJ), "Not verified" (no real model; only Chromium; screen readers not run; real full screen in headless).

### Review focus for this stage

1. Typing in the in-show input never moves the show; agent steps still do (Tasks 2, 3).
2. Nothing of the assistant leaks into the presenter window's audience preview or a captured slide (Task 2).
3. The show ending while the callout is open, or the assistant unmounting during a show: no leftover layer, listener or portal (Tasks 2, 3).
4. The pencil reads at 48 px in light and dark, and the face stays upright when pointing (Task 1).
5. Reduced motion: no animation anywhere, in the show or out (Tasks 1, 3).
