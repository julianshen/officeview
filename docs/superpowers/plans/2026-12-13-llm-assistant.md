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
