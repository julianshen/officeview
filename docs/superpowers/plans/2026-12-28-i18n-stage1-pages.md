# Interface languages, stage 1: pages. Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** With `locale` set, everything around a Word or PowerPoint file is in the reader's language: toolbar, find, print, status, thumbnails, the macro source panel, file-open errors, load notices and streamed pages.

**Architecture:** Four new English files, each loaded only with the code that shows it: `controls` (shared by pages, streams and sheets), `paged`, `stream` and `macros`; `errors` grows. Components call `useText(area)`. Code that runs outside React returns a reason or a function of `t`, never finished text, so a message on screen follows a language change. The stage starts by moving code out of the main file.

**Tech Stack:** TypeScript, React ≥ 18, Vite library build, Bun 1.4.5, vitest with jsdom, Playwright. No new dependency.

**Spec:** `docs/superpowers/specs/2026-12-28-i18n-design.md`. Stage 0 is merged (`b1a52259`); its plan is `2026-12-28-i18n-stage0-setup.md`.

## Decisions for the owner

Approving this plan accepts the proposals below. Any of them can change before Task 2.

| # | Question | Proposal | Why |
|---|---|---|---|
| 1 | The main-file limit | Lower it from 42,800 to **42,300 B**, its value before this project | Task 1 brings the file to 41,876 B, so all nine languages will have cost it nothing |
| 2 | Chart descriptions that screen readers hear, such as "Column chart, 2 series" | English in this stage. Stage 2 translates them for pages and sheets together | The design never mentions them. One function serves both views, and it has a memory budget of its own |
| 3 | Accent names ("Precision Red", "Wafer Silver") | Translate them | A reader picks from them in the Appearance card |
| 4 | Errors when a stream cannot open: English readers see a raw code, `connect-failed` | Keep it in English for now; write a proper sentence in the other languages | The design says nothing changes without `locale`. A better English sentence is a separate, visible change |
| 5 | The saved-values and hidden-cell-data notices | Move them here from stage 2 | `<OfficeFile>` joins its notices into one line marked with one language, so an English one among them is marked wrongly. The interactive sheet view shows its own copy, English until stage 2, and `<OfficeFile>` hides its line there: a reader never sees both |

Two details differ from the approved outline:

- **Errors are recognised by their code**, not by a `text` id on each one. Codes exist already, and reach `<OfficeFile>` from the worker and the stream.
- **Printing reports a reason**, not a sentence it was given, so a notice on screen follows a language change.

**Not in this plan: moving the RTF and ODT readers out of the main file.** It would save about 16 KB more, but
`parseRtf` and `parseOdt` are public exports, so it breaks hosts that import them. Nothing here needs it.

**Until stage 2 lands,** a sheet shows its search, zoom, Appearance and "View only" controls in the reader's language and
everything else in English.

## Where the main file can save space

Measured in scratch copies of `ce657da7`, on a Mac (CI's Linux gives about 5 B less). "Up front" is every file a page
loads before it shows anything.

| Trial | `dist/index.js` | Up front | Public API |
|---|---|---|---|
| Today | 42,781 | 489,844 | |
| **Task 1: split `package-sniff.ts`** | **41,876** (−905) | **476,141** (−13,703) | unchanged |
| Task 1, and `odfKind` on demand | 41,628 | 475,891 | unchanged, but one more file that can fail to load |
| Task 1, and RTF/ODT readers on demand | 25,798 | 460,061 | `parseRtf` and `parseOdt` leave the main entry |

`loadOfficeSource.ts` needs one small function from `package-sniff.ts`, and gets the whole ZIP sniffer with it. Bundled
into a host app, the first download falls by 11.5 KB with both Vite and esbuild. Webpack was not tried.

A second trial added this plan's text files on top. The main file was 41,879 B, each text file landed beside its
own code with no extra request, `check-eager.ts` passed, and so did 266 related tests.

## Global Constraints

- **Main file:** `dist/index.js` stays at or below **42,300 B** (decision 1). Only Tasks 1 and 7 change modules that are in it.
- **Every task ends with** `OV_MODULE_MAP=1 bun run build && bun scripts/eager-budget.ts && bun scripts/check-eager.ts`. Expected: within 20 B of 41,876, then `eager graph ok`.
- **No visible change without `locale` or `messages`:** same text, same accessible names, same DOM attributes. The one exception is the design's American spelling, "Custom color" and "Custom accent color"; `en-GB` keeps "colour". Existing tests change only where a task names them.
- A text file is imported only where the table under "Files" says. Any other import can split it into its own request, which `check-eager.ts` reports.
- **A sentence is one message.** Slides, pages and sheets each get their own message; never pass "Slide" or "Page" as a value.
- English writes numbers as today: only the word count has a separator. Other languages use `f.num`.
- **`lang`:** take `const tag = useContext(TextContext)?.tag`. Interface text gets `lang={tag}` on the smallest element that holds no canvas. Document text inside it (file title, find excerpts, VBA names and source) gets `lang={tag && ''}`, which means unknown. Chart descriptions get `lang={tag && 'en'}`. With no `locale` there is no attribute.
- A translated line that ends in an English detail keeps the line's language.
- `Error.message`, console text and diagnostics stay in English, unchanged. `viewerRemoteSource.ts:606` reads a count out of the saved-values message, so that wording must not move.
- React-free: `en/*`, `locales/*`, `load.ts` and `codes.ts`.
- Add a term to `docs/i18n/glossary.md` before using it in a table. Every new message goes into all complete tables in the same commit; the type check requires it.
- No comment explains away a shortcut; fix the cause.
- Commit messages end with the attribution line of whoever writes the commit. Commit by path: `git commit -F <msgfile> -- <paths>`. Never `-a`, amend or force-push. Push only when the owner says so.

## Review Focus

1. **The language changes while the Find card, a menu or a print notice is open:** the text changes in place, nothing closes, and focus stays. (Tasks 4, 5)
2. **German at 375 px:** the toolbar, the status line and the Find card are not cut off and do not overlap. (Task 9)
3. **A Chinese file name in a Japanese interface:** the title is not marked Japanese, so its characters keep their shapes. (Task 4)
4. **A streamed document's "Text unavailable." notice clears itself after a retry in every language.** Today the code compares the English text. (Task 6)
5. **The macro button while a language loads, or if its code cannot load:** it keeps its place, never an empty button. (Task 7)

## Messages in this stage, for the owner to check

Tier 1 is fully translated. "Raw" means English shows today's own message and the other languages say what is given here.

**`controls`**: pages, streamed pages and sheets

| Key | English | Tier |
|---|---|---|
| `controls.search`, `searchHint` | Search document · Search… | |
| `controls.indexing` | indexing… | 1 |
| `controls.noMatches` | no matches · no matches (*note*) | 1 |
| `controls.matchOf` | 2 of 14 · 2 of 200+ (*note*) | |
| `controls.prevMatch`, `nextMatch` | Previous match · Next match | |
| `controls.zoom`, `zoomOut`, `zoomReset`, `zoomIn` | Zoom · Zoom out · Reset zoom · Zoom in | |
| `controls.viewOnly`, `viewOnlyWhy` | View only · This viewer is read-only: the file is never changed. | |
| `controls.kindDocument`, `kindSlides`, `kindSheet` | DOC · SLIDES · SHEET (shown when the file name has no extension) | |
| `controls.appearance`, `mode`, `light`, `dark`, `system`, `accent` | Appearance · Mode · Light · Dark · System · Accent | |
| `controls.accentRed` … `accentTeal` | the seven names in `tokens.ts` | |
| `controls.custom`, `customColor`, `customAccentColor` | Custom · Custom color · Custom accent color | |
| `controls.darkened` | Darkened to #5B4CAD so white text on it stays readable. | |
| `controls.print`, `present` | Print · Present | |
| `controls.printFailed` | The document could not be printed. Please try again. | 1 |
| `controls.printTooLarge` | This document is too large to print from the viewer. | 1 |

**`paged`**: Word and PowerPoint pages

| Key | English | Tier |
|---|---|---|
| `paged.toolbar`, `loading` | Document toolbar · Loading pages | |
| `paged.slides`, `pages`, `slideThumbs`, `pageThumbs` | Slides · Pages · Slide thumbnails · Page thumbnails | |
| `paged.prevSlide`, `prevPage`, `nextSlide`, `nextPage` | Previous slide · Previous page · Next slide · Next page | |
| `paged.slide`, `page` | Slide 3 · Page 3 | |
| `paged.slideOf`, `pageOf`, `slideShort` | Slide 3 of 10 · Page 3 of 10 · Slide 3 / 10 | |
| `paged.slideNone`, `pageNone` | Slide — · Page — | |
| `paged.words`, `wordsPending` | 1,234 words · — words | |
| `paged.fit`, `copySelection`, `more` | Fit to width · Copy selection · More options | |
| `paged.copied`, `copyBlocked` | Copied · Copy blocked — press ⌘C | 1 |
| `paged.presentHint`, `presentOptions` | From the current slide · Present options | |
| `paged.fromBeginning`, `fromCurrent`, `presenterView` | From beginning · From current slide · Presenter View | |
| `paged.find`, `findResults`, `findClose` | Find · Find results · Close Find results | |
| `paged.findIndexing`, `findNone`, `findCount` | Indexing… · No matches · 1 match, 14 matches | 1 |
| `paged.findSlide`, `findPage` | s.3 · p.3 | |
| `paged.slideMatch`, `pageMatch` | Slide 3, match 2 · Page 3, match 2 | |
| `paged.prev`, `next` | Previous · Next | |
| `paged.slideCharts`, `pageCharts`, `sheetCharts` | Charts on slide 3 (2) · Charts on page 3 (2) · Charts on sheet 3 (2) | |
| `paged.printDismiss` | Dismiss print notice | |

**`stream`**: streamed pages, and the notices of streamed sheets

| Key | English | Tier |
|---|---|---|
| `stream.textOff` | Text selection and search aren't available in this view. | 1 |
| `stream.ended` | This viewing session has ended. | 1 |
| `stream.printPages`, `printSheets`, `from`, `to`, `cancel` | Print pages · Print sheets · From · To · Cancel | |
| `stream.upToPages`, `upToSheets` | Up to 20 pages per print. · Up to 20 sheets per print. | |
| `stream.sessionPages`, `sessionSheets` | Up to 20 pages in this session. · Up to 20 sheets in this session. | |
| `stream.preparing` | Preparing pages 3 of 10… | |
| `stream.printLimit` | Too many pages to print at once (limit: 20 pages). | 1 |
| `stream.printQuota` | Print limit for this session reached (20 pages). | 1 |
| `stream.busy` | Too many requests. Try again shortly. | 1 |
| `stream.copyLimit`, `copyTooLarge` | Selection too large to copy (limit: 20 paragraphs). · Selection too large to copy. | 1 |
| `stream.copyQuota` | Copy limit for this session reached (20 paragraphs). | 1 |
| `stream.copySlow`, `copyFailed` | This selection took too long to copy. Try a smaller selection. · Copy failed. | 1 |
| `stream.textFailed` | Text unavailable. | 1 |
| `stream.searchBusy`, `searchOff`, `searchFailed`, `searchTooLong` | too many requests · search unavailable · search failed · query too long | 1 |
| `stream.page`, `paragraph` | Page 3 · Paragraph 2 of 9. Press Enter to read. | |

**`macros`**: the macro source panel

| Key | English | Tier |
|---|---|---|
| `macros.button`, `loading`, `reading` | Macros · Loading VBA source viewer… · Reading VBA source… | |
| `macros.unavailable` | VBA source viewer unavailable. | 1 |
| `macros.failed` | VBA source unavailable. The project is invalid, too large or unsupported. | 1 |
| `macros.locked` | VBA source withheld. The project is locked or its protection status is unknown. | 1 |
| `macros.none`, `source`, `module` | No VBA modules found. · VBA source · Module | |
| `macros.standard`, `document`, `class`, `form` | Module1 (standard) · ThisDocument (document) · Class1 (class) · Form1 (form) | |
| `macros.automatic` | Automatic procedure names (inactive): AutoOpen, Document_Open | |

**`errors`**: opening a file. New ones; `errors.notOpened` goes, replaced by `errors.tooLarge`

| Key | English | Other languages say | Tier |
|---|---|---|---|
| `errors.tooLarge` | raw | This file is too large or too complex to open. | 1 |
| `errors.needsStorage` | raw | This file needs browser storage to open, and it is not available. | 1 |
| `errors.storageFull` | raw | This file needs more browser storage than is free. | 1 |
| `errors.savedValues` | Showing saved values — 12 formulas not recalculated (file too large) | the same | 1 |
| `errors.savedValuesLimit` | Showing saved values — 12 formulas not recalculated (formula evaluation limit) | the same | 1 |
| `errors.alternateContent` | Some cell data in *part* is wrapped in mc:AlternateContent and is not shown | the same | 1 |
| `errors.sessionEnded` | raw | This viewing session has ended. | 1 |
| `errors.connectFailed` | raw | The document server could not be reached. | 1 |
| `errors.accessRefused` | raw | You do not have access to this document. | 1 |
| `errors.serverBusy` | raw | The document server is busy. Try again shortly. | 1 |
| `errors.streamFormat` | raw | The document server cannot show this kind of file. | 1 |

Everything else met while opening a file is tier 2: the general line, then the English detail.

## Before you start

Work on `feature/i18n-stage1`, cut from `ce657da7`, in its own worktree. Run `bun install --frozen-lockfile`. Check that
`corpus/` holds its 70+ files. Line numbers below are from `ce657da7`. On 2026-12-28 no open pull request touches these
files; check again before Task 3.

## Files

| File | Responsibility | Imported by |
|---|---|---|
| `src/core/content-kind.ts` | Which format a content-types part names | `loadOfficeSource.ts`, `package-sniff.ts` |
| `src/i18n/en/controls.ts` | Shared controls | `viewerControls.tsx`, `ui/*`, `paged/*`, `remote/*` |
| `src/i18n/en/paged.ts` | Pages | `paged/*` |
| `src/i18n/en/stream.ts` | Streams | `remote/*` |
| `src/i18n/en/macros.ts` | Macro source | `MacroPanel.tsx`, `MacroSource.tsx` |
| `src/i18n/codes.ts` | Error code to message | `load.ts` |
| `src/debug/marked.ts` | The test-only language (never built) | tests, debug pages |
| `scripts/i18n-review.ts` | The reviewers' sheets | |

---

### Task 1: Take the ZIP sniffer out of the main file

**Files:** Create `src/core/content-kind.ts`. Modify `src/core/package-sniff.ts:17-51`, `src/components/loadOfficeSource.ts:27`, `scripts/eager-budget.ts:14-29`, `tests/helpers/eager-graph.ts:38`, and the limit in the design (lines 164 and 308). Test: `tests/ui-eager-graph.test.ts`.

**Interfaces, produced:**

```ts
// content-kind.ts, moved unchanged from package-sniff.ts, which keeps re-exporting the type
export type OfficeKind = 'docx' | 'xlsx' | 'pptx' | 'other'
export function mainContentKind(text: string): OfficeKind
```

- [ ] **Step 1:** Add `/src\/core\/(?:package-sniff|zip-stream)\.ts/` to `EAGER_FORBIDDEN`, with a case for each in `ui-eager-graph.test.ts`. Build and run `check-eager.ts`. Expected: it fails and names both modules.
- [ ] **Step 2:** Move `MAIN_CONTENT_TYPES`, `mainContentKind` and `OfficeKind`. `loadOfficeSource.ts` imports from `content-kind`.
- [ ] **Step 3:** Set `EAGER_BUDGET = 42300`, and correct the comment above it and the two lines in the design. Run the ending checks. Expected: `41876`, then `eager graph ok`.
- [ ] **Step 4:** Add `core/content-kind` beside `core/package-sniff` in the five tests that keep parsing code out of the streamed viewer: `tests/stream/t5-import-graph.test.ts:104`, `t5-no-package.test.ts:31,59`, `remote-show-{still-sounds,anim,media}.test.tsx`. Run them with `tests/xlsx-viewer-import.test.ts` and `tests/macro-open.test.ts`. Expected: PASS.
- [ ] **Step 5:** Commit: `perf: keep the ZIP sniffer out of the main file`.

### Task 2: A test language that marks every message

The untranslated-text test reads source code, and misses lower-case fragments ("search failed"), words built from values
("p.3") and names from tables (accent names, module kinds). A test language that marks every message finds those on the
rendered page.

**Files:** Create `src/debug/marked.ts`, `tests/helpers/unmarked.ts`, `tests/i18n-views.test.tsx`. Move `SAMPLES` from `tests/i18n-tables.test.ts` to `tests/helpers/i18n-samples.ts`. Modify `tests/helpers/interface-literals.ts`, `tests/i18n-literals.test.ts`.

**Interfaces, produced:**

```ts
// marked.ts: every message of every area as ⟦…⟧, 40% longer, padded with words so it can still wrap
export const marked: ViewerMessages
// unmarked.ts: text nodes and spoken attributes under `root` with two letters in a row and no ⟦⟧.
// `documentText` selects the elements whose text belongs to the file.
export function unmarked(root: Element, documentText?: string): string[]
```

- [ ] **Step 1: Write the failing tests**

```ts
// i18n-views.test.tsx
'marked text is at least 40% longer, keeps every value, and is marked once'     // all SAMPLES
'unmarked reports a text node, an aria-label, a title and a placeholder, and skips numbers and document text'
// i18n-literals.test.ts
'finds a sentence passed beside a key'      // log(e.key, "Copied to the clipboard")
'finds a sentence with a percentage'        // say("Copied 50% of the document")
'skips a lone key name in a replacement'    // keys.replace("Control", "Ctrl"); replaces the row that finds "Ctrl"
'skips the message of a refusal and of a diagnostic'  // new ImportRefusal(…), addDiagnostic(…), debugDiagnostic(…)
```

- [ ] **Step 2:** Run both files. Expected: FAIL.
- [ ] **Step 3:** Implement. In the finder, `%` counts as CSS only when the text has no three words in a row, and a call that takes `.key` skips key names only. Fix anything it now finds in a finished file.
- [ ] **Step 4:** Run them. Expected: PASS. `tooltip.ts` and `loadOfficeSource.ts` now have no findings, so take both off `WAITING`.
- [ ] **Step 5:** Commit: `test(i18n): a marked language, and two gaps in the literal finder`.

### Task 3: Controls shared by every view

**Files:** Create `src/i18n/en/controls.ts`. Modify `src/i18n/types.ts` (`ViewerMessages` gains the area), all locale tables, `src/components/viewerControls.tsx`, `ui/appearance.tsx`, `ui/chrome.tsx`, `ui/tooltip.ts`. Test: `tests/i18n-views.test.tsx`.

**Interfaces, produced:** `controls`, with arguments `noMatches {note?: string}`, `matchOf {n: number; total: number | string; note?: string}`, `darkened {color: string}`. `SearchBar`'s props do not change: the sheet viewer still passes English `note`, `countLabel` and `failure` until stage 2.

- [ ] **Step 1: Write the failing tests**

```ts
'the search bar, zoom controls, View only chip and kind tag show only marked text'
'the Appearance card shows only marked text, with a custom accent that is darkened'
'the darkened line keeps the color in its <code>, wherever the sentence puts it'   // ja and de
'a tooltip card has the lang of its control'
'Custom color is spelled for en-US, and Custom colour for en-GB'
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. Render `darkened` by splitting the finished sentence at the color. The tooltip card copies `el.closest('[lang]')`'s language only if that element is inside the theme root. Map accent keys to ids with a `Record<Accent, keyof typeof controls>`, so a new accent needs a name to compile. Take the three `.tsx` files off `WAITING`.
- [ ] **Step 4:** Run them with `tests/viewer-chrome.test.tsx`, `appearance.test.tsx` and `ui-tooltip.test.tsx`. Expected: PASS. Only the lookups of "Custom accent colour" change: `tests/appearance.test.tsx:160,162` and `tests/browser/appearance-switcher.spec.ts:88`. Run that spec too.
- [ ] **Step 5:** Commit: `feat(i18n): translate the shared viewer controls`.

### Task 4: The page toolbar, status line and thumbnails

**Files:** Create `src/i18n/en/paged.ts`. Modify `types.ts`, all tables, `paged/PagedToolbar.tsx`, `MoreMenu.tsx`, `PagedStatus.tsx`, `Spine.tsx`, `PageCharts.tsx`, and `PagedChrome.tsx` (what it passes to `PageCharts`). Test: `tests/i18n-views.test.tsx`, `tests/i18n-lang.test.tsx`.

**Interfaces, produced:** `paged`, with arguments `slide`/`page` `{n}`, `slideOf`/`pageOf`/`slideShort` `{n, total}`, `words {n}`, `slideCharts`/`pageCharts`/`sheetCharts` `{n; count?: number}`. `PageCharts` takes `kind: PagedKind` in place of `unit`.

- [ ] **Step 1: Write the failing tests**

```ts
'a Word page and a deck show only marked text, compact and regular'    // More and Present menus open
'1,234 words in English and 1.234 Wörter in German'
'a language change keeps the open Present menu and its focused item'
'the title is marked as unknown language, and has no lang without a locale'
'thumbnail labels are in the language, and no canvas gets a new lang'
'a sheet-too-large thumbnail is painted again after a language change'
'chart descriptions are marked English, and their list has the language'
```

- [ ] **Step 2:** Run them. Expected: FAIL. In the menu test, focus is lost because the item's React key is its label.
- [ ] **Step 3:** Implement. Menu items get fixed keys. A thumbnail's button holds a canvas, so with a tag it gets a visually hidden `<span lang>` in place of `aria-label`; without one it is unchanged. `paintedFrom` records the page's `words()` along with the pages, as `OfficeDoc.tsx:276` already does, and the paint effect depends on them. Take the five files off `WAITING`.
- [ ] **Step 4:** Run them with `tests/paged-toolbar.test.tsx`, `paged-spine-inspector.test.tsx` and `charts-a11y.test.tsx`. Expected: PASS, none changed.
- [ ] **Step 5:** Commit: `feat(i18n): translate the page toolbar, status and thumbnails`.

### Task 5: Find and print on pages

**Files:** Modify `paged/FindInspector.tsx`, `paged/PagedChrome.tsx:180-215`, `paged/printDocument.ts`. Test: `tests/i18n-views.test.tsx`. Existing tests that change: `tests/paged-print.test.tsx:93,118`, `tests/components/print-rasters.test.ts:4-5`, `tests/stream/remote-print-ui.test.tsx:218`, each from a sentence to its reason.

**Interfaces, produced:**

```ts
// printDocument.ts holds no text
export type PrintProblem = 'too-large' | 'failed'
onNotice(problem: PrintProblem): void         // printDocument and printRasters
```

- [ ] **Step 1: Write the failing tests**

```ts
'the Find card shows only marked text, apart from excerpts'     // with matches, without, indexing
'a language change keeps the Find card open and changes its text'
'a print notice on screen changes with the language'
'an excerpt is marked as unknown language'
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. `PagedChrome` keeps the problem in state and words it as it renders. `RemotePrint.tsx` words its reasons in Task 6; until then it maps them to today's English. Take the three files off `WAITING`.
- [ ] **Step 4:** Run them with the print tests. Expected: PASS.
- [ ] **Step 5:** Commit: `feat(i18n): translate find and print on pages`.

### Task 6: Streamed pages

**Files:** Create `src/i18n/en/stream.ts`. Modify `types.ts`, all tables, `remote/RemoteDocView.tsx`, `RemoteText.tsx`, `RemotePrint.tsx`, `RemoteSheetView.tsx`, `textUnavailable.ts` (keeps only the class name), `findStore.ts:25`. Test: `tests/i18n-views.test.tsx`. Existing tests that change: `tests/xlsx-stream-a11y.test.tsx`, `stream/remote-sheet-view.test.tsx`, `stream/remote-text.test.tsx` import the sentence from `en/stream` in place of `TEXT_UNAVAILABLE`.

**Interfaces, produced:**

```ts
type Line = (t: T<typeof WORDS>) => string      // WORDS = { ...controls, ...stream }, a module constant
export function printFailure(e: unknown): Line
export function copyFailure(e: unknown, caps: Manifest['caps']['copy']): Line
export function a11yFailure(e: unknown): Line
failure: { code: string } | undefined           // FindState; the search bar words it from the code
```

- [ ] **Step 1: Write the failing tests**

```ts
'a streamed deck shows only marked text'           // search, print dialog, progress, ended, text off, show failed
'a streamed sheet's own notices are marked'        // ended, text off; the rest waits for stage 2
'each copy, print and search failure has its own message'      // one row per code in the table above
'Text unavailable. clears after a retry succeeds, in German'
'a copy failure on screen changes with the language'
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. React calls a function handed to a state setter, so store a line with `setMessage(() => line)`. The self-clearing notice compares one shared `Line` by identity. `RemoteDocView.tsx:89` uses `core.sheetFailed`. `:479` words the show's failure as `OfficeDoc.tsx:388` does: only when it is the English of `core.showFailed`. The other failure, "The slideshow workspace cannot hold the output surface", stays English until stage 4. Take the four files off `WAITING`.
- [ ] **Step 4:** Run them with `bunx vitest run tests/stream`. Expected: PASS.
- [ ] **Step 5:** Commit: `feat(i18n): translate streamed pages`.

### Task 7: The macro source panel

**Files:** Create `src/i18n/en/macros.ts`. Modify `types.ts`, all tables, `MacroPanel.tsx`, `MacroSource.tsx`, `OfficeDoc.tsx:1115,1146`. Test: `tests/i18n-views.test.tsx`, `tests/macro-place.test.tsx`.

**Interfaces, produced:** `macros`, with arguments `standard`/`document`/`class`/`form` `{name: string}` and `automatic {names: readonly string[]}`. English joins the names with `', '`; other languages use `f.list`. The "shows every value" test in `i18n-tables` learns to check each item of a list.

- [ ] **Step 1: Write the failing tests**

```ts
'the macro panel shows only marked text, apart from names and source'    // ready, reading, failed, locked, none, not loaded
'module names and source are marked as unknown language'
'the button keeps its place while the language loads'
'the button keeps its place when its code cannot load'
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. This panel is not behind a view that waits for the language, so without text `MacroPanel` renders the same hidden button as its fallback. `OfficeDoc.tsx` uses one constant for the fallback and for the failed load; today the page moves up 21 px when that load fails. Take both files off `WAITING`.
- [ ] **Step 4:** Run them with `tests/macro-source.test.tsx`. Expected: PASS. In the ending checks, the main file may move by a few bytes.
- [ ] **Step 5:** Commit: `feat(i18n): translate the macro source panel`.

### Task 8: Errors and notices when a file opens

**Files:** Create `src/i18n/codes.ts`. Modify `src/i18n/load.ts`, `mainErrors.ts`, `en/errors.ts`, all tables, `src/components/largeSource.ts:31-131`. Test: `tests/i18n-load.test.ts`, `tests/i18n-office-file.test.tsx`.

**Interfaces, produced:** `errors` gains the eleven messages in the table above. The "raw" ones take `{raw: string}`, `savedValues` and `savedValuesLimit` take `{n: number}`, and `alternateContent` takes `{part: string}`.

```ts
// codes.ts: by `name` (ImportRefusal, PackageError, StreamSessionError), then `code`
export function codeText(e: unknown): TextRef | undefined
// load.ts: own text, then code, then wording (mainErrors.ts), then the general line. undefined = the table did not load
export async function load(locale?: string): Promise<Loaded | undefined>
// largeSource.ts: a notice cannot compile without its text
function addDiagnostic(doc: XlsxDocument, feature: NoticeFeature, message: string, text: TextRef): void
function debugDiagnostic(doc: XlsxDocument, feature: string, message: string): void
```

| Code | Message |
|---|---|
| `resource-limit` · `storage-error` · `quota` | `tooLarge` · `needsStorage` · `storageFull` |
| `session-expired`, `revoked`, `superseded`, `closed`, `session-rotated` | `sessionEnded` |
| `connect-failed`, `ready-timeout` | `connectFailed` |
| `auth-failed`, `policy-refused` | `accessRefused` |
| `rate-limited` · `unsupported-format` | `serverBusy` · `streamFormat` |
| any other | none: the wording decides, then the general line |

`parse-error` has no message of its own. It covers a file that is not an Office file (`zip-stream.ts:145`), a damaged one,
and any unexpected failure in a large spreadsheet (`largeSource.ts:299`). Calling all three damaged would be wrong.

- [ ] **Step 1: Write the failing tests**

```ts
'each code in the table gives its message, and in English the error's own'
'a parse-error is worded as before: not an Office file, damaged, or the general line with its English detail'
'a limit that mentions the central directory says too large'      // today its wording says "not an Office file"
'a refusal from the worker and a stream that cannot connect are worded through <OfficeFile>'
'an error from a host with the same code but another name is not one of ours'
'a workbook opened with saved values says so in German'           // both reasons
'hidden cell data is reported in German'
'a damaged file is only German'      // "Invalid XML numeric character reference", "corrupt deflate stream": two new wording rules
'a language table that fails to load warns once, for the file and its viewer together'
'the English notices are the English of their messages'           // the existing test, now for all five
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. Key the package codes by `Record<PackageErrorCode, keyof typeof errors | null>`, so a new code needs a decision to compile. Move the two notice constants (`largeSource.ts:41-42`) into their `addDiagnostic` calls; their test then reads the notices of opened files. `load()` catches a failed table and warns once per language; `react.ts` already treats a missing result as "use English", so the main file does not change. Remove `errors.notOpened` and its rule. Take `largeSource.ts` off `WAITING`.
- [ ] **Step 4:** Run them with `tests/xlsx-viewer-import.test.ts` and `xlsx-viewer-saved-notices.test.tsx`. Expected: PASS.
- [ ] **Step 5:** Commit: `feat(i18n): word file errors by their code, and every load notice`.

### Task 9: Nothing is cut off in longer languages

**Files:** Create `tests/browser/layout-faults.ts`, `tests/browser/i18n-pages.spec.ts`, `tests/browser/stream-i18n.spec.ts`. Modify `src/debug/viewer-e2e.tsx` and `stream-viewer.tsx`: `locale=<tag>` and `marked=1`.

**Interfaces, produced, for every later stage:**

```ts
/** Controls whose text is cut off, that leave the viewer, or that overlap another control. Text made to end in "…" is exempt. */
export function layoutFaults(page: Page): Promise<string[]>
```

CI runs only the `slideshow` browser project, so these specs are local evidence, like the golden images. They run in the
`chromium` and `stream` projects.

- [ ] **Step 1:** Write the specs. English, German and the marked language, each at 375×667 and 1280×800, for a Word file and a deck: at rest; Find with matches; the More or Present menu; the Appearance card; the print notice. For a streamed deck: search, the print dialog and the print notice.
- [ ] **Step 2:** Show that the helper can fail: with one label forced wider than its button, it names that button.
- [ ] **Step 3:** Run English first. Expected: no faults. If English has any, fix them or list them for the owner; do not exempt them silently.
- [ ] **Step 4:** Run German and marked. Fix each fault in the component, never by shortening the test language. Look at the screenshots too.
- [ ] **Step 5:** Commit: `test(i18n): check the page layout in longer languages`.

### Task 10: A sheet for each reviewer

**Files:** Create `scripts/i18n-review.ts`, `tests/i18n-review.test.ts`. Modify `docs/i18n/glossary.md` (how to make the sheets).

`bun scripts/i18n-review.ts <folder>` writes one CSV for each of the eight translated locales, with the columns Key,
English, Translation and Where. Messages with values use `SAMPLES`. "Where" comes from one line per area, such as "Page
toolbar, status line and thumbnails". The files start with a byte-order mark so that Excel reads them, and are not
committed.

- [ ] **Step 1: Write the failing tests:** `'every message of a complete language is in its sheet once'`, `'zh-HK and en-GB list only their own'`, `'commas, quotes and line breaks survive'`.
- [ ] **Step 2:** Run them. Expected: FAIL. Implement, and run them again. Expected: PASS.
- [ ] **Step 3:** Open the German sheet in the viewer's own debug page and check the columns.
- [ ] **Step 4:** Commit: `feat(i18n): sheets for translation reviewers`.

### Task 11: Everything together, evidence and the pull request

- [ ] **Step 1:** In `CHANGELOG.md`, say what is translated now, that sheets are partly translated until stage 2, that "Custom color" has American spelling, and that `errors.notOpened` is gone.
- [ ] **Step 2:** Run the full suite in three shards at once (`bunx vitest run --exclude 'tests/golden*.test.ts' --shard=N/3`), then `bun run test:server`, `bunx tsc --noEmit` and the other type checks. Expected: all pass, and no stage 1 file is on `WAITING`.
- [ ] **Step 3:** Run the golden images on this Mac: `bunx vitest run tests/golden`. Expected: no image differs. CI skips them, so report this in the pull request.
- [ ] **Step 4:** Run Task 9's specs again, the existing browser specs for pages, print, Appearance and tooltips, and the `stream` project, which stage 0 did not run. `paged-toolbar.spec.ts:369` also fails on `main`; report it and any other failure with its result on `main`.
- [ ] **Step 5:** Use the `runtime-verify` skill in German, Japanese and Traditional Chinese: a Word file and a deck with every menu open; find; a failed print; the macro source; a file that is too large; a streamed deck; a language switch with Find open. Expected: a clean console and an unchanged scroll position.
- [ ] **Step 6:** Have the whole branch reviewed by a fresh reviewer, and fix what matters. After a fix, repeat the checks above that cover it.
- [ ] **Step 7:** With the owner's go-ahead, push and open the pull request with the `evidence-pr` skill. Include the bundle numbers, the message tables above, and that no native speaker has read the translations.

---

## Left for later

| Item | Where |
|---|---|
| Chart descriptions, chart cards painted on the page, and the "more charts not listed" notes | Stage 2 (decision 2) |
| Notes the sheet viewer adds to the search bar | Stage 2 |
| The slideshow itself, and the errors it shows | Stage 4 |
| A host's own `messages` for an error, when the file that words errors cannot load | Not planned; the English error shows |
| Two console warnings when the language loader itself, not a table, cannot be fetched | Not planned; a fix would change the main file |
| `paged-toolbar.spec.ts:369` failing on `main` | Its own fix |
