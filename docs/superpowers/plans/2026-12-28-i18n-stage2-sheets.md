# Interface languages, stage 2: sheets and charts. Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** With `locale` set, the spreadsheet viewer is in the reader's language: headers, tabs, Go To, sort, filter, resizing, copy, print, status, notices, the macro run panel, streamed sheets, and what a screen reader hears about cells and charts.

**Architecture:** Two new English files: `sheet`, loaded with the sheet viewer, and `macroRun`, loaded with the macro run panel. Chart wording joins `controls`, which pages and sheets already share. The sheet viewer stores a function of `t` (a `Line`, as in stage 1) wherever it stores a finished sentence today. The engine keeps its English messages and codes; the interface turns them into words.

**Tech Stack:** TypeScript, React ≥ 18, Vite library build, Bun 1.4.5, vitest with jsdom, Playwright. No new dependency.

**Spec:** `docs/superpowers/specs/2026-12-28-i18n-design.md`. Stages 0 (`b1a52259`) and 1 (`69b4a0c4`) are merged.

## Decisions for the owner

Approving this plan accepts the proposals below. Any of them can change before Task 2.

| # | Question | Proposal | Why |
|---|---|---|---|
| 1 | The grey card painted where a chart cannot be drawn, such as "This chart type is not supported" | Keep the painted card in English. Translate the reason where it is also text: the status line of a sheet, and what a screen reader hears | Word, PowerPoint and Excel painting all draw this card, deep inside the page. Translating it means passing the language through each of them and repainting pages on a switch. The cost: on Word and PowerPoint pages, a sighted reader sees the reason only in English |
| 2 | Refusals that show an internal word in English, such as "Operation refused: merge." | Leave the English as it is. The other languages get a proper sentence, such as "This range contains merged cells." | The design says nothing changes without `locale`. Better English is a separate, visible change |
| 3 | The macro run panel (off unless a host sets `allowMacroExecution`) asks the reader to approve running code | Translate all of it, in a second pull request that waits until someone fluent has read those sentences in each language. Until then the panel stays in English | All translations so far are drafts nobody has checked. (2026-12-31: the owner chose to translate it now, checked by Claude; no native speaker has read it.) A wrong word here could lead someone to approve code they did not mean to run |
| 4 | File names under a Chinese, Japanese or Korean interface can show that language's letter shapes (open since stage 1) | Leave it. Add no setting until a host reports it | It happens only where a host supplies matching Noto fonts. Each fix found so far either adds a public setting or overrides the host's own font |
| 5 | Pivot, slicer and timeline text inside the sheet viewer | Stage 3, as designed. Until then those menus and notices stay English | Stage 3 rewrites the same code |
| 6 | The design adds a message id to each error from the worker | Use the reasons and codes the errors already carry, and match a few by their wording. Tests make each of those really happen | Nothing new crosses from the worker, and the reply-size accounting does not change |
| 7 | Pull requests | Two: sheets and charts (Tasks 1 to 10), then the macro run panel (Task 11) | The first does not have to wait for the reading in decision 3 |

Already approved in the design: `en-US` says "canceled" and "Color scale"; `en-GB` keeps "cancelled" and "Colour scale".

## What was measured

On `69b4a0c4`, on a Mac:

| Question | Result |
|---|---|
| English text left in the interface files of the sheet viewer | 418 places in 20 files, found by the test that looks for untranslated text; it misses some fragments; `InteractiveSheetDoc.tsx` has 131 and `MacroSheet.tsx` 75 |
| Error messages in the sheet engine and its clients | about 380 matched by a search. Most report broken internal state that a reader cannot cause |
| `dist/index.js` | 41,888 B of 42,300 |
| Trial: `sheet` and `macroRun` as their own English files | They land in the sheet viewer's and the macro panel's own files. No extra request |
| Trial: a separate `charts` English file | **Rejected.** It becomes an extra download for pages and sheets, and `check-eager.ts` fails |
| Trial: chart wording in `controls` | Main file 41,889 B; `check-eager.ts` passes. The helper that uses it became a small file of its own, so Task 3 puts it in `viewerControls.tsx` |

## Global Constraints

- **Main file:** `dist/index.js` stays at or below **42,300 B**. No task here should change it by more than 20 B.
- **Every task ends with** `OV_MODULE_MAP=1 bun run build && bun scripts/eager-budget.ts && bun scripts/check-eager.ts`. Expected: within 20 B of 41,888, then `eager graph ok`.
- **No visible change without `locale` or `messages`:** same text, accessible names and DOM attributes, apart from the American spellings above. Existing tests change only where a task names them.
- **A sentence is one message.** "Column B was not resized: …" and "Row 3 was not resized: …" are two messages, never one with "Column" passed in. The same goes for ascending/descending, width/height and singular/plural.
- **Stored text is a `Line`,** `(t) => string`, never a finished sentence, so what is on screen follows a language change. React calls a function given to a state setter, so a `Line` is never passed to one directly: store it as Task 4 says, or as `setNotice(() => line)`, as `RemotePrint.tsx` does. Compare and deduplicate by id, reason or code, never by the text.
- **Cached output and the language.** Every cache that can hold interface text does one of these:

  | Cache | On a language change |
  |---|---|
  | Painted sheet tiles (`sheetTiles.ts`) | Tiles that carry a notice (coarse) are dropped and painted again. Detail tiles, and tiles from a server, are kept |
  | Cell text (`SemanticPresentationCache`) | Kept: it never stores the "unavailable" text, which is worded as it is shown |
  | Conditional-format descriptions (`cf/text.ts`) | Kept: it will hold facts |
  | Chart descriptions (`paintables.ts`) | Kept: they will be worded from facts |
  | Find page and its notes | Kept: counts and codes, worded as they are shown |
- `Error.message`, refusal `message` and `reason`, console text, diagnostics and everything the viewer controller answers stay in English, unchanged. `viewerRemoteSource.ts:606` reads a count out of the saved-values message, so that wording must not move.
- **The server never sends or paints translated text.** `renderViewport` without words paints today's English.
- **`lang`:** `lang={tag}` goes on interface elements that hold no canvas: toolbar, tabs, menus, dialogs, header buttons, status. The grid and its cells get none, because the language of the cells is unknown. Sheet names, cell values in the filter list, file names and VBA names get `lang={tag && ''}` where they have an element of their own. Inside a sentence, an `aria-label` or the status line they cannot be marked, and take the language of the sentence. Text that is still English while a language is set (pivot notices, an unread macro panel) gets `lang={tag && 'en'}` where it has an element of its own.
- Column letters, cell addresses, sheet names, function names (`SUMPRODUCT`), key names and typed dates (`YYYY-MM-DD`) are not translated. Counts use `f.num` outside English; row numbers and addresses never get a separator.
- React-free: `en/*`, `locales/*` and `sheetWords.ts`.
- Add a term to `docs/i18n/glossary.md` before using it, following the words Excel uses. Every new message goes into all complete tables in the same commit. The one exception is `macroRun` for a language nobody has read yet (Task 11).
- No comment explains away a shortcut; fix the cause.
- Commit by path: `git commit -F <msgfile> -- <paths>`, with the writer's attribution line. Never `-a`, amend or force-push. Push only when the owner says so.

## Review Focus

1. **The language changes while a filter list, the sort dialog or a sort in progress is open:** the text changes in place; ticks, sort levels, scroll and focus stay. (Task 6)
2. **A notice on screen when the language changes** (a refused resize, a failed copy, a find failure): it follows, and is not announced twice. (Tasks 2, 4)
3. **German at 375 px:** the filter list, sort dialog, tabs and status line are not cut off or overlapping, and "no" is never the part that is shortened. (Task 9)
4. **A sheet named or filled in another language:** Japanese cells under a German interface draw and read exactly as without `locale`. (Tasks 5, 8)
5. **A streamed sheet refusing an operation:** a refusal that arrives from the server in English shows a sentence in the reader's language, with the English detail only when the reason is not one we know. (Task 8)

## Messages in this stage, for the owner to check

Tier 1 is fully translated. Tier 2 is a translated general line followed by the English detail; in English it shows
exactly today's message. "Raw" means English shows today's text and the others say what is given here.

**`sheet`: grid, headers, tabs, Go To**

| Keys | English |
|---|---|
| `sheet.viewer`, `grid`, `gridNamed`, `tabs`, `tabsLeft`, `tabsRight` | Spreadsheet viewer · Worksheet · Worksheet Sales · Worksheets · Scroll tabs left · Scroll tabs right |
| `sheet.capacity`, `capacityCoarse` | Worksheet capacity 1048576 rows by 16384 columns. · the same, then: Coarse view. Zoom in or inspect a cell for detail. |
| `sheet.corner`, `selectAll`, `selectColumn`, `selectRow` | Worksheet corner · Select worksheet · Select whole column B · Select row 3 |
| `sheet.columnActions`, `columnActionsFor`, `moreSort`, `cycleSort` | Column B actions · Actions for column B · More sort options for B · Cycle sort column B |
| `sheet.column`, `columnAsc`, `columnDesc`, `row` | Column B · Column B; sort priority 1, ascending · Column B; sort priority 1, descending · Row 3 |
| `sheet.sorting`, `unsorted`, `noFilter`, `filterColumn` | sorting · unsorted · No viewer filter · Filter column B — *rule* |
| `sheet.goTo`, `goToCell`, `goToNav`, `goToInvalid`, `goToFailed` | Go To · Go To cell · Worksheet navigation · Enter a valid cell address through XFD1048576. · Navigation failed. Please retry. |
| `sheet.addresses`, `space`, `displayed`, `original` | Cell addresses · Address space · Displayed cell · Original cell |
| `sheet.moreActions`, `copy`, `cancelCopy`, `resetSizes`, `resetSizesHint` | More sheet actions · Copy selection · Cancel copy · Reset sizes · Restore this sheet's workbook column widths and row heights |

**`sheet`: what is announced and shown in the status line**

| Keys | English |
|---|---|
| `sheet.selectedCells`, `selectedColumn(s)`, `selectedRow(s)`, `moreRanges` | B2; selected B2:C3 · selected column A · selected columns A:C · selected row 3 · selected rows 3:5 · and 2 more ranges |
| `sheet.cellSelected`, `allSelected`, `cleared`, `noRecords`, `navigationFailed` | selected · Worksheet selected. · Selection cleared. · No visible records. · Navigation unavailable. Please retry. |
| `sheet.zoomForDetail`, `selectionPartial` | Zoom in or inspect a cell for detail. · Selection highlight is incomplete at this zoom; zoom in for detail. |
| `sheet.records`, `body`, `bodyPartial`, `noCounts`, `countsLoading`, `countsIncomplete` | 5 of 9 records · Visible body 5 / complete body 9 · Visible body 5 / body 9 · Record counts unavailable · (loading) · (incomplete) |
| `sheet.inspect`, `hiddenByFilter`, `hiddenByAuthor` | Original cell B7; hidden by filter; read-only. · hidden by filter · authored hidden |
| `sheet.cellLoading`, `cellBlank`, `cellValue`, `cellFormula`, `cellNoValue`, `cellFailed`, `cellRetry` | Loading cell… · Blank cell · Value 5 · Value 5; formula A1+1 · Formula value unavailable · Cell unavailable (*code*); cannot retry · …; retry available |
| `sheet.loading`, `loadingCells`, `sorting…` | Loading sheet… · Loading… · Sorting column B… |

**`sheet`: sort and filter**

| Keys | English |
|---|---|
| `sheet.sort`, `sortNote`, `level`, `sortColumn`, `columnLetter`, `direction`, `ascending`, `descending` | Sort worksheet · View-only sort; formulas unchanged. · Level · Column · Column letter · Direction · Ascending · Descending |
| `sheet.levelColumn`, `levelDirection`, `moveUp`, `moveDown`, `removeLevel`, with their short forms, `addLevel` | Column level 1 · Direction level 1 · Move level 1 up · Move level 1 down · Remove level 1 · Move up · Move down · Remove level · Add level |
| `sheet.caseSensitive`, `hasHeader`, `tableProtects`, `retryRange`, `resolving` | Case sensitive · Range has a header row · Table metadata protects 1 header row(s) and 0 totals row(s). · Retry range · Resolving source range |
| `sheet.ok`, `cancel`, `close` | OK · Cancel · Close |
| `sheet.sortAsc`, `sortDesc`, `clearColumn`, `clearAll`, `method` | Sort ascending · Sort descending · Clear column · Clear all filters · Filter method |
| `sheet.byValues`, `byCustom`, `byDate`, `byNumber`, `byText` | Values and blanks · Custom filters (classification pending) · Date filters · Number filters · Text / mixed filters |
| `sheet.searchValues`, `searchAllValues`, `wildcards`, `selectAllValues`, `deselectAllValues`, `includeBlanks`, `blanks` | Search values · Search all values · Search with wildcards · Select All · Deselect All · Include blanks in searched Select All · (Blanks) |
| `sheet.valueError`, `valuePending`, `inspectValue`, `prevValues`, `nextValues`, `retryValues`, `valueCount` (with pending and incomplete forms) | *label* (error) · *label* — selection pending · Inspect value 3 · Previous values · Next values · Retry values · 12 selected · 2 pending · list incomplete |
| `sheet.twoConditions`, `combine`, `combineConditions`, `and`, `or`, `timeZone`, `replaces` | Use two conditions · Combine · Combine conditions · All (AND) · Either (OR) · Calendar dates in *zone*; periods include times and resolve at apply time. · OK will replace the previous filter range. |
| `sheet.condition`, `type`, `operator`, `value`, `through`, `period`, the kinds, and the wildcard hint | Condition 1 · Type · Operator · Value · Through · Period · Date preset · Calendar date · Number · Text · Use * / ? wildcards (~ escapes) |
| `sheet.op…` (13 operators), `sheet.preset…` (every date preset) | Equals · Does not equal · Greater than · … · Between (inclusive) · Today · … |
| `sheet.ruleOne`, `ruleRange`, `ruleBoth`, `ruleEither`, `ruleExcept`, `ruleIncluded`, `ruleAll`, `rulePeriod` | Greater than 5 · Between 1 through 5 · *a* AND *b* · *a* OR *b* · All except 3 values · 3 included values · Complete value-query selection · Date period: *preset* |

**`sheet`: results, notices and refusals**

| Keys | English | Tier |
|---|---|---|
| `sheet.sorted`, `filtered`, `filteredReplaced`, `filterCleared`, `filterClearedSaved`, `filterSame` | View-only sort applied; formulas unchanged. · Filter applied. · Filter applied. Previous filter range replaced. · Filter cleared. · Filter cleared. File's saved hidden rows remain hidden. · Filter unchanged. | 1 |
| `sheet.progress…` | Loading all values · Preparing selection · Searching all values · Sorting view · Filtering view · Applying | 1 |
| `sheet.refused` | Operation refused: *detail* | 2 |
| `sheet.refusedMerge`, `Array`, `Spill`, `Outside`, `Drawing`, `NoValue`, `Incomplete`, `Memory` | Raw. Others: This range contains merged cells. · … a fixed array formula. · … a formula that fills several cells. · The column is outside the data. · A picture or shape would be affected. · Some formula values are not available. · The data is still loading. Wait and retry. · There is not enough memory for this. | 1 |
| `sheet.refusedNoCell`, `NoData`, `Regions`, `Tables` | Raw. Others: Select a cell first. · There is no data here. · Select a cell inside one block of data. · More than one table contains this cell. | 1 |
| `sheet.incomplete`, `stale`, `canceled`, `unavailable`, `rangeIncomplete` | Source data is incomplete; wait and retry. · Source or view changed; reopen and retry. · Operation canceled. · Operation unavailable; retry. · Source range is incomplete. | 1 |
| `sheet.badDate`, `badNumber`, `badWildcard`, `badLevels`, `badColumns`, `maxLevels`, `dateOrder` | Enter a calendar date as YYYY-MM-DD. · Enter a finite number. · the two wildcard errors · Choose 1 to 8 sort levels. · Choose unique columns inside the resolved range. · Choose at most eight sort levels. · Reversed date bounds | 1 |
| `sheet.copied`, `copyCanceled`, `copyFailed`, `copyChanged`, `copyRetry`, `copyRefused` | Selection copied. · Copy canceled. · Copy failed. Try copying again. · Source or view changed; copy again. · Copy unavailable; retry. · *detail* | 1, last 2 |
| `sheet.findValues`, `findFailures`, `findLoading`, `findStopped`, `findLimit`, `findFailed`, `timeout` | 3 values unavailable · 2 source failures; retry may help · some sheets still loading · search stopped: *detail* · raw, others: too many matches; narrow the search · Search failed. · Query timed out after 120 seconds. Retry or choose a smaller range. | 1, `findStopped` 2 |
| `sheet.columnWidth`, `rowHeight` (with at-limit and fitted forms), `sizesReset`, `sizesNotReset` | Column B width 80 pixels (maximum), fitted to content. View only; the file is unchanged. · Column widths and row heights restored to the workbook sizes. · Sizes were not restored; try again. | 1 |
| `sheet.columnNot…`, `rowNot…` | Column B is hidden; it cannot be resized. · … was not resized; try again. · … was not fitted; try again. · … too many resized columns · … not enough memory · … cannot be represented · … can't be resized in this viewing mode. | 1 |
| `sheet.resizeHandle…`, `resizeHint…`, `dragWidth`, `dragHeight` | Resize column B · Drag to resize the column; double-click to fit · Width: 80 px · Height: 20 px | |
| `sheet.macrosFailed` | Unable to load the macro viewer. | 1 |
| `sheet.loadFailed`, `loadFailedStorage` | This sheet could not be fully loaded: *detail*. Reopen the file to try again. · … Free some browser storage for this site (or use a smaller file), then reopen the file. | 2 |
| `sheet.fonts`, `fontsMore`, `pictures`, `chartsOff`, `lowMemory`, `lowResolution`, `textMemory`, `formatMemory` | Fonts not available, shown with a fallback: A, B · … and 2 more · 3 pictures are not shown (image memory budget). · Charts are shown as placeholders: the chart engine could not be loaded. · This view is too large for the display memory budget. Make the viewer smaller. · Display resolution reduced to fit the memory budget. · Not enough memory to lay out this text; zoom in or close other views. · Value unavailable (formatting memory budget). | 1 |
| `sheet.notice` | Drawing, sparkline, shaping and layout messages from the engine | 2 |
| `sheet.printHint`, `printLarge`, `printChanged`, `printFailed`, `printOmitted`, `printPictures` | To print this spreadsheet, press Ctrl/Cmd+P inside the viewer. · the large-file sentence · The workbook changed while print was preparing; please print again. · Print unavailable; try again. · Sheet “Sales” is omitted from print: it exceeds the print memory budget. · Sheet “Sales”: 2 pictures are omitted from print (image memory budget). | 1 |
| `sheet.cf…` | Conditional formatting unavailable · Conditional formatting applied: fill, font · Data bar, 72% of range · Icon 2 of 3 · Color scale, 72% of range | 1 |
| `sheet.painted…` | Loading… · Zoom in or inspect a cell for detail · This sheet cannot be laid out · Cells could not be loaded | 1 |
| `sheet.stream…` | the five sentences at `InteractiveSheetDoc.tsx:509-517` · Too many values selected for this viewing mode. · Values changed; review the list and try again. · Selection too large for this viewing mode. · This filter isn't available in this viewing mode. | 1 |

**`controls`: charts, shared by pages and sheets**

| Keys | English | Tier |
|---|---|---|
| `controls.chart…` (19 types, and one for any other) | Chart · Column chart · Pie of pie chart · Box & whisker chart · … | |
| `controls.chartStacked`, `chartPercent` | stacked column chart · 100% stacked column chart (one message per type that can be stacked) | |
| `controls.chartNamed`, `chartNoName` | Chart: Sales. · Chart. | |
| `controls.chartSeries`, `chartCategories`, `chartRange`, `chartNoData`, `chartMoreSeries`, `chartCut` | 2 series · 4 categories (A, B, C, D) · North: 1 to 9 · North: no data · 3 more series · data truncated | |
| `controls.chartPlaceholder`, `chartWhy…` | placeholder: *reason*. The 14 reasons that start "This chart", and the named chart kinds that are not supported | 1; any other reason 2 |
| `controls.chartsNotListed`, `chartsNoMemory` | 3 more charts not listed. · Chart descriptions for this page could not be kept in memory. | 1 |
| `sheet.charts`, `chartNotice` | Charts on this sheet (2) · Chart “Sales” is shown as a placeholder: *reason*. | 1 |

**`macroRun`: the macro run panel.** Every sentence in `MacroSheet.tsx:95-299`, about 60 messages, tier 1. Where a
sentence is assembled from pieces today (rounding, lookups, limits), each variant becomes a whole message. Faults
(`MacroUnsupportedError (…)`) are tier 2: The macro did not finish. (*fault*)

## Before you start

Work on `feature/i18n-stage2`, cut from `main` once this plan is on it, in its own worktree. Run
`bun install --frozen-lockfile`, and check that `corpus/` holds its 70+ files. Line numbers are from `69b4a0c4`. Check
that no open pull request touches `src/components/xlsx/`.

## Files

| File | Responsibility | Imported by |
|---|---|---|
| `src/i18n/en/sheet.ts` | Sheet text | files in the sheet viewer's chunk only |
| `src/i18n/en/macroRun.ts` | Macro run panel text | `MacroSheet.tsx` only |
| `src/i18n/en/controls.ts` | Gains the chart messages | as today |
| `src/components/xlsx/sheetWords.ts` | Turns a refusal, an error or a notice into a `Line` | the sheet viewer's files |
| `src/charts/describe.ts` | Gains `chartFacts`; keeps the English `chartDescription` | as today |

---

### Task 1: A waiting list by sentence, and the sheet text file

`InteractiveSheetDoc.tsx` keeps its pivot sentences until stage 3, so a list of whole files is not enough.

**Files:** Create `src/i18n/en/sheet.ts`. Modify `src/i18n/types.ts`, `tests/helpers/interface-literals.ts`, `tests/i18n-literals.test.ts`, `tests/i18n-tables.test.ts`, `tests/helpers/i18n-samples.ts`, `docs/i18n/glossary.md`.

**Interfaces, produced:** `sheet` in `ViewerMessages`; `WAITING_TEXT: Readonly<Record<string, readonly string[]>>`, exact sentences still allowed in a file that is otherwise finished.

- [ ] **Step 1: Write the failing tests**

```ts
'has no untranslated text outside the files and sentences still waiting'
'every sentence still waiting is in its file'      // a stale entry fails
'en-GB keeps the spelling that en-US changed'   // each respelled message, listed as it is added
'pivot text is the only text waiting in the sheet viewer'   // each WAITING_TEXT entry matches /pivot|slicer|timeline|item mapping|date field/i, or is listed by line
```

- [ ] **Step 2:** Run `bunx vitest run tests/i18n-literals.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement. `WAITING_TEXT` starts empty; Task 4 fills it for `InteractiveSheetDoc.tsx`.
- [ ] **Step 4:** Add the sheet terms the glossary lacks (header row, wildcard, fit, placeholder, data bar, color scale, icon set, table, array formula, preset names).
- [ ] **Step 5:** Run the i18n tests. Expected: PASS. Commit: `test(i18n): let single sentences wait for their stage`.

### Task 2: Words for refusals and errors

**Files:** Create `src/components/xlsx/sheetWords.ts`, `tests/i18n-sheet-words.test.ts`. Modify `en/sheet.ts`, all complete locale tables, `src/components/xlsx/controlUi.ts:19-23`.

**Interfaces, produced:**

```ts
export type SheetLine = (t: T<typeof sheet>) => string
/** A notice as it is stored. `id` is the message key, with the reason added where one key serves several. */
export interface SheetNotice { id: string; line: SheetLine }
/** A bare string is English that waits for stage 3 (pivots, slicers, timelines). */
export type Announce = (notice: SheetNotice | string | null) => void
/** A refusal, by reason; ambiguous ranges also by their message. */
export function refusalNotice(refusal: OperationRefusal): SheetNotice
/** Any thrown value: by class and code, then by message, else the general line with the English detail. */
export function errorNotice(error: unknown, fallback: keyof typeof sheet): SheetNotice
export function failureNotice(result: Exclude<ControlResult, { snapshot: ControlSnapshot }>): SheetNotice
```

- [ ] **Step 1: Write the failing tests**

```ts
'every refusal reason gives today\'s English'            // one case per member of OperationRefusal
'every refusal reason gives a whole sentence in German'  // and never contains the raw reason
'a pivot refusal keeps its English detail in German'     // tier 2 until stage 3
'an unknown error shows the general line, then its English message, in German; only the message in English'
'each message matched by wording is thrown by the engine' // calls the real function for every entry, as tests/i18n-load.test.ts does for the main file
'a value that is not an error does not throw'            // undefined, a string, an object without message
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. The design adds a `text` id to each error; here the existing reasons and codes already identify nearly all of them, so nothing new crosses from the worker. Match codes first: `resource-limit`, `quota`, `stale-source`, `stale`, `cancelled`, `closed`, `incomplete`, `rate-limited`. Match wording only for `CANCEL_MESSAGES['query-timeout']` (id `sheet.timeout`; it reaches the viewer without its code), `rangeDetection.ts:861,887,915,928`, `textFilter.ts:78,85`, `datePredicates.ts:42`, `ConditionEditor.tsx:16,19` and `SortDialog.tsx:41,43`. Text keeps today's 256-character bound.
- [ ] **Step 4:** Run them. Expected: PASS. Commit: `feat(i18n): word sheet refusals and errors`.

### Task 3: Chart descriptions on pages and sheets

**Files:** Modify `src/charts/describe.ts`, `src/charts/paintables.ts:25,95,125-166`, `src/render/paint.ts:105`, `src/charts/index.ts`, `en/controls.ts`, all complete tables, `src/components/viewerControls.tsx`, `src/components/paged/PageCharts.tsx:26`, `src/components/xlsx/sheetCharts.tsx`. Test: `tests/charts-a11y.test.tsx`, `tests/i18n-charts.test.tsx`.

**Interfaces, produced:**

```ts
// describe.ts, no text import: the bounded values a description is made of
export interface ChartFacts { type?: ChartTypeId; stacked?: 'stacked' | 'percent'; title?: string; reason?: string; series: readonly { name: string; values?: readonly number[]; min?: number; max?: number }[]; seriesCount: number; categories: readonly string[]; categoryCount: number; truncated: boolean }
export function chartFacts(model: ChartModel): ChartFacts
// `values` holds at most 12 numbers, `series` 8, `categories` 12; every name is cut to today's 120 characters
// paintables.ts: `description` stays, in English. New, and made only when the viewer has `locale` or `messages`:
//   facts?: ChartFacts     more?: number   (how many charts a "not listed" note leaves out)
// viewerControls.tsx
export function chartText(t: T<typeof controls>, facts: ChartFacts): string
```

- [ ] **Step 1: Write the failing tests**

```ts
'chartText in English equals chartDescription'     // every chart in the corpus, and one model per type, grouping, reason and limit
'a German description has no English word except names from the file'
'a description stays within 1,024 characters in every language'
'without locale and messages a page asks for exactly today\'s memory, and lists the same charts at the limit'
'a page over its memory limit drops facts and descriptions together, and says so'
'a page prepared without a language, then given one, keeps its English descriptions, marked lang="en"'
'with a language, the page list has no lang="en" left, and chart names keep lang=""'
'every reason a chart can be refused for has a message or takes the general line'  // reads the constants in limits.ts, parse.ts, chartex/parse.ts
```

- [ ] **Step 2:** Run them. Expected: FAIL.
- [ ] **Step 3:** Implement. `chartDescription` keeps its own English, because an import of `controls` there would split the file (see "What was measured"); the first test keeps the two in step. Numbers use `f.num` outside English.
- [ ] **Step 4:** Pass the option from `src/render/paint.ts:105`. When facts are wanted, raise the `ask` in `paintables.ts` by the bound of `ChartFacts` and reconcile the exact bytes, as descriptions do.
- [ ] **Step 5:** Run them with `tests/charts-*.test.ts*`. Build: expected no new file named after `chartText`. Commit: `feat(i18n): describe charts in the reader's language`.

### Task 4: The sheet viewer's own notices

**Files:** Modify `InteractiveSheetDoc.tsx`, `ViewerStatus.tsx`, `sheetResize.tsx`, `formatPresentation.ts:59`, `src/components/remote/RemoteSheetView.tsx:99`, `en/sheet.ts`, all complete tables. Test: `tests/i18n-sheet.test.tsx`.

**Interfaces, produced:**

```ts
const announce: Announce   // replaces setAnnouncement everywhere it is passed down
export function statusQueryNotice(source, announcementId: string | undefined): { warnings: SheetNotice[]; announcement: SheetNotice | null }
// remoteChrome: textUnavailable: () => string, copyFailure(error): () => string, worded by RemoteSheetView as they render
```

`ViewerStatus` takes finished strings, worded by its parent as it renders. `queryNotice` is only ever the timeout, so `statusQueryNotice` gives it the id `sheet.timeout`, the same id `errorNotice` gives a search that timed out. `searchFailure` (`InteractiveSheetDoc.tsx:2247`) compares the same ids. The worker files do not change.

- [ ] **Step 1: Write the failing tests**

```ts
'a refused resize on screen follows a language change'
'a failed copy on screen follows a language change'        // local and streamed
'the same notice is announced once when the language changes back and forth'   // the live region's text changes once per switch
'a query timeout leads the line and is not repeated, in German'
'each resize outcome is a whole message for a column and for a row'
'a pivot notice, still a string, is announced as today'
'the search bar\'s note, count label and failure are in German and follow a language change'
'load, saved-values and font notices are in German'         // the first two through `documentNotices` and `errors`, as <OfficeFile> does
'zoom, copy and print in a narrow pane are in German'
'without a locale every notice reads as today'              // table of all announcements, taken from main before the change
```

- [ ] **Step 2:** Before changing code, record today's English for the last test by running it on `main` and saving the strings in the test. Then run all. Expected: the German ones FAIL.
- [ ] **Step 3:** Implement. Put the remaining pivot, slicer and timeline sentences in `WAITING_TEXT` and take the file off `WAITING`. The line shown when the macro panel cannot load (`InteractiveSheetDoc.tsx:420`) is `sheet.macrosFailed`.
- [ ] **Step 4:** Run them with `tests/xlsx-viewer-*.test.tsx`. Expected: PASS, with one change: `xlsx-viewer-capability.test.tsx:122` expects "Copy canceled." Commit: `feat(i18n): sheet notices follow the reader's language`.

### Task 5: Headers, tabs, Go To and the grid

**Files:** Modify `GridHeaders.tsx`, `GridSemantics.tsx`, `SheetTabs.tsx`, `SheetNavigator.tsx`, tables. Test: `tests/i18n-sheet.test.tsx`.

**Interfaces, produced:** `GridTransition.announcement: SheetNotice`; `columnRuleDescription(rule, t: T<typeof sheet>): string`.

- [ ] **Step 1: Write the failing tests:** in the marked language, `unmarked()` finds nothing in the headers, tabs, Go To box and column menu; `aria-description` keeps `1048576` and `16384` without separators; extending a selection by cells, columns and rows announces a whole German sentence; the grid and its cells carry no `lang`, and Japanese cell text is the same as without `locale`; sheet names in tabs carry `lang=""`.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. **Step 4:** Run with `tests/xlsx-viewer-a11y*.test.tsx`, `xlsx-viewer-navigation.test.tsx`, `xlsx-viewer-sheet-tabs.test.tsx` and `xlsx-merge-*.test.tsx`. Expected: PASS.
- [ ] **Step 5:** Commit: `feat(i18n): sheet headers, tabs and Go To`.

### Task 6: Sort and filter

**Files:** Modify `SortDialog.tsx`, `FilterDropdown.tsx`, `ConditionEditor.tsx`, `controlUi.ts`, `controlsClient.ts:184-191,265`, `viewerControlsClient.ts:298,400,552`, `streamControls.ts:230,311`, tables. Test: `tests/i18n-sheet-controls.test.tsx`.

**Interfaces, produced:** `ControlProgress.step: 'loading-values' | 'preparing' | 'searching' | 'sorting' | 'filtering' | 'applying'` beside the English `message`; `ControlProps.onNotice: Announce`.

- [ ] **Step 1: Write the failing tests:** nothing unmarked in either popup, in every filter method and with two conditions; every operator and date preset has a message; changing the language with the list open keeps ticks, search text, page, sort levels and focus; a bad date, number and wildcard shows a German sentence; values in the list carry `lang=""`.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. **Step 4:** Run with `tests/xlsx-viewer-{sort,filter}*.test.tsx`. Expected: PASS.
- [ ] **Step 5:** Commit: `feat(i18n): sort and filter`.

### Task 7: What a screen reader hears about conditional formats

The server and the worker load `cf/text.ts` for a cell's style, but neither calls its `describe`. Only the sheet viewer does (`InteractiveSheetDoc.tsx:330,4132`), so no facts cross to or from them.

**Files:** Modify `src/xlsx/cf/describe.ts`, `src/xlsx/cf/text.ts:24,200-222,274,343-356`, `src/xlsx/view/formatWorkspace.ts:33`, the callers that pass `locale` (`server/src/sheet/text-view.ts:121` among them), `formatPresentation.ts:9-24,66-97`, `InteractiveSheetDoc.tsx:325-333`, tables. Test: the `tests/xlsx-cf-*a11y*` files.

**Interfaces, produced:** `CfDescriptor = { key: string; facts: { kind: 'unavailable' } | { kind: 'formats'; parts: readonly ('number' | 'fill' | 'font' | 'border')[] } | { kind: 'visual'; bar?: number; scale?: number; icon?: { at: number; of: number } } }`, and `cfText(t, facts): string` in `sheetWords.ts`, capped at `CF_LIMITS.descriptorUnits` with today's fallbacks.

- [ ] **Step 1: Write the failing tests:** English equals today's wording for every key, except "Color scale"; `zh-TW` equals today's Traditional Chinese for every key; `zh-CN` is Simplified; the language follows `locale`, not the workbook; a bar and icon past the cap announce the bar only; the server's sheet text is byte-identical, and no file in `server/src` or `src/worker` calls `describe`.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement and delete `EN`, `ZH_TW` and the `locale` argument. Existing tests that pass `'zh-TW'` to `describeCfWin` move to `cfText`. "Colour scale" becomes "Color scale" in `xlsx-cf-formula-views.test.ts:481`, `xlsx-cf-paged-a11y.test.ts:353`, `xlsx-cf-scale-a11y.test.tsx:90-101` and `tests/browser/xlsx-cf.spec.ts:398-504`.
- [ ] **Step 4:** Run them, then `bun test server/test/text-served.test.ts` and `bun run typecheck:server`. Expected: PASS. Commit: `feat(i18n): word conditional formats in the interface`.

### Task 8: Painted notices and streamed sheets

**Files:** Modify `src/xlsx/view/renderViewport.ts:177-181,440-470`, `sheetTiles.ts:246,339,487,500`, `workerViewport.ts`, `streamControls.ts`, `streamWorkbook.ts`, `InteractiveSheetDoc.tsx:1982`, tables. Test: `tests/i18n-paint.test.tsx`, `tests/stream/i18n-sheet.test.tsx`.

**Interfaces, produced:** `SheetFrame.language?: string`. A cached tile records the language of a notice painted on it, and the invalidate at `sheetTiles.ts:264` also drops tiles whose recorded language differs. Detail and server tiles record none. A tile's `resourceNotice` is a code, worded in the status line. `renderViewport` option `words?: { loading: string; coarse: string; noLayout: string; failed: string }`; absent means today's English.

- [ ] **Step 1: Write the failing tests:** each painted notice is German with `words` and unchanged without; a tile of Japanese cells is drawn with the same fonts and calls as without `locale`; a language change repaints a waiting pane and a cached coarse tile, and leaves detail tiles in the cache; it asks the server for no tile; the server's painted tile is byte-identical; each refusal in `streamControls.ts` shows a German sentence; an unknown server refusal shows the general line and its detail; the author-hidden and text-off notices are marked with `lang`.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. Keep a translated notice within its box, as `notice()` does. Mark the internal messages in `workerViewport.ts` and `streamWorkbook.ts` as errors, so the finder skips them; show readers `errorNotice`.
- [ ] **Step 4:** Run with `bun test server/test` for the sheet tiles. Expected: PASS. Commit: `feat(i18n): painted sheet notices and streamed sheets`.

### Task 9: Layout in a browser

**Files:** Create `tests/browser/i18n-sheets.spec.ts`. Modify `tests/browser/stream-i18n.spec.ts`, `tests/browser/layout-faults.ts`.

- [ ] **Step 1:** Cover English, German and the marked language at 375x667 and 1280x800, on a page with a viewport tag, after checking that the language is really on screen: the sheet at rest, find with no match, the column menu, the filter list, two conditions, the sort dialog with three levels, a resize notice, and a streamed sheet.
- [ ] **Step 2:** Have `layoutFaults` list text shortened with "…" separately. Assert that the no-match line, refusals and buttons are never in that list, in all six complete languages. Stage 1 missed a shortened Japanese sentence this way.
- [ ] **Step 3:** Prove the check on a control: a button pushed outside the viewer must be reported.
- [ ] **Step 4:** Fix what it finds, by a shorter translation or by letting the line wrap. Commit: `test(i18n): sheet layouts in German and a longer language`.

### Task 10: Documentation, whole checks and review

- [ ] **Step 1:** `CHANGELOG.md`: what is translated, what stays English (pivots, slicers, timelines, slideshow, painted chart cards, and the macro run panel until Task 11), and the American spellings. Update the `locale` comment in `OfficeDoc.tsx`. Record decisions 1 and 4 in the design.
- [ ] **Step 2:** Run the full viewer suite (3 shards), the server suite (2 shards) and all six type checks. Read the counts, not the exit codes.
- [ ] **Step 3:** Run the golden images on this Mac. Expected: no image differs.
- [ ] **Step 4:** Run the existing browser specs for sheets, filter, pivots and streams, with `IV_HARNESS_PORT` and `OV_STREAM_PORT` on free ports. Compare every failure with `main`.
- [ ] **Step 5:** Use the `runtime-verify` skill in German, Japanese and Traditional Chinese, at desktop width and a true 375 px: every menu and dialog, a refused sort, resizing, copy, a large file, a chart that cannot be drawn, conditional formats, a streamed sheet, and a language switch with the filter list open. Expected: a clean console; scroll, selection, sort and filter unchanged.
- [ ] **Step 6:** Have the whole branch reviewed by codex, and fix what matters.
- [ ] **Step 7:** With the owner's go-ahead, push and open the pull request with the `evidence-pr` skill.

### Task 11: The macro run panel, in its own pull request

Work on `feature/i18n-stage2-macros`, after the first pull request is merged. It does not touch `InteractiveSheetDoc.tsx`, so stage 3 need not wait for it.

**Files:** Create `src/i18n/en/macroRun.ts`. Modify `MacroSheet.tsx`, `src/i18n/types.ts`, tables, `tests/helpers/interface-literals.ts`, `tests/helpers/i18n-samples.ts`, `tests/i18n-tables.test.ts`. Test: `tests/i18n-macro-run.test.tsx`.

- [ ] **Step 1: Write the failing tests:** nothing unmarked for each kind of chain (lookup, index, rounding, products, conditional, table, dependent) and for a Sub; status text follows a language change; a fault shows the general line and its code; **no button is enabled earlier or later than in English, and a run still needs its click**; module, procedure and sheet names carry `lang=""`; messages a macro displays are shown untouched.
- [ ] **Step 2:** Run. Expected: FAIL. **Step 3:** Implement. **Step 4:** Run with `tests/vba-*.test.tsx`. Expected: PASS, with one change: `vba-run-cancellation.test.tsx:94` expects "Canceled." and "Canceled after navigation."
- [ ] **Step 5:** Commit: `feat(i18n): the macro run panel`.
- [ ] **Step 6:** Make the reviewer sheets with `scripts/i18n-review.ts` and give the owner the `macroRun` rows. A language whose rows nobody fluent has read keeps this panel in English: leave its `macroRun` messages out of the table, and list the language in `tests/i18n-tables.test.ts` as waiting.
- [ ] **Step 7:** Add the panel to the browser layouts of Task 9, then repeat Task 10, Steps 2 to 7, for this change.

---

## Left for later

| Item | Where |
|---|---|
| Pivot, slicer and timeline text, and the notices about them | Stage 3 |
| Chart descriptions on a page opened without a language that is given one later: English until the file is opened again | Only if a host reports it |
| The slideshow | Stage 4 |
| Chart cards painted on the page | Not planned (decision 1) |
| Dates and numbers in cells, typed dates in filters | The cell stage |
| Notices painted by the server | The cell stage |
| The browser tests that already fail on `main` | Their own fix |
