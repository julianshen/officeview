# Large-open speed, Part A: validation

Spec: `docs/superpowers/specs/2026-11-28-large-open-speed-design.md`, Part A. Task 3 adds the measurements; Task 1 wrote
the section below.

## A1b: open-time refusals

Question: a tiles XLSX open today runs `detectAndParse(projected.pkg)` (the engine-values parse) and then
`parseXlsx(projected.pkg, { valuePolicy: 'cached' })` (`savedParse`, F1). Part A drops the first. Which refusals does
the engine parse raise that the cached parse does not, so that dropping it could turn a refused open into an opened one?

Method: read `parseXlsx` and `detectAndParse`, list each throw site the engine path owns, and either find the input that
fires it or show it cannot. The cases are in `server/test/sheet-open-cached-equivalence.test.ts` (describe
`A1b: open-time refusals stay at open (tiles mode)`). Every case opens through
`new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })`, under both policies, and pins the open's result
as of this commit (base `0487d0d6` plus the spec and plan commits), so the same cases run unchanged against the swap.

What the cached parse already guarantees: the tiles open runs it today on the same package, so any throw that is
specific to the cached branch is already an open refusal. Only throws that the engine path alone owns can be lost.

What differs between the two parses of `parseXlsx` (src/xlsx/parse.ts, `valuePolicy`):

| Branch | Engine | Cached |
| --- | --- | --- |
| formulas | `evaluateWorkbookFormulas(doc, ...)` | `markSavedValuesOnly(doc)` |
| chart fill `available` callback | every cell counts | an uncached formula cell does not |
| `resolveWorkbookSparklines(..., { cached })` | `false` | `true` |

`fillWorkbookCharts` runs inside a `try/catch` in both. `settleChartFallbacks` and the rest of `parseXlsx` are shared
code. `resolveWorkbookSparklines` has no `throw` site (`src/xlsx/sparklines`).

| # | Throw site (engine-only) | Can it fire on admitted input? | Kept or proved |
| --- | --- | --- | --- |
| 1 | `evaluateWorkbookFormulas` (src/xlsx/formula/workbook.ts): an unexpected exception from a formula function or the scheduler. `evaluateWorkbookFormulasInternal` rethrows anything that is not one of its own control-flow signals (`SpillSuspension`, `UnavailableIterationSeed`, `PendingDependency`) | No input was found. The battery tried nested parentheses 100000 deep, a self reference, unbounded LAMBDA recursion, a 1048576 x 16384 SEQUENCE, a full-sheet SUM, a 1500 x 1500 MMULT, a one-gigabyte REPT and a 50000-link dependency chain: every one opens, under both policies (parse errors and limits become error values or `#NAME?`). The load-time caps `maxArrayCells`, `maxArraySide` and `maxMaterializedCells` are not passed by `detectAndParse`. Not provable in general: a future evaluator defect is exactly this row | proved (as far as a battery can): `formulas that stress the evaluator open (no engine-only throw is reachable)`, seven cases and the chain. After Task 2 the cached parse never evaluates, so these keep opening |
| 2 | `fillWorkbookCharts` (chart fill, engine `available` rule) | No: wrapped in `try { ... } catch { /* charts keep their placeholder state */ }` in both policies | kept: the same `try/catch` |
| 3 | `settleChartFallbacks` | Shared code and no value-dependent throw site | kept: same call in both |
| 4 | `resolveWorkbookSparklines` | No `throw` site in `src/xlsx/sparklines` | kept: same call, a different flag |
| 5 | `detectAndParse`, content-type byte cap (`boundedText(CT_NAME, 4 MiB)`, `ImportRefusal 'resource-limit'`) | No: `admit` reads the same part under a 1 MiB cap first and refuses `unsupported-format` | kept: `admit` (proved: `over the 1 MiB admission cap`) |
| 6 | `detectAndParse`, `parseXml(ctSource)` of the content types | No: `admit` parses them with `readTree` first. Malformed, DOCTYPE and trailing-content inputs are refused there | kept: `admit` (proved: `malformed (unclosed root)`, `a DOCTYPE with an entity`, `trailing content after the root`) |
| 7 | `detectAndParse`, the format dispatch by content-type text. It looks at the whole content-types part, not at the workbook's own entry | Yes. An admitted XLSX can carry another Override that names `wordprocessingml.document.main`; `detectAndParse` then calls `parseDocx` and never the xlsx parser (Review Focus 3) | proved: `no word/document.xml` (today: `Error`, "word/document.xml missing — not a valid docx?") and `with a word/document.xml` (today: `TypeError`, "undefined is not an object (evaluating 'xlsx.sheets.map')", an accident of the cast in `open`). Both must still be refused at open after Task 2; the second needs a decision, see below |
| 8 | `detectAndParse`, a presentation Override beside the workbook's | It is ignored: the xlsx check precedes the pptx check | proved: `a presentation main part named beside the workbook's is ignored` (opens) |
| 9 | `detectAndParse` fallthrough: `Unrecognized office file`, the OpenDocument refusals | No: `admit` requires `xl/workbook.xml` and its Override for an XLSX | kept: `admit` |

Reading of row 7 for Task 2. The swap `detectAndParse(projected.pkg, (p) => parseXlsx(p, { valuePolicy: 'cached' }))`
keeps the dispatch, so both rejections hold if `open` still goes through `detectAndParse`. The second case's message
comes from `xlsx.sheets.map` in `open` and is the only pinned message that is not a deliberate refusal; if Task 2
changes where that read happens, the test fails and the new refusal must be chosen, not discovered.

### A1: names and specs of the two parses

`sheet-open-cached-equivalence.test.ts`, `A1`: 33 corpus XLSX and 53 sheet fixtures (every zero-argument builder in
`sheet-fixtures.ts` except `oneMillionSort`, plus the parameterised builders at their tests' arguments), under
`visible-only` and `full`. 167 (file, policy) pairs are compared over 209 sheets: sheet names and
`sheets.map(staticSheetSpec)` are equal in every one. No file is refused by one parse and not the other. Not compared,
because admission or projection refuses them before either parse runs (the host refuses them `unsupported-format`
in both modes): `corpus/poi-59021.xlsx` and `corpus/poi-59746_NoRowNums.xlsx` (not admitted), and
`corpus/lo-calc-PivotTableFormatsSubTotals.xlsx` under `visible-only` (projection: unowned hidden definedName).
