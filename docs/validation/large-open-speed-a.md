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

## A measurement: the tiles open without the engine parse

Question: how much does Part A (head `1e19c886`) take off a tiles open of the million-row fixture, against the base
`0487d0d6`? Spec, "Measurement".

### Setup

- Fixture: `oneMillionSort()`, 7,970,544 bytes, generated once and used for every run (the same file as Stage 4c).
- macOS: darwin-arm64, Bun 1.4.5, 14 cores.
- Container: OrbStack, ubuntu 24.04, aarch64, 14 vCPU, Bun 1.4.5, node-canvas libraries, run with `--privileged --init` as
  a non-root user, `bun install --frozen-lockfile` in a copy of the head and of the base (4c's recipe). It is arm64; CI is
  x86_64 `ubuntu-latest`.
- Base: a detached worktree at `0487d0d6`. Head: this branch. Each of 3 runs is a fresh process; runs were interleaved
  base, head, base, head, one at a time. Medians are reported (the three values are in the raw lines below).
- Three modes, all `sheetMode: 'tiles'`:
  - `phases`: the steps of `DocumentHost.open` by hand (`admit`, `OfficePackage.load`, `projectPackage`, the parses). At
    the base this is the engine parse (`detectAndParse`) then the cached parse. At the head the open runs one parse, so
    `phases` runs the cached parse alone.
  - `host`: a whole `new DocumentHost().open(name, bytes, policy, { sheetMode: 'tiles' })` in-process. At the head the
    script asserts `host.engineParses === 0` afterwards (it passed in all 12 runs); at the base the field does not exist.
    After the timing it runs `Bun.gc(true)` twice and reads `process.memoryUsage().heapUsed`.
  - `pool`: a whole `Pool.open` (one worker), timed only; no `engineParses` assertion there (the worker's host is out of
    process).
- The load on the Mac was not zero: another session's `tsc --noEmit` and a busy Preview.app were running. Timings
  there are noisier than the container's.

### macOS, median of 3, ms

| | admit | load | project | engine parse | cached parse | total |
| --- | --- | --- | --- | --- | --- | --- |
| base, visible-only | 2 | 4 | 11077 | 8179 | 2313 | 21307 |
| head, visible-only | 2 | 5 | 11025 | gone | 7938 | 18976 |
| base, full | 2 | 5 | 0 | 5071 | 1241 | 6319 |
| head, full | 3 | 5 | 0 | gone | 5026 | 5033 |

| whole open | base | head | change |
| --- | --- | --- | --- |
| `DocumentHost.open`, visible-only | 21988 | 19118 | -2870 |
| `DocumentHost.open`, full | 7037 | 5483 | -1554 |
| `Pool.open`, visible-only | 19293 | 17170 | -2123 |
| `Pool.open`, full | 7209 | 5981 | -1228 |

### Container (ubuntu 24.04 arm64, Bun 1.4.5), median of 3, ms

| | admit | load | project | engine parse | cached parse | total |
| --- | --- | --- | --- | --- | --- | --- |
| base, visible-only | 3 | 5 | 13662 | 9259 | 2277 | 25925 |
| head, visible-only | 3 | 5 | 13007 | gone | 7615 | 20287 |
| base, full | 3 | 5 | 0 | 6083 | 1485 | 7575 |
| head, full | 3 | 4 | 0 | gone | 5886 | 5894 |

| whole open | base | head | change |
| --- | --- | --- | --- |
| `DocumentHost.open`, visible-only | 23661 | 20866 | -2795 |
| `DocumentHost.open`, full | 8143 | 6446 | -1697 |
| `Pool.open`, visible-only | 23220 | 24297 | +1077 |
| `Pool.open`, full | 8622 | 6875 | -1747 |

Raw per-run values (base / head, ms):

- Container `DocumentHost.open`, visible-only: 21351, 23661, 25822 / 20108, 20866, 22645.
- Container `Pool.open`, visible-only: 23844, 23220, 22859 / 23701, 24297, 24310.
- Container `Pool.open`, full: 8622, 8203, 8704 / 6875, 7030, 6759.
- macOS `DocumentHost.open`, visible-only: 21988, 19283, 22042 / 22189, 16917, 19118.
- macOS `Pool.open`, visible-only: 19293, 20324, 19196 / 16698, 17989, 17170.

### Retained heap after a tiles open (`heapUsed` after two forced GCs, `host` mode)

| | base | head |
| --- | --- | --- |
| macOS, visible-only | 1428 MB | 602 MB |
| macOS, full | 1086 MB | 594 MB |
| container, visible-only | 1423 MB | 600 MB |
| container, full | 1081 MB | 592 MB |

Every run of a case gave the same figure to the MB. Fix round 1 of Task 2 (the retained projected package drops its read
cache) accounts for most of the visible-only head figure: before it, the head retained 928 MB (a macOS run of the same
open). That is the 1420 MB at base against 602 MB at head recorded in `task-2-report.md`; these runs reproduce it.

### Reading

1. The engine-parse phase is gone from the tiles open and `host.engineParses` is 0 after every head open (12 of 12).
   That proof is the in-process host's; `Pool.open` was only timed.
2. **The gain is 1.2 to 2.9 s per open, not the roughly 7 s the brief expected.** The engine parse used to cost 5.1 s
   (full) and 8.2 s (visible-only) on the Mac, but the cached parse that now runs alone is not the cheap 1.2 s / 2.3 s
   it was after it. Alone, it takes 5.0 s (full) and 7.9 s (visible-only), about as long as the engine parse it replaced.
   The same holds in the container (5.9 s and 7.6 s). Measured sequence: with the engine parse first, the cached parse
   took 1.2 s; without it, 5.0 s. That is consistent with the engine parse having done the shared work (reading and
   decoding the big sheet's XML through the package's read cache) that the cached parse then reused, and the saving being
   only the engine parse's non-shared part (formula evaluation and the engine-only fill). I did not profile the head's
   cached parse to confirm which step carries the 5 s; that is for B.
3. The projection (`projectPackage`, 11.0 s on the Mac and 13.0 s in the container under visible-only) is now the largest
   single phase, and the cold cached parse is next. Both are B's targets.
4. The container `Pool.open`, visible-only shows no gain: 24.3 s at head against 23.2 s at base (three runs each, head
   23.7 to 24.3, base 22.9 to 23.8). The in-process host in the same container shows -2.8 s, and the Mac's pool shows
   -2.1 s. I do not have an explanation for the container pool figure and did not look for one; it is reported as
   measured. Treat the visible-only container pool result as "no improvement observed", not as a regression, since the
   spread of the in-process runs (21.4 to 25.8 s at base) is as large as the difference.
5. Retained heap after the open falls by 2.4 times under visible-only (1423 to 600 MB in the container) and 1.8 times
   under full, because the engine parse is no longer retained and the projected package keeps its archive, not its cache.

### CI estimate (container to the CI runner, x 2.3)

4c measured CI as 2.0 to 2.9 times slower than this container (median about 2.3). Applying 2.3 to the container figures,
as an estimate and not a measurement:

| visible-only | container | CI estimate | against the 30 s pool `openDeadlineMs` |
| --- | --- | --- | --- |
| `DocumentHost.open`, base | 23.7 s | 54 s | over |
| `DocumentHost.open`, head | 20.9 s | 48 s | over |
| `Pool.open`, base | 23.2 s | 53 s | over |
| `Pool.open`, head | 24.3 s | 56 s | over |

| full | container | CI estimate |
| --- | --- | --- |
| `Pool.open`, base | 8.6 s | 20 s |
| `Pool.open`, head | 6.9 s | 16 s |

At a ratio of 2.0 to 2.9 the head's visible-only host open is 42 to 61 s. Part A does not bring the million-row
visible-only open under the 30 s deadline, in the container or on the estimated CI runner.

### Where this leaves the target

The spec's target is at most 12 s for the visible-only open in the container. After A the container takes 20.9 s
(`DocumentHost.open`) or 24.3 s (`Pool.open`). **Part A alone is not expected to reach the target and does not**: the gap
is about 9 s on the host figure. B follows (the projection, 13.0 s, and the cold cached parse, 7.6 s are the two largest
phases left). No deadline was changed.
