# V1. Excel worksheet comparisons for the macro worker

This is the historical V1 report. Its results and reproduction instructions apply to commit `5c842c86`. See [V2](V2.md) and [the current replay](v2.json) for the corrected arithmetic, December baseline and exit rules.

**Excel for Mac 16.118.1 and OfficeView matched exactly on 40 of 44 worksheet formulas.** Three calculations differed and one saved value differed beyond 15 significant digits. Four additional probes compare different date APIs. All 48 OfficeView results reproduced the frozen worker expectations. No VBA ran in Excel.

## Fresh results

The [December capture](fresh.json) contains every raw result. These are the four worksheet differences.

| Cell | Formula | Excel | OfficeView | Classification |
| --- | --- | ---: | ---: | --- |
| J16 | `(0.1+0.2)-0.3` | 0 | 5.55111512312578e-17 | mismatch |
| J22 | `ROUNDUP(0.1+0.2,1)` | 0.3 | 0.4 | mismatch |
| J23 | `ROUNDDOWN(4.35*100,0)` | 435 | 434 | mismatch |
| J24 | `ROUND(1.005,2)+ROUND(2.675,2)` using A24 and B24 | 3.6900000000000004 | 3.69 | precision-only |

Excel saved `0.1+0.2` in I1 as 0.30000000000000004. Both engines returned zero for `I1-0.3` in J15. Only Excel returned zero for the same subtraction within J16. OfficeView rounds I1 to 0.3 at the formula boundary. The matching J15 results therefore do not establish the same precision rule. J16 also contradicts the native example in `src/xlsx/formula/evaluator.ts` and the current expectation in `tests/xlsx-formula-stageA.test.ts`. The directional rounding differences change the result by a tenth and a whole unit. Keep the strict comparison and the original worker expectations while investigating these cases.

Three date analogues agreed on leap day, month-end and year-end. Excel's worksheet `DATE(1900,2,29)` produced serial 60 for its fictitious leap day. The worker's `DateSerial(1900,2,29)` rolled over to March 1, serial 61. The report labels this pair `api-difference`. These comparisons do not establish native VBA behavior.

## Evidence

The capture used the generated `probeBook('excel')` workbook at commit `6d42abf4`. Excel opened the uncached, formula-only file through Finder and saved it through the desktop UI. The AppleScript launcher remained unverified because Launch Services returned -10827. The same `report` reader used by the CLI validated the saved file against the generated inputs, all formulas and the Z1 sentinel (42). An independent XML check confirmed each of the 48 labels, formulas and cached values. The JSON records SHA-256 digests of the generated and saved workbooks. The saved workbook stays local. The Excel version comes from the installed application bundle.

The [archive replay](replay.json) uses the same 48 observations from network-disconnected Chromium. Nine worksheet controls and two date analogues had historical Excel 16.106.1 results. All eleven Excel values agree across captures. The other 37 rows remain null in the archive replay only.

The worker build uses the production audit, the normal dispatch gate and a separate confirmed click per case in Chromium. Each reviewed calculation passes the worksheet result through an identity function. The harness requires the worksheet and identity results to agree. The four date analogues use isolated pure functions.

The [October capture](../../excel-formulas/2026-10-10/REPORT.md) supplies the [saved native values](../../excel-formulas/2026-10-10/native-replay.json). The comparison checks that JSON file's SHA-256, the formulas and reference rows. It uses the native column only. The workbook digest is historical metadata from the capture. The original Excel file was unavailable for independent hashing. The shared four rows are (1,10), (2,20), (2,30) and (3,40). TRANSPOSE and SORT in the archive establish their values and order.

## Reproduce

With Bun, Node and Playwright Chromium installed, run from the repository root.

```sh
bun install --frozen-lockfile
bun run test:macros:native
```

The default command starts the browser and reads the archive. Use the following command on a Mac with an unlocked graphical session, Excel installed, automation permission and no open workbooks to compare against a fresh Excel calculation.

```sh
bun run test:macros:native --excel
```

Only the fresh mode asks Excel to open a newly generated, temporary, formula-only .xlsx. It verifies workbook identity, requires a recalculated sentinel and reads saved caches with formula evaluation disabled. Changed inputs, missing cells, missing caches, invalid numbers or changed formulas fail the run. The host may leave Excel running. If it cannot confirm safe cleanup, the error identifies the retained temporary workbook.

To separate browser and Excel machines, run `node scripts/test-vba-native.mjs > worker.log` on the browser machine, then `bun run test:macros:native --excel --observations worker.log` on the Mac with the same checkout. The Mac rebuilds the worker and checks its SHA-256 against the log before starting Excel. Use only logs from your own trusted build. Digests identify the inputs and executable but do not authenticate logs.

The report keeps raw numbers. The fresh results above would produce a nonzero CLI exit by design. Any unexpected difference, even one that disappears at 15 significant digits, exits nonzero. An unavailable native run fails explicitly. The default archive comparison leaves unobserved values null. Unit tests use fabricated caches only to check the reader and never record them as Excel results.
