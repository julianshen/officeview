# V1. Excel worksheet comparisons for the macro worker

The current OfficeView worker reproduced all 48 frozen OfficeView expectations. **Nine worksheet formulas matched Excel for Mac 16.106.1 exactly.** There are two additional comparisons across different date APIs. Another 37 cases have no Excel result yet. These counts describe selected controls only.

| Evidence | Cases | Observed outcome |
| --- | ---: | --- |
| Same worksheet calculation | 9 | SUM, AVERAGE, COUNT, SUMIF, COUNTIFS, XLOOKUP, MATCH, INDEX and SUMPRODUCT matched the saved Excel values |
| Date analogues | 2 | The 2024 leap day agreed. Excel DATE and the worker's VBA DateSerial differ on the fictitious 1900 leap day |
| Pending fresh Excel capture | 37 | All passed the worker baseline. Rounding, sparse inputs, directional lookup cases, date arithmetic and the other new probes still require Excel results |

In Excel's 1900 system, the recorded result of `DATE(1900,2,29)` is 60. The worker evaluates `DateSerial(1900,2,29)` using Gregorian rollover and returns March 1, serial 61. V1 records this specific pair as `api-difference`. The second comparison uses Excel DATEVALUE and the worker's DateSerial for February 29, 2024. Both return 45351. Neither observation establishes native VBA behavior.

The most useful pending rounding probes are `ROUNDUP(0.1+0.2,1)` and `ROUNDDOWN(4.35*100,0)`. The worker returns 0.4 and 434 respectively. The same-cell and two-cell subtraction probes separately exercise the 15-digit formula boundary. Keep these expectations fixed until native evidence supports a change.

## Evidence

[Observed results](replay.json) include the browser version, worker digest, probe sources digest and generated workbook digest. The worker build uses the production audit, the normal dispatch gate and a separate confirmed click per case in Chromium. Each reviewed calculation passes the worksheet result through an identity function. The harness requires the worksheet and identity results to agree. The four date analogues use isolated pure functions.

The [October capture](../../excel-formulas/2026-10-10/REPORT.md) supplies the [saved native values](../../excel-formulas/2026-10-10/native-replay.json). The comparison checks that JSON file's SHA-256, the formulas and reference rows. It uses the native column only. The workbook digest is historical metadata from the capture. The original Excel file was unavailable for independent hashing. The shared four rows are (1,10), (2,20), (2,30) and (3,40). TRANSPOSE and SORT in the archive establish their values and order.

A fresh capture with Excel 16.118.1 could not start on this Mac. Launch Services returned -10827 even with the full application path. The result file contains no estimates for unobserved Excel outputs. The isolated browser run completed in a network-disconnected Linux container. No VBA ran in Excel.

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

The report keeps raw numbers. Any unexpected difference, even one that disappears at 15 significant digits, exits nonzero. An unavailable native run fails explicitly. The default archive comparison leaves unobserved values null. Unit tests use fabricated caches only to check the reader and never record them as Excel results.
