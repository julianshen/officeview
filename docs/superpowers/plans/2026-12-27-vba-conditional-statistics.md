# E11. Conditional averages, minimums and maximums

Extend [E10](2026-12-27-vba-conditional-aggregates.md) in the same isolated worker. A confirmed button posts regional payment statistics. A reviewed formula chain feeds four statistics to a local VBA function. Both require host opt-in and explicit confirmation. No automatic execution, external actions, server changes or edits to source bytes.

## Semantics

- `AVERAGEIF(range, criterion[, average_range])` uses the matching cells themselves when the last argument is omitted. `AVERAGEIFS`, `MINIFS` and `MAXIFS` take a numeric value range followed by one to eight pairs of range and criterion.
- Use E10 comparisons, matching shapes and uniform types. Read and validate every element, including excluded rows. A matching zero contributes to the denominator. Add in row order and refuse an overflowing sum. With no matches, [AVERAGEIF](https://support.microsoft.com/en-us/excel/functions/averageif-function) and [AVERAGEIFS](https://support.microsoft.com/en-us/excel/functions/averageifs-function) fail with division by zero. Abort the whole run, including earlier edits and messages.
- Seed extrema from the first matching value so positive minima and negative maxima are preserved. With no matches, [MINIFS](https://support.microsoft.com/en-us/excel/functions/minifs-function) and [MAXIFS](https://support.microsoft.com/en-us/excel/functions/maxifs-function) return zero.
- Keep the existing limits, including 1,024 cells per rectangle and 32 combined calls in a chain. Procedures return whole results in the Long range as Long and other results as Double. This can affect overflow in later arithmetic. Reviewed chains still round only at formula cell boundaries.

## Entry points and review

Use `WorksheetFunction` or `Application.WorksheetFunction` in procedures. In formulas, accept the four ordinary spellings and the saved forms `_xlfn.MINIFS` and `_xlfn.MAXIFS`. Keep other prefixed functions unsupported. Reserve the built-in spellings in the direct formula action too. A chain still needs a genuine local VBA call. List the functions, input ranges, text criteria cells and outputs before confirmation, including the empty-average behavior.

Append kinds 4–7 to protocol v3 operation 12, preserving E10 indices. The planner, procedure binder and worker share argument roles. Validate every chain operation ahead of evaluation. Older workers refuse the new indices. Deploy both artifacts together.

## Verification

B20 and F21 cover ordinary payments, case-insensitive keys, credits and zero amounts. F21 adds the regional average, the positive paid average and the difference between the regional maximum and paid minimum. The expected outputs are 200, 55, 87.5 and 25. Pin workbook bytes, unchanged neighbors, stale dependents, reset and cancellation. Check empty matches, sign extremes, invalid shapes and types, excluded values, overflow, limits and rollback in the isolated worker.

Native Excel comparison remains open, including decimal accumulation, subsequent arithmetic on whole results and locale-dependent criteria. These synthetic cases do not establish the held-out compatibility target.
