# E13. Order totals and weighted averages

Support one common pricing workflow through both confirmed Excel procedures and reviewed formula chains. Multiply each price by the corresponding quantity, total the line amounts, then divide by total quantity. Preserve host opt-in, confirmation on every run, one isolated worker per run and atomic publication to the view. The workbook bytes and server stripping policy stay unchanged.

## Inputs and results

- In procedures, follow [WorksheetFunction.SumProduct](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.sumproduct) with 2–30 range arguments. Also accept one range for WorksheetFunction.Sum. Both return Double. Allow the Application qualifier. Resolve the rectangles in argument order, then read their current cells, including earlier writes.
- For [SUMPRODUCT in formulas](https://support.microsoft.com/en-us/excel/functions/sumproduct-function) allow 1–30 rectangles. OfficeView uses the same upper bound as procedures. Ordinary SUM keeps its existing formula rules. Require a genuine local VBA function in the chain. Reserve SUMPRODUCT as a built-in for direct calls and chains.
- Use matching heights and widths and require finite numbers throughout. Preserve existing admission checks for names, tables and cross-sheet references. Reject arithmetic array expressions and refuse blanks, text, Booleans, errors and date-formatted cells in product ranges. Excel can treat non-numeric entries as zero. OfficeView declines those inputs.
- Traverse positions in row-major order. Multiply factors in argument order and check each intermediate product and running sum for overflow. Inspect every factor even after a zero. A zero divisor cancels the entire run, including earlier staged messages and writes. Chain formulas retain the existing 15-significant-digit normalization at cell boundaries.

## Limits and review

Protocol v3 appends operation 15 with an unsigned argument count. Emit one packed rectangle per argument. Validate the full stream, including arity, numeric tags and shape, before any VBA runs. Deploy the viewer and worker together. An older worker rejects the new operation.

Charge each factor and addition to the shared work budget. Each rectangle holds up to 1,024 cells. A chain allows 128 formulas, 32 calls and 2,048 operations. Each SUMPRODUCT consumes one call. Two equal vectors feeding a single VBA function through SUMPRODUCT take 2n + 4 operations, allowing 1,022 pairs. Extra operations such as summing weights reduce that limit. The review names each SUMPRODUCT formula cell and lists its input ranges before confirmation.

## Verification

B22 posts the total and weighted average to C2 and D2. F23 recalculates both and calls Settle in E2. Expected results were fixed before running the worker.

| Case | Total | Weighted average | Settle |
| --- | ---: | ---: | ---: |
| Ordinary | 440 | 44 | 484 |
| Fractional prices | 54 | 5.4 | 59.4 |
| Credits | 20 | 5 | 25 |
| Individual zero weights | 238 | 59.5 | 297.5 |

Verify untouched neighbors, stale dependents, consent, reset and unchanged original bytes. Check mismatched shapes, malformed streams, zero total weight, invalid cells at zero weight, overflow, helper writes, budget boundaries and rollback. Native Excel comparison remains open, especially floating-point accumulation order and rounding for fractional weights.
