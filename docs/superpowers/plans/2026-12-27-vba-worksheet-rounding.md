# E14. Worksheet rounding for invoices

A confirmed Excel button can round a line amount before posting it. A reviewed chain can round a calculated amount before passing it to a local pricing function. Preserve host opt-in, an explicit confirmation per run, the dedicated single-use worker and atomic view-only publication. No new workbook access, external effects, automatic calculation or server behavior.

## Accepted calls

Use WorksheetFunction or Application.WorksheetFunction in a Sub. Use the plain function names in a reviewed formula. Treat names case-insensitively. Both arguments are required scalar numeric expressions. Evaluate the amount first and the places second. Procedures accept Long, Double or a Currency amount that can round-trip through Double, and Long or Double for places. Formula chains keep ordinary numeric cell rules, including date serials. Require an integer number of places from −15 through 15. Reject fractional places and excess precision without coercion or partial changes.

- [Round](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.round) selects the nearest value and rounds ties away from zero.
- [RoundUp](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.roundup) rounds away from zero.
- [RoundDown](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.rounddown) rounds toward zero.

Return a Double. Negative places affect whole-number positions. Exact multiples stay unchanged. Keep [VBA Round](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/round-function) on the [D2 Currency path](2026-12-25-vba-currency.md) with ties to even. Block direct dispatch of formula built-ins to same-named VBA functions. Formula chains still require at least one genuine VBA call.

## Worker and review

As of V2, first round the finite amount to 15 significant digits, check for overflow and use the shortest decimal form of that result. Split the exponent and decimal digits, then inspect the discarded digits and increment the retained integer when required. Tiny values never require a large power or a padded string. Charge the operation and retain the normal 15-significant-digit boundary between completed formula cells.

Protocol v3 introduced operation 16 with one unsigned mode word (0 nearest, 1 away, 2 toward zero). Check mode, stack depth and scalar tags throughout the plan before evaluating the first UDF. Validate computed places at execution. Each rounding call consumes one of the 32 shared calls. The review lists each rounding rule with its formula addresses. Deploy the viewer and worker together. Older workers reject the new operation.

## Verification

B23 writes the three results to C2:E2. F24 feeds those cells to Invoice, which adds the first two and subtracts the third as Currency. Expected results were fixed before worker execution.

| Amount | Places | ROUND | ROUNDUP | ROUNDDOWN | Invoice |
| ---: | ---: | ---: | ---: | ---: | ---: |
| 12.345 | 2 | 12.35 | 12.35 | 12.34 | 12.36 |
| −12.341 | 2 | −12.34 | −12.35 | −12.34 | −12.35 |
| 125 | −1 | 130 | 130 | 120 | 140 |
| 0 | 2 | 0 | 0 | 0 | 0 |

Check nested expressions, signed ties, carries, exact multiples, extreme exponents, invalid types, malformed streams, calls across helpers, overflow and rollback. Verify stale dependents, untouched neighbors, cancellation, reset and original bytes.

[V2](../../../validation/vba-native/2026-12-27/V2.md) compares worksheet formulas with Excel for Mac 16.118.1. The worker now returns 0.3 for ROUNDUP(0.1+0.2,1) and 435 for ROUNDDOWN(4.35*100,0). Protocol v5 also distinguishes final ungrouped addition and subtraction. Native VBA procedure calls and general cross-cell precision remain open.
