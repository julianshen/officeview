# E15. Range statistics for reports

A button can post summary figures. A reviewed formula chain can use the same figures as inputs to a local VBA function. Keep host opt-in, explicit per-run confirmation, the single-use worker, atomic publication and reset. Nothing runs on open. This adds no server operation, file mutation or external access.

## Scope

Support [Average](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.average), [Min](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.min), [Max](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.max) and [Count](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.count) through WorksheetFunction or Application.WorksheetFunction in a Sub. In a formula use the unprefixed built-in names, case-insensitive. A same-named VBA function cannot replace a built-in. A chain still needs a real local VBA call.

Accept 1–30 direct rectangular references including single cells. Preserve existing scope rules for names, tables and other sheets. Reject holes, literals, nested calls and arithmetic as formula range arguments. Each rectangle can have a different shape. Visit arguments in order and cells in row-major order, counting repeated cells on every visit. The limit is 1,024 cells per range. Charge each visit and each range. Keep the shared chain caps of 32 calls, 128 formula cells and 2,048 operations.

## Values and failure behavior

- Include finite numbers and count zero. Skip blanks, Booleans and saved text including numeric strings. Seed both extrema from the first number. With no numbers return zero for MIN, MAX and COUNT. AVERAGE stops with division by zero. Only AVERAGE sums inputs. Overflow cancels the run.
- Refuse date-formatted cells, errors and unavailable inputs, including in COUNT. Recalculate formula precedents in chains using the existing numeric rules. Subs read current worksheet values after argument evaluation. All four methods return Double, including Count. Implicit narrowing to Long remains unsupported.
- Excel can convert text on entry. Refuse any string entered by a Sub in these ranges, even a label or empty string. A number or ClearContents replaces the string. Reset discards the overlay. A direct formula result remains a read-only result and carries no Sub-write flag.
- Deploy viewer and worker together. Protocol v4 requires a flag on editable text from previous runs. Reject earlier versions in both directions. Current-run writes use the worker's existing dirty state. Errors discard all staged changes and messages.

## Review and verification

Show the functions and ranges before the person confirms. Keep cross-sheet disclosure even if every remote value is skipped. Formula plans send only a position marker for skipped cells. Each marker must belong to one contiguous range consumed by a statistic. Preflight the entire stream before evaluating a formula. Reject any stray marker, including markers passed to arithmetic, another worksheet function or a VBA procedure. Never expose the skipped contents.

B24 posts a mean, minimum, maximum and count. F25 passes them to Report. Pin ordinary, negative, sparse and fractional workbooks for both, with a stale dependent and an untouched cell. Exercise rollback, malformed streams, mixed shapes, overlapping inputs, exact limits, unreachable branches, repeated runs and reset. The synthetic corpus now has 198 cases. Native Excel comparison remains open for sparse inputs, overlapping ranges, coercion of written text and rounding near a formula boundary.
