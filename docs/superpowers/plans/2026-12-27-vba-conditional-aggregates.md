# E10. Conditional totals and counts

A button posts regional totals and counts. A reviewed formula chain supplies the same results to a local VBA function. Both paths extend [E9](2026-12-27-vba-text-lookups.md) under the existing host opt-in and per-run confirmation. Execution stays in the isolated worker. A failed run publishes no changes or messages. Reset restores the saved view. File bytes and server policy are unchanged.

## Supported calculations

- `SUMIF(range, criterion[, sum_range])` sums the numeric range itself when the last argument is absent. `COUNTIF(range, criterion)` counts matching cells.
- `SUMIFS(sum_range, range, criterion, …)` and `COUNTIFS(range, criterion, …)` accept one to eight pairs. Every condition must match at the same position. Visit in row order, count each position once and return zero when none qualify.
- Require matching heights and widths and at most 1,024 cells per rectangle. Sum only finite numbers. Each criteria rectangle must be uniformly numeric or uniformly plain text. Validate all entries even if a previous condition excluded them. Reject blanks, errors, date-styled range cells, Booleans and mixed types.
- Numeric criteria use equality by default or an explicit `=`, `<>`, `<`, `>`, `<=` or `>=`. Accept finite decimal strings with up to 15 significant digits, including scientific notation. A quoted `"007"` compares with numeric 7. Never silently compare it with an identifier column.
- Text uses equality or inequality, ignoring ASCII case and preserving spaces. Require 1–255 printable ASCII characters without wildcard or escape characters. Refuse malformed operators and ambiguous criteria such as percentages, grouped numbers, currency, clock times and common date spellings. The guard is conservative and can exclude identifiers like `MAR5`.

## Boundaries

Procedures use `WorksheetFunction` or `Application.WorksheetFunction`. Bind range operands explicitly, including in untaken branches. Evaluate arguments in source order, then read the rectangles from the current view. A helper can write a value that the subsequent scan sees. Use `.Value2` for a scalar criterion from a cell. The result is a Long when it fits exactly, otherwise a Double.

For chains, show the functions, range addresses, text input cells, affected formula cells and any table or cross-sheet dependencies before confirmation. Use existing fixed ranges, numeric expressions, quoted criteria and single-cell text inputs. Reject text from formula caches. Only numbers reach a VBA function or a result cell. At least one local VBA call is required.

Protocol v3 adds operation 12 with a function index and argument count in source order. Deploy the viewer and worker together. An older worker refuses the unknown operation. Validate the entire plan before the first VBA call, including counts, argument roles, rectangle dimensions and types. Each packed range records its text count. Each aggregate shares the chain budget of 32 calls with lookups and VBA functions. The limits of 128 formula cells, 2,048 operations, 100,000 steps, 16 MiB and two seconds still apply. Charge all cell visits and text comparisons and release the exclusion mask after each operation.

## Verification

B19 and F20 add eight fixed workbooks covering ordinary payments, mixed case, credits and no matches. F20 subtracts paid amounts and adds one per unsettled record, so all four aggregates affect the answer. Check review, cancellation, stale dependents, untouched cells, reset and original bytes. Worker probes cover bad streams, shadowed names, rollback, shape and type errors, overflow and limits.

Native Excel comparison remains open, especially for locale-sensitive text, numeric-looking identifiers, grouping around range arguments and computed criteria such as `0.1+0.2` against a stored `0.3`.
