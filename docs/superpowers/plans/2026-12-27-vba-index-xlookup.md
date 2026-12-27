# E12. Price and discount lookups

Extend the [E9 exact lookup rules](2026-12-27-vba-text-lookups.md) for confirmed procedures and reviewed formula chains. A button retrieves a price and an optional discount. A chain computes those two values and passes them to a local VBA pricing function. Both paths use the same isolated worker with host opt-in and explicit confirmation. No changes to server stripping, automatic execution policy, external access or file bytes.

## Scalar results

- [INDEX](https://support.microsoft.com/en-us/excel/functions/index-function) reads a numeric rectangle. Evaluate the row and optional column as numeric expressions, including nested MATCH calls. Require positive integral one-based coordinates. Omit the column only for a single-column range. Refuse zero, fractional or out-of-bounds positions, reference results, whole rows or columns and multiple areas.
- [XLOOKUP](https://support.microsoft.com/en-us/excel/functions/xlookup-function) accepts a numeric or printable ASCII key, one uniform key vector and a numeric return vector of identical shape. Accept horizontal and vertical vectors, leftward lookups and the first exact match. Text comparisons ignore ASCII case and preserve spaces and leading zeros. Keep E9 restrictions on wildcards, errors and date-formatted range cells.
- A miss fails the run unless the fourth argument is a numeric literal. Zero is a valid fallback and a valid result. Accept explicit exact mode 0 and forward search 1 after the fallback. No omitted argument holes, dynamic fallback expressions, approximate or reverse search, spills or text results. Validate all cells even on a miss or an early match.
- Use `WorksheetFunction` or `Application.WorksheetFunction` in procedures. Evaluate operands in order, then read current cells. In chains accept the saved `_xlfn.XLOOKUP` spelling as well. Preserve review of formula targets, sheets, ranges, tables and text key cells. Identify INDEX and explain each XLOOKUP miss policy at its formula address. Failure discards the entire run.

## Worker contract

Protocol v3 appends operation 13 (INDEX, arity 2 or 3) and 14 (XLOOKUP, null or numeric fallback). Pack the rectangle before the position operands. Pack the key before the search and result vectors. The validation pass checks tags, arity, dimensions, homogeneous key and result types, and fallback representation before executing any VBA. Dynamic positions are checked before calculating offsets. All searches and cell inspections charge the shared work budget.

A chain must still include a genuine local VBA call. The caps remain 1,024 cells per rectangle, 2,048 operations, 32 calls and 128 formula cells. Two packed vectors with a literal key and one VBA call cost 2n + 5 operations, allowing 1,021 pairs. Deploy viewer and worker together. Earlier workers refuse the new operations.

## Verification

B21 and F22 each cover ordinary prices, case-insensitive duplicate keys, leading zeros, credits and a product outside the discount list. Look up prices in B and discounts in A using keys from C. Expected final prices are 24.5, 90, 10, -4 and 40. Verify stale dependents, untouched neighbors, cancellation, reset and original bytes. Exercise malformed plans, helper calls, earlier edits, invalid cells after a hit, range and operation limits and rollback in the isolated worker.

Native Excel comparison remains open, including whole-number result typing, text conversion in General cells, grouped arguments and floating-point key equality.
