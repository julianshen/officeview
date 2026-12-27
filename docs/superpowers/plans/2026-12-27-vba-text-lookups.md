# E9. Exact text keys for product and order lookups

This extends [E8](2026-12-27-vba-search-and-lookups.md) in the same sandbox. A button finds the position and price of a product. A reviewed formula chain feeds those two numbers to a local award function. The host still opts in, each action needs its own confirmation and a failed action publishes no edits or messages. File bytes and the server policy are unchanged.

## Matching rules

- Compare stored values. A text key and every searched cell must contain 1–255 printable ASCII characters without wildcard or escape characters (`*`, `?`, `~`). Fold ASCII case, preserve spaces and leading zeros and take the first hit. A numeric key keeps the E8 numeric rules. Never coerce between numbers and identifiers.
- `MATCH` takes a single row or column with mode 0. `VLOOKUP` with a text key searches the first column and returns a numeric column from 2 through the width of the table, with mode 0 or false. Every other column must be numeric, even after the first hit. Refuse a missing key, invalid shape, unsupported value or excessive work. The 1,024-cell rectangle limit still applies.
- Procedures read the current view. A string expression can supply a key. A later lookup sees text written earlier in the run. New text stays text even in General cells. Check automatic conversion of digit strings and date-like identifiers in native Excel before making a parity claim.
- Formula chains accept quoted keys with doubled quotes, or plain text leaves through existing single-cell references, including fixed names and admitted sheets. A cached formula result cannot supply text. Inputs used as text do not become available to arithmetic or VBA. The review lists the key cells and ranges, preserves cross-sheet and table disclosures and explains case and spacing. No key contents are echoed in errors.

## Worker boundary

Protocol v3 adds opcode 11 for one bounded UTF-8 text input. Earlier workers reject the unknown opcode. Deploy both components together. Each text cell costs an operation. The same limits of 128 formula cells, 2,048 operations, 32 calls, 100,000 steps, 16 MiB and two seconds apply. A genuine local VBA call remains mandatory.

Only the chain path uses slots 35000–37047 for text handles in the scalar pool. It has no workbook adapter. Numeric operands have tag zero, range operands point to their packing operation and text operands use a negative index. The validation pass checks every operation before the first UDF runs. It verifies all key positions and rejects text in arithmetic, formula outputs, scalar arguments and read-only range arguments. Execution charges string storage, reads and comparisons. Results remain numeric and the host validates the entire reply before publishing.

## Checks

B18 and F19 add four pinned inputs each covering ordinary codes, case-insensitive duplicates, leading zeros and a credit. The isolated Worker checks both orientations, exact spacing, quoted and malformed keys, type mixing, earlier writes, full-range validation, rollback, storage across calls and resource limits. Browser checks cover review, cancellation, results, reset and unchanged bytes. Native Excel comparison remains outstanding.
