# E8. Search and exact lookups in Excel workbooks

A dispatch button finds a record and marks it in the view. A reviewed calculation uses a position and an amount to determine an award. Both workflows keep the existing host opt-in, one explicit confirmation per run and isolated Worker. Nothing runs on open. A failed run publishes neither edits nor messages. Only the view overlay can change. Reset restores saved values.

## Navigate and search in a procedure

- A single cell accepts [End](https://learn.microsoft.com/en-us/office/vba/api/excel.range.end) with `xlUp`, `xlDown`, `xlToLeft` or `xlToRight`. A filled cell with a filled neighbor travels to the end of the block. Otherwise the search moves to the next occupied cell or the edge. Empty text of uncertain occupancy and unavailable values stop navigation.
- `Row` and `Column` return the first one-based coordinate. The sheet's `Rows.Count` and `Columns.Count` are 1,048,576 and 16,384. A range retains its own counts. `Cells(Rows.Count, 1).End(xlUp).Row` can find the last record without scanning a million empty cells. Sparse searches inspect the shorter of the used span and the list of materialized cells. Visits, comparisons and hash probes consume the work budget.
- [Find](https://learn.microsoft.com/en-us/office/vba/api/excel.range.find) has settings that can persist between searches. Require all nine positional arguments. Use a printable ASCII string of 1 to 255 characters without `*`, `?` or `~`, a literal `Range` reference to a single cell inside the searched rectangle on its sheet, `xlValues`, `xlWhole`, `xlByRows` or `xlByColumns`, `xlNext` or `xlPrevious`, a Boolean case flag and two literal `False` flags. Start after the supplied cell, wrap once and visit that cell last.
- Search 2 to 4,096 cells. Skip empty cells. Refuse visited numeric, Boolean, unavailable or non-ASCII values. Stop on the first hit, which remains an ordinary range subject to write protection. A miss raises `MacroRuntimeError (search result)`. No `Nothing` result, remembered search state or implicit whole-sheet search.
- Protocol version 3 is mandatory in both directions. The host marks cells whose parsed format can hide or decorate text, including accounting formats, a possible fourth section and custom text placeholders. The cell state mask 0x08 records this separately from the date and protection bits. The active-sheet word carries mask 0x10000 for the default style on new cells. The worker refuses such text when visited. Conditional display formats, discarded oversized codes and inherited styles on new cells remain outside the model.
- The workbook adapter reserves `Rows`, `Columns`, `WorksheetFunction`, `Application` and the ten direction and search constants. It has no general Office object access. An unsupported member or option fails binding, including in an unchosen branch.

## Exact numeric lookups

[Match](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.match) requires a vector and literal mode 0. Return the first matching one-based position. [VLookup](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheetfunction.vlookup) searches the first column and returns a column selected by a positive integer literal with mode `False` or 0. Require exact numeric equality. No tolerance, approximate search, string coercion or wildcards. Validate every cell in the rectangle, including unused columns and rows past the first match. At most 1,024 cells, all numeric and free of dates, blanks and errors. Missing keys raise `MacroRuntimeError (lookup not found)`.

Procedures use `WorksheetFunction` or `Application.WorksheetFunction` and the current view. Evaluate the key before range operands. Whole results fitting a signed 32-bit integer are `Long`, like worksheet reads, and other results are `Double`. This supports positions in `Offset` and can cause overflow in later integer arithmetic.

The reviewed formula path lists lookup functions and ranges before confirmation. It sends numbers and references to prior calculated values. The Worker validates the entire stream before evaluating any formula. Opcodes 9 and 10 take a scalar key and a packed E4 rectangle. Opcode 10 also carries the return column. The planner and Worker separately enforce shapes, the shared 32-call budget and at least one local user-defined function. The E1 limits of 128 formula cells and 2,048 operations still apply. The one-cell direct action is unchanged.

## Verification

B17 covers ordinary, duplicate, short and wrapped dispatch lists. F18 covers normal, first-place, duplicate and zero awards. All eight inputs have pinned hashes. Check sparse and contiguous navigation, search order, format flags, stale and unavailable values, invalid options and wire operands, limit boundaries and rollback. Run synthetic workflows through the production confirmation gate and Worker.

Native Excel comparisons remain open for one-cell searches, padded and conditionally formatted text, edge navigation, duplicate matches, computed decimal keys and result typing. No native parity claim is made.
