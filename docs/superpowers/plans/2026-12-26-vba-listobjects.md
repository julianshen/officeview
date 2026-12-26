# E7 — Fixed Excel tables

Support two workflows in the existing local Excel sandbox. B16 posts a column
of amounts by copying it into a second column. F17 calculates a net amount from
a structured column and a fee. Both require host opt-in and an explicit
confirmation for each action. Nothing runs on open. The server still strips
macros, the file stays unchanged and reset removes the entire overlay.

## Table identity

During local admission, pair worksheet declarations with their internal table
relationships, part paths, content types and namespaces. Use the transitional
SpreadsheetML vocabulary and canonical table paths. Require the E6 sheet checks.
Inspect at most 4 MiB of additional XML in total, up to 2 MiB per worksheet
with tables and 64 KiB per relationship or table part. A missing, oversized or
ambiguous part withholds all table access. Existing cell actions keep their
own admission rules.

Allow at most 64 disjoint rectangles and 512 columns across them. Require one
header and at least one data row. Use the display name as the table name,
require any explicit name to agree and refuse conflicts with defined names.
The E3 name spelling rules apply. Identifiers and column selectors ignore
ASCII case. Each header must be unique in its table and match a saved text cell
exactly. Accept 1–64 printable ASCII characters without edge spaces, brackets,
apostrophes, # or @. Reject insert rows, totals, calculated column definitions,
query tables, filter criteria, sort state and extensions. An empty filter
definition covering the table is fine.

Freeze the rectangles and titles separately from the public viewing model.
Mark admitted headers read-only on every path and validate the whole reply
before publication. If a procedure edit touches a cell immediately below or immediately
to the right of the rectangle, refuse subsequent lookups of that table until
reset. A formula result beside a table does not count as an edit. This conservative rule avoids guessing whether Excel would expand it.
There is no structural edit, refresh, resize, sort or filtering operation.

## Procedures

Use ActiveSheet, Worksheets with a literal argument, or a captured worksheet.
ListObjects takes a literal name on that sheet. ListColumns takes a literal
header or a one-based Long literal. Range includes the header, DataBodyRange
excludes it and HeaderRowRange selects just the table header. ListRows.Count
counts data rows and ListColumns.Count counts columns. Existing range
navigation, iteration, bulk transfers, cell protection and rollback apply.
No table object escapes into a variable or a helper call.

In a procedure snapshot the optional table section precedes E3 names. Its
marker 0x54424c31 exceeds the maximum name count. Old workers therefore
refuse the new section before execution. Deploy both assets together.
The count is followed by each zero-based sheet, name, four one-based inclusive
coordinates and one string per column. The worker checks geometry, titles,
uniqueness and read-only cells independently, using fixed arena storage.
The section counts toward the existing 2 MiB budget.

## Reviewed formulas

Resolve Orders[Amount] only as a SUM input or a read-only ByVal Range
argument. The review lists the column and its resolved cells, including the
sheet for cross-sheet chains. Only a bounded numeric plan reaches the pure
worker. Follow formula precedents and current edits under the existing E1,
E4 and E6 limits. Refuse implicit intersection, sheet qualifiers on table
names, escaping, special selectors and multi-column references.

## Verification

Pin ordinary, fractional, credit and zero cases for both workflows. Exercise
malformed tables, duplicate names, wrong owners, limits, protection through
alternate cell addresses, edge edits across runs, rollback, review, cancellation,
reset and unchanged bytes. Compare empty and insert rows, adjacent writes,
header selection and structured references with native Excel before making
parity claims. Native comparison remains outstanding.
