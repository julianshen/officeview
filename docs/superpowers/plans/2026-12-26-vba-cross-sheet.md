# E6 — Reviewed calculations across worksheets

Extend the [formula chain](2026-12-26-vba-formulas-and-bulk.md) planner
and [read-only range arguments](2026-12-26-vba-range-arguments.md) to
other visible sheets of the same admitted local workbook. Keep the existing
single-output action and the confirmation, sandbox and reset requirements.

## Scope and safeguards

Resolve each unqualified reference on the sheet containing its formula.
Accept a single worksheet prefix before A1, an absolute reference or a
rectangle in SUM or a range argument. Quoted sheet names escape an apostrophe
by doubling it. Require quotes for ambiguous names and match ASCII letters
case-insensitively. Keep fixed named ranges local to their formula sheet.
Refuse external workbooks, 3D references and separately qualified endpoints.

Use the locally validated sheet inventory. Require distinct worksheet parts,
matching names and unambiguous attributes in the workbook namespace.
Refuse cross-sheet resolution when evidence is incomplete. Keep the normal
view and unqualified same-sheet calculations available.

Use sheet, row and column together as the identity for cycle detection,
reused prerequisites and overlay entries. Use one budget across all sheets.
The review lists sheet-qualified formula outputs, cross-sheet numeric leaves
and read-only range arguments. Include local reads on remote sheets. Group contiguous addresses
along rows or columns without bridging gaps. Navigation cancels the review. Only a fresh confirmation can dispatch.

The wire format stays unchanged. The worker receives numeric inputs, shapes
and backward references. It cannot select a sheet, read other cells or
specify destinations. Validate the complete result vector against the plan
before publishing one overlay. Reset restores every sheet together.

## Evidence

F16 computes two invoice lines on Order Lines using prices from Data.
A custom function totals the lines on Data before shipping is added.
The four frozen totals due are 59, 10.5, −24 and 0. Verify the saved
dependents on both sheets stay stale and that reset restores both sheets.
Check quoted names, cycles, ambiguous sheet evidence, expanded range
limits, overlay inputs and invalid late results. Native Excel comparison
of the two-sheet invoices and sheet-name matching remains open.
