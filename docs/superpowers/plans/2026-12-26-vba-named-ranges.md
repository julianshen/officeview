# E3 — Fixed Excel named ranges

Extend the [E1 and E2 workflows](2026-12-26-vba-formulas-and-bulk.md) without changing
[execution policy](2026-12-25-macro-execution.md). The host opts in and the user
confirms one action. A failed action leaves the previous view intact. Workbook
bytes stay unchanged. There is no automatic calculation or server execution.

## Scope and resolution

Admit static rectangles during local workbook admission, before any VBA runs.
Require agreement between the ordered and ordinary XML readers on the definition
and its attributes. Require the expected workbook namespace, one direct name
group and a complete table inventory. Check for unique worksheet relationship
IDs and matching table references. Withhold names if a table has a nested
table, namespace collision or unexpected root. Never evaluate a definition.

- Accept explicitly sheet-qualified absolute references such as
  `Data!$A$2:$A$4` or `'Bob''s Sales'!$C$3`. The sheet title must match exactly.
  A local definition must point to its own sheet. A workbook name is available
  only on the sheet it points to. A procedure may explicitly select that sheet.
- At most 256 definitions of any kind. Allow up to 64 ASCII letters, digits and
  underscores with a letter or underscore first. Reserve Boolean literals,
  address-like tokens and R1C1 selectors. Match names case-insensitively.
- Withhold all definitions of a repeated name, even on different sheets or if
  one is hidden or unsupported. Do not guess precedence. Withhold names that
  collide with table names or display names. Reject hidden, computed, relative,
  multi-area and external definitions. Unsupported names do not disable A1 actions.

## Execution

For a procedure, send only validated names and coordinates after the existing
sheet data. Include the optional section in the 2 MiB snapshot budget. The
worker checks every entry and indexes it by worksheet and name in its arena.
A literal `Range("Deposits")` uses the same read, write, protection and work
limits as an A1 rectangle. Deploy the viewer and worker together. An older
worker refuses the additional payload.

For a formula chain, expand names during review. A single cell is a numeric
operand. SUM also accepts named rectangles. Reject oversized areas before
walking them. Use cell identity for dependency ordering, cycle detection and
reuse. The worker receives the reviewed numeric plan. A pure function still
has no workbook access.

## Verification

- B14 totals three deposits with a For Each loop and writes a named balance.
- F14 sums the same named column, passes a named fee rate to a pure function
  and calculates a total. A downstream formula stays stale.
- Pin four inputs per family. Verify cancellation, rollback, reset, original
  bytes, malformed scope and table collisions. Exercise the production worker
  with invalid names, coordinates, duplicates and the 256-entry boundary.
- Native Excel comparison remains outstanding, including local name shadowing
  and workbook names used from another sheet.
