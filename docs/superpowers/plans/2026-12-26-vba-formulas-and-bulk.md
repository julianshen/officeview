# Stage E1 and E2 — Excel totals and batch transfers

The owner approved both tracks. Keep the [execution policy](2026-12-25-macro-execution.md),
including explicit host opt-in, a trusted confirmation for each action, a fresh
isolated worker, a 16 MiB arena, 100,000 steps and a two-second deadline.
No events, automatic recalculation, external data, OS access, persistence or
server execution. Keep paged and remote workbooks outside this feature.

## E1 — Calculate one selected output and its prerequisites

A fee total in E2 depends on C2 (units times price) and D2 (a local fee
function of C2). Selecting E2 and requesting review should show the workbook,
sheet, output, exact formula cells, participating worksheet functions and
limits. Nothing evaluates until confirmation. Keep the direct single-cell
action available independently.

Build an inert, bounded plan from the resident snapshot plus current overlay.
Follow same-sheet A1 references through formulas, ignoring their cached results.
Use each distinct formula once in dependency order. Allow finite numeric inputs,
decimal constants, parentheses, arithmetic, bounded SUM and explicit calls
to unambiguous public local functions with scalar ByVal arguments. Charge
expanded references and operators. Refuse incomplete inputs, cycles, name
collisions, unsupported calls, external or other sheets, spills and volatile
sources. Limit a chain to 128 formula cells, 2,048 operations and 32 calls from
worksheet expressions. Never evaluate the live workbook to build a preview.

After confirmation the worker validates the operation stream, references,
stack boundaries, function signatures and all reachable VBA branches before
evaluating anything. Every call uses the same deadline, step counter and arena.
There is no Excel adapter for this path. Return one numeric result per approved
cell in order. The host owns all coordinates. Validate the entire reply and
the combined overlay before one publication. Unrelated dependents remain
potentially stale. Failures, cancellation and navigation keep the old overlay.

Use the workbook engine's 15-significant-digit normalization once per cell,
before reading it in a later formula. Operators inside a cell keep binary64
precision. If normalization would lose precision on a final Currency call,
refuse that chain. The separate direct action preserves its existing conversion.
Reject precision-as-displayed workbooks for this path. Include a 0.1 + 0.2
subtotal followed by subtraction of 0.3 in the pending native checks.

## E2 — Transform a rectangular batch in a confirmed procedure

A button reads A2:B4 into a dynamic Variant array, multiplies each unit price
by its quantity and writes the two-column result to C2:D4. Read a multi-cell
Value or Value2 as a one-based two-dimensional array. Require exact dimensions
on array writes and respect the declared lower bounds. Keep scalar fills.
Preserve per-cell date, type and protection checks, including the last cell.
Reject a replacement during traversal and any attempt to expose the workbook
to a pure function. Preserve the 4,096-element per-call array limit, 8,192 live
elements across calls and 1,000 distinct writes. A failed transfer discards
the entire action, including earlier edits and messages.

## Verification and remaining work

Freeze synthetic inputs and expected changes for both tracks before browser
execution. Check stale dependents, untouched cells, rollback, reset, preflight
cancellation, byte-identical input and the production worker allowlist.
Cross-review the host plan and worker independently. Native comparisons are
still outstanding. [E3](2026-12-26-vba-named-ranges.md) covers fixed named ranges.
[E4](2026-12-26-vba-range-arguments.md) covers numeric range arguments to
custom functions. [E6](2026-12-26-vba-cross-sheet.md) adds same-workbook
cross-sheet graphs. [E7](2026-12-26-vba-listobjects.md) adds fixed table columns.
Larger snapshots remain open.
