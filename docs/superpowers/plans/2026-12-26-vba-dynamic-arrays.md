# D7 — Dynamic local arrays in confirmed Excel actions

Extend [fixed arrays](2026-12-25-vba-arrays.md) and [iteration](2026-12-26-vba-each-with.md)
within the [approved worker policy](2026-12-25-macro-execution.md).
First parse the syntax and reject it during binding. Then enable storage and
execution for confirmed procedures and pure worksheet functions. No new host
capabilities, automatic execution, operating-system access or server changes.

## Supported subset

- Declare a procedure-local array with empty parentheses and an explicit
  Long, Double, Boolean, String, Currency or Variant element type. Each call
  starts with no allocation. Reads, writes, bounds queries and iteration
  before allocation or after release fail the run.
- [ReDim](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/redim-statement)
  accepts one declared dynamic array and one or two inclusive dimensions.
  Require explicit lower and upper bounds. Evaluate Long expressions once
  in source order against the old allocation before replacing it. Reject
  descending bounds. Plain ReDim can change rank and resets all elements.
- ReDim Preserve may make the first allocation. On later resizes only the
  last upper bound can change. Retain the intersection, initialize newly
  added elements to the declared default and discard truncated elements.
- [Erase](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/erase-statement)
  releases a dynamic allocation. For fixed arrays it restores defaults and
  keeps bounds. No implicit declarations, type changes, multiple targets,
  array arguments, object elements or references to elements.
- Bind every target and bound in reachable procedures, including dead branches.
  Do not resize or erase an array under For Each. Another array may move in
  storage without invalidating an iterator. Preserve first-subscript-fastest
  iteration and right-side-first indexed assignment.

## Limits and evidence

Keep the combined fixed and dynamic limits of 4,096 live elements per call
and 8,192 across calls. Validate extents before multiplication or narrowing.
Charge relocation, initialization and indexing within the existing work and
memory budgets. Reclaim storage on shrink, release and return. Errors discard
all edits and messages. No state survives a run.

Check signed endpoints, invalid bounds, nested calls, exact Currency copies,
two-dimensional grow/shrink, adjacent live arrays, limits and rollback in the
isolated browser worker. Pin the B9 transaction batch and F9 pricing table
fixtures before execution. Include zero-item inputs, cancellation, saved values,
reset and original bytes. Native Excel comparison remains outstanding.
