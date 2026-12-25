# D6 — Excel VBA For Each and With

Extend [fixed arrays](2026-12-25-vba-arrays.md) and the [approved sandbox](2026-12-25-macro-execution.md).
Land grammar and fail-closed binding first. Enable both blocks in a second PR
with the Excel adapter, worker checks and workbook fixtures. The host, wire
format, confirmation, server stripping and ban on automatic execution stay unchanged.

## Accepted operations

- [For Each](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/b132463a-fd25-4143-8fc7-a443930e0651)
  over a fixed local array copies elements into a declared local Variant.
  Iterate one or two dimensions, first subscript varying fastest. Bounds may
  be negative. Reject writes to the array during traversal. The control
  variable holds a value, never an alias into the array. Normal completion restores
  the last element, even after assignment in the body. Exit For preserves
  the current value.
- In a confirmed button procedure or its helpers, a local declared As Range
  can iterate a single, rectangular range in row order, columns first within
  each row. Capture the source once. Each cell refers to the live staged
  value. Reject more than 4,096 cells before iterating, including empty cells.
  The variable grants access only inside the loop and only via supported
  explicit members. No general object values, Set, implicit default members,
  object parameters or object returns.
- [With](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/with-statement)
  resolves ActiveSheet, a literal Worksheets selector, Range, Cells or a live
  range iterator once on entry. A leading dot selects the nearest receiver.
  A nested receiver may itself start with a dot. A worksheet exposes Range
  and Cells. A range supports Value, Value2, ClearContents, Rows.Count and
  Columns.Count under the existing single-cell read and protected-write rules.
  Unqualified references still use the sheet captured at confirmation.
- Require a distinct control variable for nested loops. Support Next with
  or without the matching name, Exit For and Exit Do. Reject ambiguous
  implicit argument syntax and unsupported receivers, including in dead
  branches. Worksheet functions and their callees retain scalar-only access
  to the workbook through their arguments. They may iterate local arrays.

## Limits and evidence

Use the existing block limit of 64, 32 frames, 16 MiB arena, two seconds,
100,000 steps and 1,000 changed cells. Store only bounded numeric coordinates
and counters per frame. Charge iterations and cell access. Discard all staged
changes and messages on any fault. Check nested calls, exits, rollback,
unsupported operations, one-time receiver evaluation and interrupted runs
in the isolated Chrome worker. Pin deposit totals (B8) and basket pricing
(F8) before executing them. Count inputs separately from workflow families.
Native Excel comparison and release review remain outstanding.
