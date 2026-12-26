# E5 — Range navigation for variable-sized batches

Extend the Excel procedure adapter in the existing single-use worker.
Opening a document, selecting a cell or calculating a formula grants no
worksheet access. Only a confirmed procedure can navigate the workbook
snapshot. The source file and the server remain unchanged.

## Behavior

- Offset and Resize require two explicit Long arguments. Validate each
  intermediate rectangle before applying another step. Reject nonpositive
  dimensions, off-grid corners and Count values outside Long.
- A worksheet's UsedRange is the bounding rectangle of materialized cells,
  including styled cell records and cells written or cleared in the view.
  Use A1 on an empty sheet. Row and column formatting and historical extents
  do not determine the rectangle.
- CurrentRegion starts at one occupied cell. Expand along all four borders
  including corners until no adjacent cells are occupied. Count zero,
  false and formulas as occupied. Empty cells stop expansion. Refuse inputs
  with unavailable values or ambiguous empty text. Charge visits, remember
  scanned spans, and stop when the rectangle exceeds 4,096 cells.
- Navigation preserves the worksheet and uses the existing read, write,
  clear, transfer, With and For Each paths. Each step runs once before
  evaluating arguments to the next. If a destination helper writes to the
  workbook before a delayed multi-cell copy, refuse the entire operation.
  Roll back every edit and message on failure.

## Verification

B15 varies the number of receipts below a header. Frozen cases expect 254,
27.99, −5 and 0. A blank row excludes a later payment. Check the row count,
used width, stale formula, untouched control, reset and original bytes.
Compare the scan against an independent exhaustive small-grid reference.
Check shifted writes, captured references, named ranges, protected targets,
large coordinates, sparse sheets and boundary limits in the browser worker.
Native comparisons of diagonal occupancy, empty text and UsedRange after
clearing or formatting remain outstanding.
