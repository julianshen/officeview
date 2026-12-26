# E4 — Read-only numeric Range arguments

This extends the [Stage E formula track](2026-12-25-macro-execution.md).
A host must opt in. A person selects the output, reviews the formula cells,
input rectangles and functions, and confirms one calculation. Opening the file,
selecting a cell and requesting a review cannot dispatch a run. A single cell
passed as a Range takes the same review path as a larger rectangle.

## Input and binding

A public worksheet Function may have required `ByVal items As Range` parameters
alongside scalar parameters. Signature discovery guides the preview. The
worker parses the actual declarations and checks every argument independently.
The direct scalar action, Subs, private helpers, optional parameters, ByRef,
return values and calls from VBA cannot carry a Range argument.

Resolve unqualified A1 rectangles or [fixed names](2026-12-26-vba-named-ranges.md)
on the output sheet. Normalize corners and expand each rectangle in row order.
Use numeric leaves from the current overlay or saved view. Plan formula inputs
as prerequisites and use their freshly calculated results. Reject cycles,
unavailable or nonnumeric leaves, date-styled cells, computed addresses,
cross-sheet references and areas over 1,024 cells. Keep the chain limits of
128 formula cells, 32 worksheet calls and 2,048 operations including expansion.

## Worker contract

Each rectangle ends with a Range opcode carrying height and width. Immediately
preceding Number or backward Ref operations supply its cells. The worker checks
dimensions before multiplication, checks available operands in the same formula,
validates scalar and range types and binds all calls before evaluation. A range
cannot be an arithmetic operand or a result. The snapshot carries no addresses
or workbook handles. Deploy viewer and worker together because older workers
reject the new opcode.

Read `.Count`, `.Rows.Count`, `.Columns.Count`, or one cell via
`.Cells(row, column).Value` or `.Value2`. Both indices must be one-based Longs
inside the rectangle. Direct `.Value` and `.Value2` require one cell.
`For Each cell In items` uses a local declared `As Range`. Only the current
cell's value is available within that loop. Scalar helpers can process values.
Both properties use raw numeric values, including in currency-formatted cells.
As with the sheet adapter, signed 32-bit integers become Longs and other
numbers become Doubles. Use `CCur` for explicit four-place conversion.
Reject writes, aliases, range forwarding, ambient sheet access and messages
even in unchosen branches. The dedicated worker shares the existing step,
memory and deadline limits across the chain. Only a valid complete reply
updates the reviewed formula cells in the view. Reset restores saved values.

## Verification

- Check syntax and binding, named and reversed ranges, date and stale inputs,
  single-cell consent and exact wire encoding.
- Check malformed shapes, stack boundaries, nested loops, scalar helpers,
  mixed arguments, bounds and work limits in the isolated browser worker.
- F15 calculates NetDeposits(A2:A4,B2) for four frozen inputs. Confirm the
  results 234, 30, −5 and 5,999,999.5, an unchanged dependent and reset.
- Native Excel comparison remains open, including enumeration order,
  Currency conversion and the single-cell case.
