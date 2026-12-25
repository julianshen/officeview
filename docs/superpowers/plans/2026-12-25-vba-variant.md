# D3 — Scalar Variant values and trailing optional arguments

Build on the [Currency worker](https://github.com/julianshen/officeview/pull/226) under the
[approved execution policy](https://github.com/julianshen/officeview/pull/210). This step covers button
procedures calling local helpers and direct worksheet functions. It grants no new workbook, network,
file or operating-system access. Host opt-in, a fresh worker and a separate confirmation remain mandatory.

## Contract

- Accept explicit `As Variant` locals, ByVal parameters and Function results. Store a scalar value with
  its current tag. An uninitialized Variant is Empty. Assigning `Empty` resets it. It may later hold Boolean, String, Long, Double or
  Currency. Preserve exact Currency slots on every copy. Assignments to typed destinations still follow
  the existing conversion rules. No automatic string, Boolean or Empty coercion.
- Support [trailing Optional parameters](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/function-statement)
  in local calls and worksheet functions. Require ByVal and an explicit type. Typed optional parameters
  other than Variant require a literal default. Allow a signed numeric literal, quoted text or a Boolean.
  Check the declared type and bounds even when a caller supplies a value. No expressions in defaults.
- A default applies only when an argument is omitted. An optional Variant without a default starts
  Missing when omitted. [IsMissing](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ismissing-function)
  accepts only a direct optional Variant parameter. Until assigned, reading Missing in any other way fails.
  [IsEmpty](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/isempty-function)
  distinguishes Empty from explicitly supplied zero, False and empty text. An Empty Variant passed by
  value counts as supplied. Empty is permitted inside the worker. Reject an Empty worksheet function
  result rather than treating it as a number. An Empty cell write clears the view as before.
- Public Sub entry points remain parameterless. Only trailing positional arguments may be omitted.
  Refuse holes, named arguments, omitted types, ByRef, ParamArray, objects, arrays and Null.
  Blank cell references in worksheet formulas remain ineligible. Limit For counters to declared Long.
  Keep the pure function boundary and the closed list of operations, including in unchosen branches.

## Implementation and verification

First add parsing and retain a binding gate. Then check arity and materialize defaults inside each
call frame. Keep declaration types separate from live tags. Never read an absent argument from the
caller stack. Reuse the bounded syntax arena, value slots, string pool, 64-argument cap, 32-frame cap
and work and time limits. No new transport tags, host callbacks or worker globals.

Test omitted and explicit calls in both orders on reused frames. Check default overflow, wrong arity,
illegal Missing use, frame isolation, forbidden operations, exact Currency results and failed-run rollback.
Pin synthetic XLSM inputs and expected results before Chrome verification. Check stale dependent values,
cancel, reset and original file bytes. Synthetic results cannot establish native Office compatibility.
