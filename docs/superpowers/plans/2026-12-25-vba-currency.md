# D2 — Excel Currency and business rounding

This step extends the [D1 worker](https://github.com/julianshen/officeview/pull/224) for the two approved
business workflows. The [execution policy](https://github.com/julianshen/officeview/pull/210) still applies.
Host opt-in and a separate confirmation are required for every run. No events, automatic calculation,
external automation, file changes or server execution. This step changes no host permission or workbook scope.

## Accepted operations

- Declare Currency locals, ByVal parameters and Function results. Accept decimal digits followed by
  an optional point and one to four fractional digits, then the `@` suffix. Parse the digits directly.
  Unsuffixed floating literals and worksheet values are still binary numbers.
- Use [signed 64-bit Currency](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/currency-data-type)
  with 10,000 units per whole number. Reject overflow before writing any slot. A sign is a unary operator
  applied after literal parsing. Numeric assignments to Currency and `CCur` convert the exact finite input
  to the nearest ten-thousandth, with even ties. Locale-dependent conversion from strings is excluded.
- Allow unary signs, Abs, addition, subtraction, multiplication and comparisons of Currency with Currency
  or Long. Allow matching numeric Case literals. Scale the full product once, with even ties at four places.
  Before testing the first clause, require every literal (including both range endpoints) to be
  comparable with the selector. A Long selector may use both Currency and Double literals.
  A Long widens exactly. Reject mixed Double arithmetic, division, implicit conversion from Currency to other
  declared types, and non-numeric operands. Use an explicit `CCur` on a worksheet input before arithmetic.
- [VBA Round](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/round-function)
  takes Currency and optionally a Long from zero through four. Negative places produce a runtime
  error. More than four places are unsupported. The default is zero. The result stays Currency.
  Use [round to even](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/98152b5a-4d86-4acb-b875-66cb1f49433e)
  for both signs. Worksheet ROUND and generalized floating-point rounding are outside this step.
- Return only numeric worksheet values. Before publishing any write or UDF result, convert it back to
  scaled units and require the original integer. Reject a lossy result with MacroUnsupportedError.
  A failure discards the complete transaction. Reset restores the original saved values.

## Isolation and accounting

Reuse each existing eight-byte scalar slot through a signed BigInt64Array view of the same 16 MiB arena.
Keep tags separate. Never load Currency bits through floating-point accessors. The worker build audit adds
only the fixed-point helper module, BigInt and BigInt64Array. Arithmetic operands have fixed bounds.
The product of two signed 64-bit values fits in 128 bits. Bound literal length before conversion. No
source-defined exponent, arbitrary precision API, new transport type or additional persistent heap.
Charge conversion, comparison, multiplication, rounding and export inside the existing 100,000 step and
two-second limits. Each run still uses a fresh worker.

## Verification

Freeze the original XLSM hashes, typed inputs, expected changes and untouched cells before browser runs.
Exercise an invoice button and fee UDF with positive and negative ties. Check overflow, mismatched types,
precision loss, stale formulas, cancellation, rollback of a staged write, recovery and byte-identical input.
Run the existing worker checks and bundle audit. Review the arithmetic and expected results independently.
Synthetic evidence cannot establish native parity. Native reference results still require provenance, platform,
Office version and input locale. Changes to other VBA types or to workbook access require a separate decision.
