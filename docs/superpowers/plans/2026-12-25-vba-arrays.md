# D5 — Fixed local Excel VBA arrays

This extends [D4](https://github.com/julianshen/officeview/pull/231) within the
[approved worker policy](https://github.com/julianshen/officeview/pull/210).
Land syntax with execution gated first. Then enable local storage for confirmed
procedures and pure worksheet functions. The host interface, consent, automatic
execution ban, server stripping and operating-system exclusions stay unchanged.

## Contract

- Declare one or two dimensions in a procedure, for example
  `Dim amounts(-2 To 2, 1 To 4) As Currency`. Require an explicit pair of
  signed decimal Long literals per dimension, inclusive and in ascending order
  or equal. Allow Long, Double, Currency, Boolean, String and Variant elements.
- Initialize every element on procedure entry with the scalar default, including
  Empty for Variant. A declaration inside a loop still belongs to the procedure.
  Recursive calls receive independent storage. Release it on every return.
- Use Long subscripts. For an indexed [Let assignment](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/ce2a98d4-2625-4cb7-982c-5c58e568cd18),
  compute the right side before resolving the destination. Evaluate indices
  once from left to right and check each dimension before flattening.
  `LBound(amounts)` and `UBound(amounts, 2)` return Long values. An omitted
  dimension selects the first. Dimension numbers start at one.
- Validate declarations, rank, targets and calls in all reachable branches.
  Reject bare arrays, array arguments and returns, ByRef elements, ReDim,
  implicit bounds and Option Base. A scalar element can be passed ByVal.
  Out-of-range indices and dimension numbers are runtime errors. A failed
  action discards all staged changes and messages.

## Resource limits and verification

Allow 4,096 elements in total per procedure and 8,192 across live calls.
Check each extent before multiplication. Use a disjoint region of the existing
scalar arena, charge initialization and access to the work budget and retain
the 16 MiB, 32-frame, 100,000-step and two-second limits.

Exercise signed endpoints, rank and type errors, multidimensional isolation,
nested calls, stack reuse, allocation limits and rollback in the isolated
Chrome worker. Pin batch button and tiered formula workbooks and verify explicit
confirmation, reset and original bytes. Native Office comparison is outstanding.
