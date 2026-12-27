# D9 — Local VBA collections for Excel actions

The [business compatibility plan](2026-12-25-vba-business-compatibility.md)
lists collections after arrays. A deposit button needs to remove a keyed
entry before totaling the rest. A pricing function needs both a named lookup
and a position in the same ordered list. D9 addresses both without changing
the [execution policy](2026-12-25-macro-execution.md). Publish grammar behind a
binding gate first, then enable the runtime and the two fixture families.

## Supported language

- Declare a procedure-local [Collection](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/collection-object)
  with `Dim q As Collection` and initialize it with `Set q = New Collection`.
  Repeating the assignment replaces the contents. `Set q = Nothing` releases
  them. An uninitialized receiver fails the run. With [As New](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/dim-statement),
  a reference starts with an empty collection, including after release.
- [Add](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/add-method-visual-basic-for-applications)
  appends a copied scalar with an optional unique key. Accept `q.Add value, "base"`
  and `Call q.Add(value, "base")`. No before/after insertion, named arguments
  or missing arguments. Support the same two call forms for `Remove`.
- Read `q.Count` as Long. Use [Item](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/item-method-visual-basic-for-applications)
  as `q.Item(index)` or `q(index)`. Reads and [Remove](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/remove-method-visual-basic-for-applications)
  take a one-based Long position or a key. Removing an item closes the gap.
  Keys use 1–64 ASCII letters, digits, underscores or hyphens, starting with
  a letter. Fold ASCII case. Reject duplicate keys, missing keys and bad positions.
- [For Each](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/b132463a-fd25-4143-8fc7-a443930e0651)
  copies each value into a local Variant in insertion order. An empty collection
  skips the body. Normal completion leaves the last item in the variable.
  An early exit preserves the current variable. Bind all branches and refuse
  mutation of the source during traversal, including replacement or release.

## Containment

Resolve only a bare local receiver. No object aliases, object arguments or
returns, object arrays, nested collections, With receivers, property writes,
external references, arbitrary constructors or dispatch. No reference enters
the scalar stack, worksheet or transport. Both buttons and pure functions
can allocate these lists. Pure functions still cannot access the workbook.

Use fixed arena tables and scalar slots 52000–56095 between sheet names and
local arrays. Cap each collection at 1,024 items and all active calls together
at 4,096. Reuse released storage, clean up on procedure return and charge
searches, copies and cleanup to the action budget. Keep existing string and
time limits. Any failure discards staged messages and edits. Preserve fresh
consent, worker isolation, host opt-in and reset. No automatic runs, OS access
or server changes.

## Verification

Pin B12 and F12 inputs, expected outputs, untouched cells, stale dependents
and workbook hashes before the browser checks. Exercise mixed scalar types,
nested calls and loops, frame reuse, removals, duplicate keys, storage limits,
budget exhaustion and rollback only through the isolated synthetic worker
harness. Native Office comparison remains outstanding.
