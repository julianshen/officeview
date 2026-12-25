# Excel VBA compatibility after Stage C

**D1 implementation scope.** This document changes no runtime behavior.
The [approved Stage B design](https://github.com/julianshen/officeview/pull/210)
defines the policy, execution limits and evidence required for a compatibility claim.
The first complete Excel implementation is under review in [#216](https://github.com/julianshen/officeview/pull/216).

## Current scope

D1 adds block `Select Case` on existing scalar types for Excel buttons and direct worksheet functions.
It grants no new workbook access. The syntax and binding review is [#223](https://github.com/julianshen/officeview/pull/223).
Later additions listed below require separate decisions.

An order-entry button can use a product code to choose a shipping class. A custom formula can choose a
discount tier by quantity. The Stage C parser refuses both when they use `Select Case`. The same control-flow
implementation could handle both. These are candidate workflows, not measurements of native Office compatibility.
If a representative corpus shows a more frequent blocker, present those counts before changing priorities.

## D1 contract

- Evaluate one selector expression exactly once. Accept Long, finite Double, Boolean and binary String.
  Accept a matching scalar literal, a comma-separated list of literals, inclusive numeric `low To high`
  and numeric `Is` comparisons using the existing comparison operators. Permit signed numeric literals.
- Visit clauses in source order. The first match executes one body, then transfers to the statement after
  `End Select`. A final, optional `Case Else` handles no match. If nothing matches and there is no fallback,
  no clause body runs. Changes made while evaluating the selector commit only if the entire run succeeds.
- Require the existing scalar comparison rules, including exact Long widening. No implicit conversion
  between strings, Booleans and numbers. Reject unsupported comparison modes, dates, Empty, Null,
  object or array selectors and nonliteral tests. No default member dispatch or locale-dependent matching.
- Require one closing `End Select`, at least one ordinary clause and at most one final fallback.
  Reject duplicate fallbacks, malformed lists, missing endpoints, unsupported operators, misplaced
  clauses and mismatched block ends. Use named errors with the offending module and byte span.
- Bind the selector, every test and every body before the first effect. Check capabilities even after
  an earlier unconditional match. For a formula invocation the selector and all transitively reachable
  procedures obey the existing pure-function rule. No object-model or message access.
- Keep every Stage C restriction. Execution requires host opt-in and fresh confirmation, inside the isolated
  client worker. No events, ambient APIs, operating-system automation, external documents, server execution,
  new output operations, automatic recalculation or persistence. XLM and protected projects stay excluded.

## Delivery and independent verification

1. **Syntax and binding.** Extend the iterative block stack and tagged nodes in `src/worker/vba/parser.ts`
   and `syntax.ts`. Store explicit next-clause and after-block targets. Use the existing expression parser
   for the selector. Bind all bodies in `program.ts` and keep the entry point disabled until dispatch is ready.
   Test spans, malformed blocks and nesting with syntax fixtures only.
2. **Worker dispatch.** Store selector values in bounded frame-local slots reserved in the existing arena.
   Check available slots before entering a block. A call from the selector or a body cannot overwrite an outer
   selector. Make loop exits unwind only the blocks they cross. Charge every visited test, comparison, string
   operation and jump, including skipped bodies. Use the existing limits of 64 nested blocks, 32 frames,
   20,000 nodes, 100,000 steps, 16 MiB and two seconds. No host callbacks or protocol changes.
3. **Acceptance.** In parallel with the implementation, a different contributor prepares the two synthetic
   workbook families below and freezes the expected results. A third contributor checks the refusal cases
   against the exact worker build. Swap reviewers after the first pass. Verify any finding independently
   before modifying production code. Submit small draft PRs with type checks and scoped tests.
4. **Enablement.** Require both workflow families to pass in the browser, including cancellation, late replies,
   atomic rollback, reset and byte-identical input. Run the production bundle audit and all existing sandbox
   checks. Document the accepted grammar and remaining gaps in README and Unreleased. Keep the feature
   experimental pending native evidence.

## Acceptance cases to freeze before implementation

| ID | Confirmed action | Expected observation |
| --- | --- | --- |
| B1 | Order button with product code A, B or an unmatched code | A and B share one branch. The fallback handles an unknown code. Only the shipping cell changes. |
| B2 | Reconciliation button with an overlapping numeric range and equality test | First match wins. A selector helper with an allowed counter write increments exactly once. |
| B3 | Button with a nested selection inside a loop | Exiting the inner selection preserves the loop counter. A loop exit crosses all enclosed selections. |
| F1 | Discount UDF with quantities 9, 10, 19 and 20 | The 10–19 tier includes both endpoints. Only the selected result cell changes. |
| F2 | Classifier UDF with no matching clause and no fallback | A previously assigned return value remains unchanged. Downstream totals remain stale. |
| F3 | UDF with a nested helper and a Boolean selector | The outer selector survives the call. Text and Booleans remain distinct. |
| R1 | Either track with a forbidden operation hidden in a later clause | Refuse the entire invocation before effects. No messages, edits or external activity. |
| R2 | UDF with a worksheet read in an unchosen helper | Refuse the entire invocation. Retain the previous result and overlay. |
| R3 | Deep nesting, long lists, excessive comparison work or expired deadline | Named limit failure, terminated worker and unchanged view. A fresh confirmed run still works. |

For every case record the workbook hash, original module identity, selected entry and cell, starting typed
values, expected changes, untouched controls, visible text, input locale, date system and tolerance.
Treat different inputs to one workflow as one workflow for coverage. Capture the Office version and platform
with each owner-supplied native reference. Never run a document through desktop Office to generate a reference.
A synthetic assertion alone cannot count as a native match. Missing evidence remains in the eligible denominator.

## Later candidates

Compare blockers separately for buttons and UDFs before proposing the next change. Candidates include exact
Currency arithmetic and rounding, Variant and missing arguments, ByRef aliases, With and For Each, arrays and
collections. Formula dependency chains, bulk range updates and named ranges belong to Stage E. Word and
PowerPoint adapters belong to Stage F. None of these additions can grant external or operating-system access.

The proposed high-compatibility threshold remains 95% in **each** track, with at least 50 distinct eligible
workflows per track across multiple workbooks and a held-out set. Report exact and tolerated matches separately,
along with incorrect results, unsupported features, resource refusals, missing references and policy exclusions.
Require zero known silent incorrect results and zero unauthorized effects.
