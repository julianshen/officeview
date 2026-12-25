# Manual VBA execution in the local viewer

**Stage B · Proposed · Owner sign-off required before any interpreter code.**

Policy: macros never run automatically; they run only when the host opts in and the person asks, inside a sandbox.

The [macro support plan](2026-12-24-macro-support.md) covers detection, reporting, server handling and source viewing.
This proposal grants no execution permission. Until explicit approval, all source stays inert text.
Approval covers the limits and exclusions below. Expanding capability requires another review.

## Product scope

The owner wants Excel workbook buttons and custom functions in formulas equally. Both must work for the first
execution release. Word and PowerPoint follow later with their own object models, consent flows and review.
Start with a local interactive, resident XLSM or XLTM workbook and a single unambiguously unlocked VBA project.
The paged worker, remote viewers, static pages, previews, printing and exports never run code. A paged workbook
can show source. Supporting its virtual ranges later requires a separate bounded snapshot design.

| User action | Result |
| --- | --- |
| Open, navigate, refresh, recalculate, paint or restore | Keep saved results. No execution worker or event dispatch. |
| Choose a public, parameterless standard-module Sub, or activate a bound shape/button | Show workbook, module, procedure, signature status and effects. A trusted **Run once** click starts one invocation. |
| Select a cell containing a direct VBA function call | Show the saved value and resolved call. **Calculate this cell once** runs one pure function and overlays its result on that cell only. |
| Cancel, close, change source, revoke opt-in or reset | Terminate the worker and invalidate its run. Reset, replacement, unmount and revocation also clear all overlays. |

A shape opens confirmation only. Keyboard activation of the confirmation button is supported. Require a trusted
activation in the foreground, a current document generation and an unused per-run token. No synthetic click, host
imperative API, remembered consent, shortcut in document content, timer, binding string or worker message can
grant a run. Disable confirmation when busy. At most one worker per viewer. Never dispatch open, close, change,
calculate or timer events. Exclude Auto_Open, Workbook_Open, Document_Open and other event procedures from
entry points and callees. No activation during hydration, React remount, consent change or formula dependency updates.

## Eligibility and trust

Add `allowMacroExecution?: boolean` to OfficeFile and OfficeDoc, default false. Host opt-in enables the
confirmation UI only. An execution warning stays visible in enabled mode even when the ordinary notice is hidden.
Before confirmation, show whether a signature part exists. A signature is **unverified** and confers no privileges.
Unsigned and signed projects need the same explicit consent. Reject locked, damaged, ambiguous, unsupported and
unknown-protection projects before parsing any procedures. Never prompt for a password. Use Stage A source only.
Never load compiled p-code or trust a cached procedure list. Explain possible differences from Office's compiled
behaviour. Treat text, messages and identifiers as untrusted plain text, including in errors. Respect copy policy.
Require a local workbook and honour existing host, sheet and cell protections. Refuse protected or hidden targets.

## Accepted language and Excel surface

A positive allowlist defines the entire language. Reject unsupported constructs during validation of the entry point
and its reachable dependencies, including branches that would not execute. No fallback to JS, Excel, another interpreter
or a guessed value. A malformed module that prevents reliable procedure discovery rejects the project.

- Standard modules, comments, inert module name attributes, Option Explicit, public or private Sub and Function,
  explicitly declared local scalars, ByVal scalars, direct calls, assignment, function return by name, Exit Sub,
  Exit Function, block If/ElseIf/Else, bounded For/Next with numeric Step, Do While/Loop and Exit For/Do.
  No global state, ByRef, variants with object values, classes, events, error suppression, GoTo or late binding.
- Boolean, String, Long (checked signed 32-bit), finite Double and empty cells. Parentheses, unary plus/minus,
  arithmetic + - * /, string concatenation &, comparisons and Boolean And/Or/Not. Evaluate both Boolean operands.
  Use binary string comparison. Require matching types except exact Long widening. Reject ambiguous coercions,
  locale-dependent conversions, dates, arrays and unknown numeric behaviour. Reject overflow and division by zero.
- Built-ins initially Abs, Int, Fix, Len, Left, Right, Mid and Trim with validated argument types and lengths.
  MsgBox accepts one string in a Sub and queues an informational message. No blocking dialogs or return value.
- ActiveSheet is frozen at confirmation. Worksheets("Name") and Worksheets(1) resolve within this workbook only.
  Range("A1") or a rectangular A1 range and Cells(row, column) use one-based coordinates. Permit Value and Value2
  for supported scalars, single-cell reads, scalar writes to a rectangle, ClearContents and range Rows.Count and
  Columns.Count. Unqualified references use the captured sheet. Reject formulas as write targets, merged cells,
  external links, names, dynamic references and out-of-bounds or inaccessible cells. A written string stays text.
- A UDF entry is a public standard-module Function. Accept a direct, unambiguous whole-cell call with literal
  scalar arguments or local single-cell references to saved scalars. Resolve arguments once from the snapshot.
  No nested formulas, dependency traversal, circular evaluation, volatile calls or recalculation hooks. UDFs and
  their callees cannot access the object model, write or display messages. Return one scalar. Keep the saved
  value on refusal. Further invocations always require another click.
- Resolve button bindings from the exact clicked object's own metadata, never the first matching name in the
  capped document report. Accept local bare or module-qualified names and verified current-workbook qualifiers.
  Refuse ambiguous, truncated, external, parameterised or missing bindings. No evaluation of a binding expression.

**Permanently forbidden**: Shell, CreateObject, GetObject, Declare and all native APIs, file or network I/O,
SendKeys, registry, environment, clipboard, process or browser access, DDE, ActiveX, reflection, Evaluate,
Execute, Application.Run, code generation and dynamic calls. Excel 4.0 (XLM) macros, macro sheets and
macro defined names never execute, even indirectly through a formula or a VBA call.

Return a typed MacroUnsupportedError with feature, module and source span for any unlisted feature, and
MacroForbiddenError for a prohibited capability. Distinguish syntax, runtime, protection, cancellation,
stale snapshot and limit failures. Report only safe, bounded context. No partial edits or messages on any error.

## Isolation and budgets

1. The trusted host validates the click, rechecks eligibility and snapshots permitted scalar values and coordinates.
   Use a single-use dedicated **module Worker**, separate from the viewer worker. Never send the package, credentials,
   URLs, DOM handles, callbacks, SharedArrayBuffer or a port to the host application. Send a versioned, bounded
   binary payload by ownership transfer. Include source, operation, target, run ID, document epoch and overlay version.
   Cap the snapshot at 10,000 populated cells and 2 MiB. Include accessible sheet bounds to distinguish blanks from
   omitted cells. Refuse oversized workbooks rather than silently treating missing data as blank.
2. A worker alone still exposes web APIs. Use one audited, self-contained static bundle served with a restrictive
   [worker response CSP](https://developer.mozilla.org/en-US/docs/Web/HTTP/Reference/Headers/Content-Security-Policy#csp_in_workers)
   (`default-src 'none'`, `connect-src 'none'`, `script-src 'none'`, `worker-src 'none'`). Require host deployment
   verification of the worker response and same-origin fixed asset. No blob fallback. Bootstrap removes or blocks
   network, messaging, storage, importScripts, nested worker and dynamic-code capabilities, including inherited
   access paths, before accepting input. Keep a private reply channel. Browser integration tests must prove the
   lockdown in every supported configuration. If isolation cannot be established, disable execution.
3. Parse and interpret a closed, tagged AST entirely inside the worker. No eval, Function, translated JS, dynamic
   import or runtime plugin loading. Names map to numeric slots in private tables. A member is an enum checked
   against its receiver, never a property lookup supplied by the file. No JS globals, host objects, prototypes,
   DOM, fetch, sockets, storage, caches, timers, loader or ambient authority are expressible. The build rejects
   split imports, dynamic code, unexpected dependencies and unapproved global references. The only effects are
   validated data records sent once at completion. No synchronous host RPC or access to arbitrary data.
4. Charge before allocating or looping, from lexing through reply encoding. Initial limits per run are 1 MiB of
   reachable source (refuse larger submitted projects), 50,000 tokens, 20,000 nodes, nesting 64, 32 call frames,
   100,000 steps, 32 KiB per string, 1,000 distinct writes, 8 messages of 1 KiB each and 256 KiB total reply.
   Charge string bytes, range elements, argument copies, and built-in work proportionally. Use iterative stacks
   and checked integer offsets. Use a fixed **16 MiB** arena for all input-dependent runtime state, including
   input, AST, frames, strings, staging and reply. No attacker-sized JS collections or recursive JS stack.
   This bounds interpreter allocations. Browser engine overhead has no portable per-worker heap switch.
5. A host watchdog starts at dispatch and terminates the worker after **2 seconds** including startup. Check a
   monotonic deadline at work checkpoints too. Limit breach, malformed reply, worker crash, abort, hidden page,
   navigation or opt-out immediately invalidates the token, terminates the worker and discards staged output.
   Terminate after success too. The host checks elapsed time on receipt even if timers were throttled.
   No retry, main-thread fallback, partial success or persisted worker state.

## Effects and reset

Use a sparse per-document overlay keyed by stable sheet ID, row and column. Validate every proposed patch again
on the host, including ownership, run ID, epoch, version, kind, finite values, allowed targets, bounds and budgets.
A UDF result is permitted only at the selected formula cell. Reject duplicate or extra fields and late replies.
Apply the entire validated batch atomically and invalidate affected paint and accessibility caches. Later manual
runs see that overlay. Limit cumulative changes to 10,000 cells and 2 MiB. Refuse a batch that exceeds either.
Show an unsaved-view indicator and **Reset to saved values**. Reset cancels outstanding work, increments the
version, clears messages and overlay, and repaints. No change to file bytes, parsed cells, caches of saved values,
export, print, remote session or disk. Do not recalculate dependent formulas. Mark dependent results as saved.

The streaming server continues to strip macro parts under visible-only policy. Full-policy storage remains as
configured. Neither policy supplies execution, a worker, VBA source or a run endpoint to a streamed document.
No upload, telemetry, console logging of code or values, or server-side evaluation.

## Stage C delivery and release evidence

After explicit owner approval only, branch each small draft PR from current main in dependency order. Keep public
execution unavailable until both Excel workflows pass the combined gate. Review each exact revision independently.

1. Lexer and parser. Golden ASTs, spans, invalid encodings, ambiguity, unsupported syntax, pathological depth,
   malformed declarations and deterministic token mutations. No loader hooks.
2. Interpreter core and isolated worker. Scalar and error cases, step accounting, cancellation, watchdog,
   allocation limits and real-browser isolation checks. Inspect the emitted worker dependency graph.
3. Excel snapshot, object model, pure UDF invocation and overlay. Verify bounds, protection, scalar conversions,
   stale generations, rollback, overlay reset and byte-identical original files.
4. Run UI and direct formula action. Test default off, trusted consent, signed/unsigned parity, protected refusal,
   one click per invocation, no implicit runs, and safe text rendering. Update the notice, README and Unreleased
   notes with the first enabled behaviour. Retain “They are not run” where execution is unavailable.
5. Bound shapes and buttons. Verify local object identity, confirmation, ambiguous names and foreign references.
   Re-run the full consent, UDF and isolation suite before making either workflow available.

For each PR run type checking and scoped tests. Before release include these negative controls:

- Infinite loops, deep and mutual recursion, huge allocations, string growth, giant ranges, excessive messages,
  slow startup, stalled worker, malformed and replayed replies. Assert termination, no partial effects and
  successful subsequent fresh runs.
- A separate refusal case for **every** forbidden item above, with mixed case, aliases, transitive calls and
  unreachable branches. Verify no external activity, storage changes, navigation or dialog side effects.
- Browser probes for network, import, storage and prototype access in the locked worker, missing CSP, unsupported
  browsers, blocked worker creation and hostile document text. Verify fail-closed behaviour with no network requests
  beyond the approved worker asset and no fallbacks.
- No runs on open (including Auto_Open, Workbook_Open and Document_Open), mount, re-render, search, recalculation,
  synthetic clicks, print, reset or reopening. Cover locked projects, XLM, streaming under both policies, disabled
  hosts, source replacement, stale bindings and forged tokens. Compare original bytes before and after each case.
- Positive controls for a manual Sub, a button writing an allowed range and a pure formula function, each with
  explicit consent, visible results, accessible announcements and reset.

**Decision requested:** approve this scope, capability boundary, refusal rules, limits and release sequence, or
record requested revisions here. No approval is inferred from the earlier decision to pursue macro support.
