# VBA compatibility for document-contained business automation

**Stage B · Approved by the owner on 2026-12-25 at revision `cccde9e318fe4ac3f435ddfde37352d052487fec`.**

Policy: macros never run automatically; they run only when the host opts in and the person asks, inside a sandbox.

The [macro support plan](2026-12-24-macro-support.md) covers detection, reporting, server handling and source viewing.
Approval authorizes Stage C implementation within the limits and exclusions below. It does not grant consent
to run a document, release the feature or merge a PR. Expanding capability requires another review.

## Compatibility target

The owner wants high compatibility with business automation contained in the open document. Measure success by
whether an existing workflow produces the same observable result as desktop Office, without rewriting its VBA.
A payroll calculation, order-entry button or monthly report can qualify. Opening another workbook, contacting a
database or controlling a desktop application cannot. Refuse a workflow that needs an external operation before
publishing any effects, even if most of its work is local. Never silently omit the external step.

There are three distinct commitments.

- **Permanent boundary.** A macro can operate only on the current document's permitted in-memory view. No
  operating-system automation, external applications, add-ins, other documents, storage, network or ambient host
  authority. A signature, host option, trusted location or user confirmation can never lift this boundary.
- **Stage C.** Deliver a small, end-to-end Excel subset behind the safeguards below. Label it experimental and
  publish exactly which workflows pass. Stage C alone does not establish high compatibility.
- **Compatibility roadmap.** Extend the shared runtime and document adapters based on measured workflow failures.
  Each expansion needs a reviewed allowlist, resource budget and parity fixtures. Approval of Stage C does not
  authorize later features or changes to the consent model.

## Architecture shared across Office formats

| Layer | Responsibility | Boundary |
| --- | --- | --- |
| Source reader | Supply unlocked, bounded module text and module identities | Never use compiled code or permit edits to the VBA project |
| VBA runtime | Parse, bind, type-check and interpret procedures, values, arrays, call frames and errors | Application-independent, deterministic, one run per worker |
| Document adapter | Map approved members to typed operations on a snapshot and private changes | Opaque IDs scoped to one run and document, no native or JavaScript object references |
| Host validator | Verify operation types, targets, permissions, generation and resource costs again | Only this layer may publish a completed transaction |
| Viewer | Consume one coherent overlay revision for rendering, accessibility and interaction | Reset discards all revisions and invalidates outstanding runs |

Each adapter declares a versioned table of receiver types, member IDs, signatures, read/write effects and costs.
The binder and host validator must agree on the version. Reject unknown members and incompatible versions.
Publish a support table from the same inventory with a native fixture ID for each supported behaviour. Reuse
the VBA runtime across Excel, Word and PowerPoint. Keep application-specific selection rules, indexes, formatting
and shape semantics inside the relevant adapter. Never expose the application's own controller to a macro.

## Stage C product scope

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

## Stage C language and Excel surface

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
SendKeys, registry, environment, clipboard, process or browser access, COM automation, DDE, ActiveX, reflection, Evaluate,
Execute, Application.Run, code generation and dynamic calls. Excel 4.0 (XLM) macros, macro sheets and
macro defined names never execute, even indirectly through a formula or a VBA call.
Also reject external workbook references, linked data refresh, URI activation, printing, mail, saving, document
creation, embedded executables and package mutations requested by VBA. Neither the runtime nor an adapter may
forward requests to desktop Office. A familiar object name such as Application does not grant ambient authority.
A future error handler may catch modelled VBA runtime errors only. Consent, protection, unsupported features,
forbidden capabilities and resource refusals always abort the whole run, including under On Error Resume Next.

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
export, print, remote session or disk. In Stage C do not recalculate dependent formulas. Mark dependents as
potentially stale, distinguish saved values from earlier overlay results, and never present them as recalculated.
If the affected set cannot be established, warn across the workbook. An unavailable value must never become zero.
For example, after a button changes a quantity, show the new quantity and identify the unchanged total as stale.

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

## Compatibility roadmap after Stage C

Prioritize by the number of distinct blocked workflows. Keep buttons and formula functions equally represented
in every release assessment. These are targets for later proposals, not additions to the initial allowlist.

### D. VBA semantics used in business workbooks

- Add Variant subtypes, Empty, Null, Nothing, error values, Integer, Currency, Date, fixed precision arithmetic,
  explicit and implicit conversions, comparison modes and locale-aware formatting. Pin locale, date system and
  rounding rules in the fixture manifest. Refuse unresolved locale or date semantics.
- Add ByRef aliasing, optional and named arguments, default members, With, For Each, Select Case, arrays with
  nonzero bounds, ReDim Preserve, collections, structured procedure calls and run-local module state. Resolve
  object types statically against the adapter inventory. No host reflection or cross-run globals.
- Add string, math, date and lookup functions, then VBA error handling with native error numbers and propagation
  tests. Exercise both valid paths and counterexamples such as overflow, missing arguments and Null propagation.
  Test office-specific coercion separately for VBA expressions, worksheet functions, Value and Value2.

### E. Formula and data workflows in parallel

**Formula track.** Extend the one-cell action to a separately confirmed calculation of a named output or range.
Before confirmation, display the target, participating local functions, affected ranges and cost limits. Reject
unknown or unbounded call sets. One click authorizes only that finite calculation in one fresh worker with one
shared budget. It cannot grant a later recalculation. Never register executable functions in the normal loader,
paint path or background formula engine. Editing an input, opening the workbook or selecting a cell only marks
previous results stale. Formula functions remain pure. Permit explicit, bounded, read-only range arguments.

For example, a quantity feeds a custom tax function, then a multiplication and a total. The confirmed operation
must update the entire approved chain atomically or retain the prior revision and explain why. Include nested
calls, cross-sheet references, table references and range results as conformance permits. Reject cycles, external
links, volatile sources, unsupported spills and incomplete dependencies until proven safe. Never guess a partial total.

Use the dependency semantics in `src/xlsx/formula/workbook.ts` as the reference. Its existing evaluation and
`recomputeDependents` paths operate on workbook state. Do not run them against the live document to preview changes.
Build a bounded isolated calculation over the snapshot, validate the dependency closure and charge visits, range
expansion, UDF invocations and output cells to the same run. Keep macro entry points out of `evaluateWorkbookFormulas`
during import. Preserve the saved-only contract of cached and paged documents.

**Workbook track.** Prioritize operations used by order entry, reconciliation and reporting. Add ThisWorkbook,
frozen selection, named ranges, Offset, Resize, UsedRange, CurrentRegion, End, Find, bulk two-dimensional Value
transfers, ListObjects, validated sort/filter operations and number formats. Model row identity across filtered
and reordered views. Reject any operation that would read a disallowed cell or shift data across a protected
boundary. Add style, chart and pivot operations only on local data with bounded footprints. No external refresh.
A formula assignment would need a dedicated validated operation and cannot cause a macro run.

Route overlay reads through the value authority in `src/xlsx/view/values.ts` and its source adapters. Keep display,
find, copy where permitted, sort, filter and accessibility in agreement. Track value and structure revisions together.
For larger workbooks, validate a bounded range-based snapshot with explicit coverage and refusal on missing data
before considering paged support. Measure real workbooks refused by Stage C caps before revising budgets.

### F. Document interaction and later Office adapters

- Model document-contained forms with a small set of trusted viewer controls. No ActiveX, HTML supplied by a file
  or native dialogs. Gather validated inputs before a run. Every action that invokes VBA needs fresh confirmation.
  Event-driven applications remain a documented gap. No automatic open, change, calculation or timer handlers.
- Keep reset and immutable original bytes. Any future export of visible changes needs a distinct owner-approved
  host feature, a separate user action and a new output file. Macros cannot choose a path, initiate a download,
  overwrite the source, save code, or acquire file access. Export is outside this execution proposal.
- Word targets include filling bookmarks, content controls, ranges and tables. PowerPoint targets include
  changing local shape text and navigating slides through confirmed buttons. Each adapter needs independent
  consent, protection, undo/reset and native parity tests. Neither can automate another Office application.

## Evidence required for a high-compatibility claim

Maintain a versioned corpus of owner-authorized, synthetic or redistributable business documents. Until approval,
collect only inert files, metadata and pre-existing expected results. After approval, OfficeView runs still require
the approved sandbox and explicit action. Use owner-supplied native reference captures from a controlled environment.
Never launch Office to run an untrusted project or use it as an execution fallback. Keep the hostile set separate.

| Workflow family | Observable comparison |
| --- | --- |
| Invoice or order-entry button | Target addresses, row order, typed values, formats and unchanged protected cells |
| Reconciliation across sheets | Range endpoints, blank/error handling, totals, filters and unaffected sheets |
| Payroll or tax UDF | Currency rounding, argument coercion, error values and downstream totals |
| Reporting workbook | Named ranges, visibility, table contents, chart data and displayed labels |
| Refused operation | Named reason, no external activity, no partial output, unchanged source and working reset |

Freeze the input file hash, Office build, platform, locale, date system, selection, starting values, action,
expected changes, unaffected controls and numeric tolerance before comparison. Compare typed values and visible
results. Text, booleans, currency at the expected scale, errors and target identity must match exactly. Require
predeclared per-case tolerances for floating-point results. A manual rewrite of the original VBA disqualifies a pass.

Report counts per family, platform and release for exact matches, tolerated numeric matches, wrong results,
unsupported features, resource refusals, policy exclusions and missing evidence. Count each workflow once.
Freeze eligibility before running. Unsupported features, over-budget documents and missing references stay in
the eligible denominator. Report policy exclusions separately against the whole corpus so the limits are visible.
A workflow requiring automatic execution, external privileges or persistence cannot count as a pass.

Proposed release criterion for calling Excel compatibility **high**: at least 95% of eligible workflows match in
**each** of the button and UDF tracks, with at least 50 distinct workflows per track across multiple workbooks,
including a held-out set. Report exact and tolerated matches separately. Require zero known silent wrong results,
zero unauthorized effects, complete negative-control coverage and no regressions on previously accepted workflows.
These are proposed targets, not measured results. A small corpus or absent native evidence means partial validation.
Do not extrapolate Excel results to Word or PowerPoint.

**Decision:** Proceed with Stage C in the order above. Use the compatibility benchmarks as targets for
future evaluation. The roadmap beyond Stage C remains subject to separate approval.
