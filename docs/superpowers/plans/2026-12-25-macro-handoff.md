# Handoff: finish macro support in julianshen/officeview

officeview is a React canvas viewer for Office documents (docx, xlsx, pptx), with a
streaming server under `server/`. Tooling: bun, vitest for the client (`npx vitest run`),
`bun test` in `server/`, `npx tsc --noEmit` for types.

## Already merged to main

- PR #202 (squash `5d58c46`): macro-enabled files, templates and shows open; macros are
  detected and reported; the viewer shows "This file contains macros. They are not run.";
  the server admits these files and strips macros.
- PR #205 (squash `d2785f9`): the CI corpus download retries and is cached between jobs.

Read `docs/superpowers/plans/2026-12-24-macro-support.md` first. It is the staged plan
and its status section lists what shipped and what differs from the plan.

## Rule on running macros

Today the project never executes macros (stance `never:macro`). The owner has decided
macros should become runnable, under task 3 below. Until task 3 Stage B is signed off by
the owner, nothing may run, evaluate or emulate macro code. After that, macros never run
automatically and never outside the sandbox that task 3 describes. Reading and displaying
macro source as text is always allowed.

## Where things are

- `src/core/macros.ts`: `detectMacros(pkg, kind)`, `MacroInfo`, `MacroBinding`,
  `MACRO_NOTICE`, `MACROS_NOTICE_CODE`, scan limits.
- `src/xlsx/parse.ts`, `src/docx/parse.ts`, `src/pptx/parse.ts`: attach `doc.macros`.
- `src/xlsx/storage/pagedImport.ts`: the paged (worker) importer for large workbooks.
  It handles macro sheets as empty tabs but does not report `macros`.
- `src/components/OfficeDoc.tsx`: renders the macro line for page views;
  `InteractiveSheetDoc.tsx`, `remote/RemoteDocView.tsx`, `remote/RemoteSheetView.tsx`
  render their own. `OfficeFile.tsx` has `macroNotice` and `onMacros` props.
- `server/src/policy.ts` (`dropMacros`), `server/src/policy/xlsx.ts`,
  `server/src/render.ts`, `server/src/ws.ts`: server side.
- Fixtures: `src/testdata/macro-fixtures.ts` (`asVariant`). Tests: `tests/macro-*.test.*`,
  `server/test/policy-macros.test.ts`.

## Tasks, in order. One PR each unless a task says otherwise.

### 1. Report macros for large workbooks (small)

A big `.xlsm` opens through the paged worker, and the resulting document has no `macros`,
so the notice and `onMacros` stay silent for it. Make the paged path report the same
`MacroInfo[]` that `parseXlsx` does, and make the interactive viewer show the notice and
fire `onMacros` once for it. Add tests next to the paged cases in
`tests/macro-detect.test.ts` and the interactive notice test. Update the plan's status
section, which lists this as a known gap.

### 2. Two timing-sensitive tests (small, investigate first)

- `tests/viewer-controller.test.tsx` › "events" failed once in CI on a loaded runner,
  waiting about a second for a scroll-driven `navigate` event. It passed on re-run.
- `tests/xlsx-viewer-saved-notices.test.tsx` › "OfficeFile delegates interactive XLSX
  saved-value notices to the viewer exactly once" fails in a slow container at about 1 s,
  apparently waiting for the lazy viewer chunk.

Find the actual cause of each before changing anything. Do not skip, disable or
quarantine either test, and do not just raise a timeout unless you can show the wait is
legitimately that long.

### 3. VBA source viewer, then macro execution (large; staged)

The owner has decided macros should be runnable. This reverses the repo's `never:macro`
stance, so the first PR of this task must change that stance in the docs and the plan,
replacing it with: "macros never run automatically; they run only when the host opts in
and the person asks, inside a sandbox."

**Stage A: read-only source viewer.** Parse `vbaProject.bin` (OLE compound file),
decompress the module streams (MS-OVBA compression), show the text. Withhold locked
(password-protected) projects; the owner already decided this. Treat the binary as
hostile input: bound every read, size and loop.

**Stage B: design doc, before any interpreter code.** Write it under
`docs/superpowers/plans/` and get the owner's sign-off. It must cover:

- Scope: Excel first. Which statements, built-in functions and object-model members
  (`Range`, `Cells`, `Worksheets`, `MsgBox` and so on) are supported, and what happens on
  anything else: stop with a named "unsupported" error, never guess. Ask the owner
  whether Word and PowerPoint macros are wanted and which kinds of macro matter most
  (workbook buttons, custom functions used in formulas, others).
- Sandbox: the interpreter runs in a dedicated Worker with no DOM, fetch, storage or
  import access; step, time and memory limits; terminate on breach. Interpret an AST;
  no `eval` or `Function` of translated code.
- Consent: a host prop, default off, enables execution. Nothing runs on open, including
  `Auto_Open`, `Workbook_Open` and `Document_Open`. Each run needs an explicit click.
  State how signed, unsigned and locked projects are treated.
- Effects: the object model writes to an in-memory overlay on the view only. The file
  bytes never change, and a reset returns to the saved state.
- Never supported: `Shell`, `CreateObject`/`GetObject`, `Declare` (Win32 API), file and
  network I/O, `SendKeys`, registry access. Excel 4.0 (XLM) macros stay non-runnable.
- Server: the streaming server keeps stripping macros. Execution is client-side only.
- Test plan, including a hostile-macro set: infinite loops, deep recursion, huge
  allocations, and an attempt at every forbidden call.

**Stage C: implement the signed-off design in small PRs.** Lexer and parser, interpreter
core, the object-model slice, the run UI, then macro-bound buttons and shapes (bindings
are already detected in `src/core/macros.ts`). Update the notice text, `README.md` and
`CHANGELOG.md` when behaviour changes; "They are not run" stops being true once a host
opts in.

## Also check

The corpus cache from PR #205 was saved on its first run but a cache hit was never
observed. On the next CI run, the "Fetch the real-file corpus" step should print
"70 verified, 0 newly downloaded". If it downloads again, the cache key or path in
`.github/workflows/ci.yml` needs fixing.

## Known local noise (not regressions)

In a container without the system fonts and corpus, these fail on untouched main too:
`office-wordart-integration` (1), `xlsx-viewer-layout` (2), and tests needing corpus
files until you run `bun scripts/fetch-corpus.ts`. Run `bun install` first.

## Working rules

- Branch from current `main`; open a draft PR per task; mirror the style of #202 and #205.
- Before pushing: `npx tsc --noEmit`, the tests for what you changed, and
  `bun run typecheck` plus `bun test` in `server/` if you touched the server.
- Update `README.md` and `CHANGELOG.md` (Unreleased) for user-visible changes.
- CI re-runs: one per job at most. Never force-push shared history. Merge only when the
  owner asks.
- Codex reviews each PR when it leaves draft. Verify its findings before acting.
