# Macro Support Plan

**Status:** Stages 0, 1 and 3 shipped. Stage 2 (execution roadmap Stage A) adds local, read-only VBA source.
The policy is “macros never run automatically; they run only when the host opts in and the person asks, inside a sandbox.”
The owner approved the Stage B design in #210. Stage C adds experimental, separately confirmed Excel actions
for resident workbooks only. The README describes deployment, limitations and the tested workflows. This is a
review build. [D1](https://github.com/julianshen/officeview/pull/222) adds block `Select Case` in the same worker.
[D2](2026-12-25-vba-currency.md) adds fixed-point Currency arithmetic and rounding for invoices and fees.
[D3](2026-12-25-vba-variant.md) adds scalar Variant values and trailing optional arguments for quotes and fees.
[D4](2026-12-25-vba-byref.md) adds local scalar references for payment allocation and settlement helpers.
[D5](2026-12-25-vba-arrays.md) adds fixed local arrays for batch receipts and volume pricing.
[D6](2026-12-26-vba-each-with.md) adds For Each and With for deposit totals and basket pricing.
[D7](2026-12-26-vba-dynamic-arrays.md) adds dynamic local arrays for transaction batches and variable pricing tables.
[D8](2026-12-26-vba-dates.md) adds whole-day dates for invoices and aging in 1900 and 1904 workbooks.
[D9](2026-12-26-vba-collections.md) adds local collections for deposit buttons and pricing functions.
[E1](2026-12-26-vba-formulas-and-bulk.md) adds a confirmed calculation of one same-sheet numeric output and its prerequisites.
[E2](2026-12-26-vba-formulas-and-bulk.md) adds rectangular Value and Value2 transfers for Excel procedures.
[E3](2026-12-26-vba-named-ranges.md) adds fixed same-sheet names to both workflows.
[E4](2026-12-26-vba-range-arguments.md) adds read-only numeric range arguments to reviewed formula chains.
[E5](2026-12-26-vba-range-navigation.md) adds bounded range navigation to confirmed procedures.
[E6](2026-12-26-vba-cross-sheet.md) extends reviewed formula chains across worksheets.
[E7](2026-12-26-vba-listobjects.md) adds fixed Excel table ranges and reviewed structured column references.
[E8](2026-12-27-vba-search-and-lookups.md) adds directional navigation, text search and exact numeric lookups.
[E9](2026-12-27-vba-text-lookups.md) adds exact text keys for product and order lookups.
[E10](2026-12-27-vba-conditional-aggregates.md) adds conditional totals and counts to procedures and reviewed chains.
[E11](2026-12-27-vba-conditional-statistics.md) adds conditional averages, minimums and maximums to both workflows.
[E12](2026-12-27-vba-index-xlookup.md) adds numeric INDEX and exact XLOOKUP to buttons and formula chains.
[E13](2026-12-27-vba-sumproduct.md) adds SUMPRODUCT and weighted averages to both workflows.
[E14](2026-12-27-vba-worksheet-rounding.md) adds worksheet rounding for invoice buttons and reviewed formula chains.
[E15](2026-12-27-vba-range-statistics.md) adds range averages, minima, maxima and numeric counts to both workflows.
The synthetic corpus in `tests/helpers/vba-cases.ts` covers twenty-four button workflows (95 inputs)
and twenty-five formula workflows (103 inputs). Each workbook has a fixed hash.
[V1](../../../validation/vba-native/2026-12-27/REPORT.md) compares the worker with Excel for Mac 16.118.1.
Of 44 worksheet formulas, 40 matched exactly, three differed and one differed beyond 15 significant digits.
Four date analogues are reported separately.
[V2](../../../validation/vba-native/2026-12-27/V2.md) fixes all three arithmetic differences. Of 44 worksheet formulas,
43 match exactly and one differs beyond 15 significant digits. [V3](../../../validation/vba-native/2026-12-27/V3.md) preserves binary64 results across formula cells and matches all 44 worksheet probes. [V4](../../../validation/vba-native/2026-12-27/V4.md) brings ordinary worksheet recalculation into line with the measured arithmetic rules, including raw references, criteria and exact lookups. [V5](../../../validation/vba-native/2026-12-27/V5.md) replays 8,027 numeric grid results and 24 controls offline. Native VBA comparison and release review remain open.
[V6](../../../validation/vba-native/2026-12-28/V6.md) records OfficeView outcomes for 198 inputs. All 49 workflows await independent native VBA results.
[V7](../../../validation/vba-native/2026-12-28/V7.md) checks overflow in literal Integer arithmetic against Microsoft's documented example.
[V10](../../../validation/vba-native/2026-12-28/V10.md) extends these checks to declared Integer values, adds numeric assignment conversions and recognizes currency formats in procedure reads.
[V8](../../../validation/vba-native/2026-12-28/V8.md) extends the Chrome sandbox checks and removes two legacy worker filesystem globals. Browser coverage and native comparisons remain partial.
[V9](../../../validation/vba-native/2026-12-28/V9.md) compares selected business results with a macro-free worksheet. Native VBA results remain pending.
[V11](../../../validation/vba-native/2026-12-28/V11.md) adds ASCII case conversion, binary search and replacement, and splitting and joining String arrays.
[V12](../../../validation/vba-native/2026-12-28/V12.md) adds bounded error handlers for selected calculations in the isolated worker.
[V13](../../../validation/vba-native/2026-12-28/V13.md) supports single-key sorts, one exact row filter and separately confirmed recalculation of a selected dependent formula.
[V14](../../../validation/vba-native/2026-12-28/V14.md) extends sorting to three keys and adds compound filters, visible-cell loops and clearing filters without losing edits.
[V15](../../../validation/vba-native/2026-12-28/V15.md) adds local Range references and explicit handling of Find misses.
[V16](../../../validation/vba-native/2026-12-28/V16.md) extends confirmed recalculation to multiple dependent outputs in one transaction.
[V17](../../../validation/vba-native/2026-12-28/V17.md) supports sorting, filtering and editing visible rows in a fixed table.
[V18](../../../validation/vba-native/2026-12-28/V18.md) records 37 macro-free Excel controls alongside worker results. Native VBA comparisons remain pending.
[V19](../../../validation/vba-native/2026-12-28/V19.md) adds visible-column subtotals to procedures and compares them with a filtered Excel worksheet.
[V20](../../../validation/vba-native/2026-12-28/V20.md) adds separately confirmed formula recalculation over visible rows.
[V21](../../../validation/vba-native/2026-12-29/V21.md) adds numeric comparisons and blank checks to procedure filters.
[V22](../../../validation/vba-native/2026-12-29/V22.md) extends filtered subtotal review to a separate dashboard sheet.
[V23](../../../validation/vba-native/2026-12-29/V23.md) compares seven filters and cross-sheet dashboard results with Excel.
[V24](../../../validation/vba-native/2026-12-29/V24.md) recalculates visible formula inputs and their filtered dashboard outputs together.
[V25](../../../validation/vba-native/2026-12-29/V25.md) counts nonblank visible cells and checks the result against Excel.
[V26](../../../validation/vba-native/2026-12-29/V26.md) checks calculated order totals and visibility against a macro-free Excel capture.
[V27](../../../validation/vba-native/2026-12-29/V27.md) recalculates verified same-row products in a filtered table and compares the browser results with V26.
[V28](../../../validation/vba-native/2026-12-29/V28.md) checks multi-column and repeated references against 72 filtered Excel results.
[V29](../../../validation/vba-native/2026-12-29/V29.md) adds combined subtotals to procedures and filtered worksheet reviews, preserving repeated references.
[V30](../../../validation/vba-native/2026-12-30/V30.md) captures discounted invoices and tax on rounded net amounts in a macro-free Excel workbook.
[V31](../../../validation/vba-native/2026-12-30/V31.md) recalculates same-row column dependencies in filtered reviews and compares the resulting invoice with V30.
[V32](../../../validation/vba-native/2026-12-30/V32.md) records invoice controls at several order counts.
[V33](../../../validation/vba-native/2026-12-30/V33.md) reuses verified calculated columns in a filtered batch.
[V34](../../../validation/vba-native/2026-12-30/V34.md) extends the macro-free Excel controls to 1,000 orders.
[V35](../../../validation/vba-native/2026-12-30/V35.md) recalculates 250 visible invoices.
[V36](../../../validation/vba-native/2026-12-30/V36.md) records a filtered 1,000-order table in Excel.
[V37](../../../validation/vba-native/2026-12-30/V37.md) recalculates 250 visible orders from that 1,000-order table.
[V38](../../../validation/vba-native/2026-12-31/V38.md) adds explicit review of all orders without filtering.
[V39](../../../validation/vba-native/2026-12-31/V39.md) extends the review to 500 orders.
[V40](../../../validation/vba-native/2026-12-31/V40.md) checks 3,000 calculated cells and six outputs for 1,000 orders.
[V41](../../../validation/vba-native/2026-12-31/V41.md) checks worker and viewer recordings from one build against the saved controls and reports native VBA evidence separately.
[V47](../../../validation/vba-native/2026-12-31/V47.md) expands the optional browser comparison to 50 button and 50 function workflows.
[V48](../../../validation/vba-native/2026-12-31/V48.md) compares all 300 inputs against macro-free Excel worksheet calculations. Native VBA results and independent holdout coverage remain pending.
[V49](../../../validation/vba-native/2026-12-31/V49.md) checks enforcement of the isolated worker's browser policy and forbidden names.
[V57](../../../validation/vba-native/2026-12-31/V57.md) checks source viewing across seven macro-enabled formats, including paged spreadsheet access, in two browser engines.
[V60](../../../validation/vba-native/2027-01-01/V60.md) makes decimal filters follow two measurements from Excel.
[V61](../../../validation/vba-native/2027-01-01/V61.md) reads macros saved by Traditional Chinese Excel for Mac, code page 10002, against the Mac's own table.
[V62](../../../validation/vba-native/2027-01-01/V62.md) does the same for Japanese, Korean and Simplified Chinese, code pages 10001, 10003 and 10008.
[V63](../../../validation/vba-native/2027-01-01/V63.md) records Excel for Windows' own VBA results for all 300 business inputs, including the 96 Excel for Mac could not run.

The slideshow catalogue permanently excludes automatic execution. “Where the code stands” is historical.

**What shipped differs from the stages below in four places:**

- There is no separate `macros-not-run` diagnostic on the document: `doc.macros` is the report. `macros-not-run` is
  the stream manifest's notice code.
- A macro sheet was found to be read as a worksheet (its macro formulas shown as cells and passed to the formula
  engine). It is now an empty tab with a `macro-sheet` diagnostic, in the resident parser and the paged importer.
- The macro line is not dismissible; it uses the existing notice line. `macroNotice={false}` hides it.
- The paged worker now returns the same macro report as the resident parser. Its shell document drives the
  interactive notice and `onMacros` once per open. Macro sheet tabs remain empty.

**Goal:** Open macro-enabled files, report their macros and let a person inspect unlocked VBA source.
XLM sheets remain inert. The server never runs macros or offers a source panel.

## Where the code stands

Read from the code; none of it is covered by a test, and no macro-enabled fixture exists in the repository.

- **Client detection works by accident.** `detectAndParse` (`src/components/loadOfficeSource.ts:59-65`) and
  `classifyContentTypes` (`src/core/package-sniff.ts:39-48`) look for `wordprocessingml.document.main`,
  `spreadsheetml.sheet.main` and `presentationml.presentation.main`. A macro-enabled main part has another type
  (`application/vnd.ms-word.document.macroEnabled.main+xml`, `…ms-excel.sheet.macroEnabled.main+xml`,
  `…ms-powerpoint.presentation.macroEnabled.main+xml`), so these files reach a parser only through the part-name
  fallback.
- **The server refuses them.** `admit` (`server/src/policy.ts:41`) requires the exact macro-free content type, so
  `.docm`, `.xlsm` and `.pptm` end as `unsupported-format`. Templates (`.dotx`, `.xltx`, `.potx`) and shows (`.ppsx`)
  are refused the same way.
- **Nothing reports macros.** No document model has a field for them and the viewer shows nothing. `vbaProject.bin`
  is only byte-counted (`src/xlsx/storage/admission.ts:33`).
- **One binding is already refused out loud.** A PowerPoint `ppaction://macro` link is a diagnosed refusal
  (`src/slideshow/read/links.ts`). The other bindings are ignored silently: the `macro=""` attribute on spreadsheet
  drawing shapes, form-control buttons, and Word `MACROBUTTON` fields.
- **Unknown.** What `parseXlsx` does with a workbook `<sheet>` whose relationship is an Excel 4.0 macro sheet or a
  dialog sheet (`src/xlsx/parse.ts:306`), and what a cell shows when its formula calls a VBA function.

## Stages

These are the original stages. The separate execution roadmap starts with the source viewer.

### Stage 0: open them on purpose (small)

- Both classifiers name the macro-enabled, template and show content types explicitly. The part-name fallback stays
  as the last resort.
- `src/testdata/ooxml-builders.ts` gains a macro-enabled variant: the main content type, a `vbaProject.bin` part
  (`application/vnd.ms-office.vbaProject`) and its relationship
  (`http://schemas.microsoft.com/office/2006/relationships/vbaProject`).
- Tests: `.docm`, `.xlsm`, `.pptm`, `.dotm`, `.xltm`, `.potm` and `.ppsm` each parse to the same model as the
  macro-free fixture. The large-source path and the 64 KiB prefix hint classify them the same way.
- Macro sheets and dialog sheets: pin today's behaviour with a test, then make them a skipped tab with a diagnostic,
  never a worksheet.
- A cell whose formula calls a VBA function shows its saved value. Pin it with a test.
- The demo and site file pickers accept the new extensions; README "Current coverage" lists them.

### Stage 1: detect and report (medium)

- A shared model on all three documents:

  ```ts
  interface MacroInfo {
    kind: 'vba' | 'xlm'
    part: string            // e.g. 'xl/vbaProject.bin'
    bytes: number
    signed: boolean         // a vbaProjectSignature part exists; the signature is not verified
    bindings: Array<{ where: string; name: string }>   // what in the document points at a macro
  }
  ```

  `doc.macros?: MacroInfo[]`, plus one `macros-not-run` diagnostic per document.
- Bindings collected: spreadsheet `macro="…"` on `xdr:sp`, `xdr:pic` and `xdr:graphicFrame`; form-control
  `FmlaMacro` in legacy VML; defined names marked as macros; Word `MACROBUTTON` fields and `word/vbaData.xml`;
  PowerPoint `ppaction://macro` (already read).
- The viewer shows one quiet, dismissible line: "This file contains macros. They are not run." A prop hides it and a
  callback hands `MacroInfo[]` to the host. It follows the existing theme tokens.
- Detection reads the package directory and XML only. It never opens `vbaProject.bin`.

### Stage 2: read the VBA source (Stage A)

The **Macros** button loads the reader on request. Its local reader is held outside the serializable document.
Detached models without that handle and ambiguous multiple projects have no panel. A paged shell requires the
worker report from #207. The reader checks the PROJECT markers for unrestricted access, no password and visibility
before decompressing the directory or reading modules. Missing or ambiguous protection metadata withholds source.
Procedure flags are textual hints only. No source is evaluated. The panel honours copy restrictions.

Limits include 16 MiB per compound file, 4096 directory slots, one visit per sector, 256 KiB of PROJECT metadata,
1 MiB of decompressed directory records, 8192 length-delimited records, 256 modules, 1 MiB of source per module
and 4 MiB of source in total. Unknown encodings, malformed streams and unsupported records fail closed.
See [MS-CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/60fe8611-66c3-496b-b70d-a504c94c9ace),
[MS-OVBA directory](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/3d07f2c3-dee0-4ae3-b91f-3e32b789c534),
[compression](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/4742b896-b32b-4eb0-8372-fbf01e3c65fd)
and [project password](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/79685426-30fe-43cd-9cbf-7f161c3de7d8).

Original scope

- A lazily loaded module, kept out of the main entry, parses `vbaProject.bin`: the compound file container
  (MS-CFB), then the `dir` stream and module streams with their compression and code page (MS-OVBA).
- It returns each module's name, type (standard, class, document, form) and source text, and flags the procedures
  Office would run by itself (`AutoOpen`, `Document_Open`, `Workbook_Open`, `Auto_Open`, `Auto_Close`).
- Bounds, because this is a new binary parser over untrusted bytes: caps on container size, sector-chain length
  (with cycle detection), stream count and decompressed size; a typed refusal past any cap; a fuzz test.
- A read-only "Macros" panel lists the modules and shows the source in a monospace view. Copying from it obeys the
  existing copy protection.
- Not read: compiled p-code, form layouts, the signature's validity.

### Stage 3: server streaming (medium)

- `admit` accepts the macro-enabled, template and show content types.
- The visible-only projection strips VBA, signatures, Word VBA data and XLM sheets. Full policy retains the original
  package. Both show the notice. Neither exposes the source viewer or execution.

## Decisions

1. Show source as text for unlocked projects only.
2. Withhold protected projects. There is no password prompt or unlocking path.
3. Excel execution comes first, with equal priority for buttons and formula functions. Word and PowerPoint follow later.

## Out of scope for Stage A

- Executing, evaluating or emulating macros.
- The binary formats (`.xlsb`, `.doc`, `.xls`, `.ppt`) and add-ins (`.xlam`, `.ppam`).
- Drawing ActiveX controls.
- Editing or removing macros and saving the file.

## Risks

- **Fixtures.** A real `vbaProject.bin` can only be authored in Office. Stages 0, 1 and 3 need only a placeholder
  part; Stage 2 needs captured files from Word, Excel and PowerPoint, on Windows and Mac.
- **Parser surface.** Stage 2 adds a container parser fed by untrusted input. The bounds above are part of the
  stage, not a follow-up.
- **Bundle size.** The Stage 2 module must stay a separate chunk; the size check in CI should cover it.
