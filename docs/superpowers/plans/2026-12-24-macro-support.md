# Macro Support Plan

**Status:** Stages 0, 1 and 3 are implemented with the recommended answers to the three decisions (no source viewer
yet; server strips and says so). Stage 2 is not started. "Where the code stands" describes the code before this work.

**What shipped differs from the stages below in four places:**

- There is no separate `macros-not-run` diagnostic on the document: `doc.macros` is the report. `macros-not-run` is
  the stream manifest's notice code.
- A macro sheet was found to be read as a worksheet (its macro formulas shown as cells and passed to the formula
  engine). It is now an empty tab with a `macro-sheet` diagnostic, in the resident parser and the paged importer.
- The macro line is not dismissible; it uses the existing notice line. `macroNotice={false}` hides it.
- The paged worker now returns the same macro report as the resident parser. Its shell document drives the
  interactive notice and `onMacros` once per open. Macro sheet tabs remain empty.

**Goal:** A macro-enabled Office file opens exactly like its macro-free sibling, the viewer says that it carries
macros, a host can read what is there, and nothing in it ever runs.

**Not a goal:** running VBA or Excel 4.0 (XLM) macros. The slideshow catalogue already lists this as
`never:macro` (`src/slideshow/catalogue.ts:2357`), and this plan keeps it there for every format.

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

Each stage ships on its own. Stages 0, 1 and 3 are the recommended scope; Stage 2 is the expensive one.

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

### Stage 2: read the VBA source (large, optional)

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
- The projection drops `vbaProject.bin`, `vbaData.xml`, the signature part and macro sheets, and records a
  `PolicyDiagnostic` for each. The client never receives macro bytes.
- The stream manifest carries a `macros` flag so the remote viewer shows the same Stage 1 line.
- With Stage 2: the source panel is off for streamed documents unless a server hook allows it.

## Decisions needed

1. **Is the source viewer (Stage 2) wanted?** Recommended: ship Stages 0, 1 and 3 first and treat Stage 2 as its own
   project. Opening and labelling the files covers most of what a viewer needs; a VBA reader is a new binary format.
2. **Projects locked for viewing.** VBA's password lock does not encrypt the source, so Stage 2 could show it.
   Recommended: report `protected: true` and withhold the source.
3. **Server policy.** Recommended: strip the macros and say so. The alternative is to keep refusing the upload, with a
   clearer error code than `unsupported-format`.

## Out of scope

- Running any macro, in any sandbox.
- The binary formats (`.xlsb`, `.doc`, `.xls`, `.ppt`) and add-ins (`.xlam`, `.ppam`).
- Drawing ActiveX controls.
- Editing or removing macros and saving the file.

## Risks

- **Fixtures.** A real `vbaProject.bin` can only be authored in Office. Stages 0, 1 and 3 need only a placeholder
  part; Stage 2 needs captured files from Word, Excel and PowerPoint, on Windows and Mac.
- **Parser surface.** Stage 2 adds a container parser fed by untrusted input. The bounds above are part of the
  stage, not a follow-up.
- **Bundle size.** The Stage 2 module must stay a separate chunk; the size check in CI should cover it.
