# Changelog

All notable changes to officeview are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project uses [semantic versioning](https://semver.org/spec/v2.0.0.html).

Note: releases up to and including v0.3.0 predate this file and are recorded only
in git history.

## [Unreleased]

### Added

- **Stream server: a package and a command.** `bun run build:server` builds `@officeview/stream-server` into
  `server/dist/`: the server bundled with the library source, its fonts and its types, with no checkout needed to
  run it. It has an `officeview-server` command (`serve`, the default; `check`, which looks at the settings, fonts,
  ffmpeg and the audit store and exits; `detect`, the investigator tool; `version`) and a library entry,
  `createStreamServer({ authorize, resolveDocument })`, for a host that runs it inside its own Bun service. Bun
  only. Not published yet.
- **A stream viewer rides out a server restart.** When the server shuts down (close code `1012`), no longer
  holds a session it is asked to resume, or cannot be reached to resume, the viewer opens a new session from the same source by itself, once, and
  reports `reopened` through `onStreamNotice`. `StreamSessionError.reopen` marks such an end.
- **Stream server: JSON logs.** `OV_LOG_FORMAT=json` writes one object per line (`ts`, `level`, `component`, `msg`).
- **Stream server: health, metrics and a clean shutdown.** `OV_METRICS_PORT` opens a second port with `/healthz`,
  `/readyz` and Prometheus `/metrics`. On SIGTERM the server stops taking new sockets, serves open sessions for
  `OV_DRAIN_SECONDS` (default 30), closes the rest with code 1012 and exits. Each audit row now records the server
  version, and the image named in `OV_IMAGE`. See `server/README.md`.
- **Python cells can be run by the stream server, off by default.** With `OV_PYTHON=missing` or `OV_PYTHON=always` and `OV_PYTHON_RUNNER` set to the socket of the runner service (`ov-pyrunner`), a workbook's Python in Excel cells are run in the runner's sandbox, never in the stream server and never in the browser. The first viewer sees the saved results with a line saying Python is running; when the run ends the viewer opens the document again and shows the fresh results, with the formulas that read them recalculated. Later viewers get the fresh results at once. `OV_PYTHON` with no runner refuses to start.
- `policy.python: false` in an `authorize` decision shows that viewer the saved results. It can only narrow.
- The audit row of a session records what it was shown and, for fresh results, the run: mode, sandbox kind, version and image, how many cells ran, were replaced, failed and differ from the saved results, the time, and why it ended early. No script text and no cell value is recorded.
- The viewer sends the `python@1` feature with the sheet features and understands one new server message, `python-state`. Either side can be upgraded first: an older viewer or an older server shows the saved results.
- Notice lines for a running, finished and partly finished run, in seven languages. `pythonNotice={false}` hides them.

### Known limits of running Python cells

- **Not for production yet.** The sandbox has automated escape tests, but it has not had its isolation review by a second person, and the Kubernetes backend is not built. Leave `OV_PYTHON` off outside a test deployment.
- A picture or an object from a fresh run is not drawn: that cell keeps what the file saved, and the line says the results are mixed.
- A chart, a sparkline or a picture that reads Python cells is drawn from the saved results.
- `xl()` reads cells and ranges. A table, a defined name or a connection is an error in the script.
- For a viewer with the `visible-only` policy, a script cannot read a cell that lies under a drawing (the cells whose values search and copy also withhold), nor any cell of a sheet whose coverage cannot be worked out: that read is an error in the script.
- A formula that tests a Python error value such as `#PYTHON!` with `ISERROR` sees text. This is also true of saved results.

## [0.16.0] - 2027-01-02

### Upgrading from 0.15.0

No export, prop or message id is removed, but a host on 0.15.0 will see these changes.

- **Touch selection starts with a hold.** A finger dragged across a page scrolls and no longer selects text; a hold or a double tap selects. Mouse selection is unchanged. This closes the known issue of 0.15.0.
- **A workbook with Python in Excel cells shows a notice line and a Python button.** `pythonNotice={false}` hides both. No Python runs.
- **Two fingers on a streamed document zoom the document**, where they used to start the browser's own page zoom.
- **Streamed page images and sheet tiles arrive as lossless WebP.** The viewer and the server can be upgraded in either order, and `streamImages="png"` keeps PNG.
- **Hosts that run the stream server:** the per-session memory limit is 128 MiB (was 96 MiB). A resume is refused unless it comes from the path and query its session was opened with. `detect` cannot trace a sheet tile served by an older build and says so. The new settings (`OV_AUTH_URL`, `OV_HOOKS`, `OV_TRUSTED_PROXIES`, `OV_WORKERS`, `OV_MAX_SOCKETS`, `OV_RENDER_CACHE_MB`, `OV_DOCUMENT_CACHE_MB`) are optional: unset, the server runs as it did.

Not in this version: running Python cells. The repository holds the first parts of it (the run plan, the runner protocol and the Python side under `server/python`), but nothing starts them, and the npm package holds no code for it.

### Added

- **Stream server: settings for running it as it ships.** `OV_AUTH_URL` (with `OV_AUTH_SECRET` and `OV_DOC_HOSTS`)
  asks your own app who may view and where the document is, and `OV_HOOKS` loads a hooks file from a path, so the
  server no longer has to be edited to connect a sign-in. `OV_TRUSTED_PROXIES` records the reader's address behind a
  gateway. `OV_WORKERS`, `OV_MAX_SOCKETS`, `OV_RENDER_CACHE_MB` and `OV_DOCUMENT_CACHE_MB` size a process. Each
  refuses a bad value at start, and the callback refuses the session on any failure. See `server/README.md`.
- **Python cells are recognised.** A workbook with Python in Excel cells shows one line, "This workbook contains Python. Saved results are shown." (`pythonNotice={false}` hides it), and reports the cells as `python` on its document: the part, the start-up code, each script, and each cell with its script, return kind and references, in calculation order. No Python runs. A cell shows the result the file saved. A cell that holds a Python object shows the text Excel shows, such as `DataFrame`, and its entry carries the saved card: the type, the text form, the table preview or the plot's picture part. A Python cell with no saved result stays empty instead of showing `#NAME?`. A plot saved as a picture inside its cell is drawn in that cell, fitted with its own proportions. `PYTHON_NOTICE`, `PythonInfo`, `PythonCell` and `PythonResult` are exported. A **Python** button beside the viewer opens a read-only panel with the start-up code, each cell's code and its saved card: the table preview or the plot. Copying from it follows `allowCopy`. Large workbooks opened by the worker do not report `python` yet.
- **Selecting text by touch in Word, PowerPoint and Excel pages.** Press and hold a word to select it, then drag to
  extend the selection. A finished selection has a handle at each end, a loupe shows the text under the finger while
  an end moves, and a menu stands beside the selection: Copy, Select all, Find (searches the document for the
  selected text) and, where the browser can share, Share. After Select all the menu stays in view. Near the top or
  bottom edge the pages scroll under the finger. A double tap still selects a word. A swipe that starts without a
  hold scrolls as before. A tap outside the viewer clears the selection too.
- **Find with an on-screen keyboard.** While the keyboard is up, a match that would land under it is brought into
  the part of the page still in view, and the Find field is scrolled back into sight if the keyboard or the page
  hides it. The pages get as much extra room to scroll as the keyboard covers, so a match on the last lines of a
  document, or on a short single page, comes up above the keys too (not while the page is zoomed in). Where the browser has no `visualViewport`, nothing changes.
- **Selecting text by touch in a streamed document.** Where the server allows copying, press and hold to start a
  selection under the finger and drag to extend it; the finished selection has the two handles, the loupe and a menu
  with Copy and Select all. A hold selects the word under the finger and a drag after it goes word by word: the
  server holds the text, so it finds the words (a `select` or `copy` range may carry `words: true`), and a hold away
  from any text selects nothing. The menu has no Find or Share. The server now places each letter where it is drawn:
  selection and search boxes in a streamed document no longer cut through letters (it placed the letters of a run
  at equal widths). Text with right-to-left letters on its page is placed as before. A tap elsewhere clears the selection. A finger that moves before the
  hold scrolls, where it used to start a selection.
- **Zoom in a streamed document.** Two fingers, or Ctrl/Cmd and the wheel, zoom a streamed document up to five times
  its opening size, about the point under the fingers, and the view then scrolls sideways too. Once the zoom rests,
  the pages in view are asked for again at the sharpest scale the server offers for that size; a page that leaves the
  view goes back to its first picture. The browser's own page zoom no longer starts from two fingers on the document.
- **Selecting a range by touch in the interactive spreadsheet viewer.** The selected cell has a handle on two
  corners; dragging one selects a range, and the sheet scrolls when the finger reaches an edge.

### Changed

- A finger dragged sideways across a page no longer selects text by accident: touch selection starts with a hold or a
  double tap. Mouse selection is unchanged.
- **Streamed page images and sheet tiles are sent as lossless WebP.** The pixels are the same as the PNG's, so text sharpness and both marks are unchanged. With both marks on, a page image is about 60 % of its former size and a sheet tile 34 to 47 %, and the server spends about half the CPU preparing each one. The browser asks for it in its HELLO (`raster-webp@1`); an older server ignores that and sends PNG, and an older browser never asks, so either side can be upgraded first. Print pages, speaker notes and slide show layers stay PNG. `<OfficeFile streamImages="png">` keeps PNG.
  The WebP encoder needs about seven times the image's size in memory, which the server now counts against its
  limits and releases after a large image. **The stream server's per-session memory limit is raised from 96 MiB to
  128 MiB** so that a Letter or A4 page on a high-density screen (about 120 MiB to encode) still goes out as WebP;
  one session can now hold a quarter of the server's 512 MiB encode memory, where it could hold 3/16. An image over
  about 3.7 megapixels (a Legal page at high density) is sent as PNG. The viewer checks that the browser decodes lossless WebP
  before asking for it, and gives up the check after two seconds.
- **The visible mark on streamed sheet tiles repeats exactly.** Its copies now sit on a lattice whose spacing is rounded to whole pixels (under one pixel per step, so far from the sheet origin a copy sits some way from where it was, and its position against the cells shifts between zoom levels), so every copy has the same pixels and a tile's encoder stores the text once. A sheet tile rendered before this change is not reproduced pixel for pixel by this version, so `detect` cannot trace a leaked sheet tile served by an older build. Delivery records now carry the renderer version of the build that wrote them, and `detect` answers "served by another version of the server" for such a tile, where a tampered or drifted record still reads as a mismatch. Pages and slides are unaffected.

## [0.15.0] - 2027-01-01

### Upgrading from 0.14.0

No export or prop is removed, but a host on 0.14.0 will see these changes.

- **The default look and the chrome are new.** The identity bar is 56 px (was 40) and the band under the pages 64 px (was 24), so pages get less height. Selection and Find follow the accent. Host overrides of any `--ov-color-*` token still win.
- **A viewer given neither `theme` nor `accent` follows the reader's stored Appearance choice.** Set both props to keep control. `showAppearance={false}` only hides the picker: a choice already stored still applies.
- **Line and page breaks move in Word, RTF and ODT files.** Widow control, first-line indents and list markers now follow Word in every language, so page counts can change.
- **Print goes through a PDF, and an Excel sheet prints as paper pages** on the sheet's own paper settings, not as one image.
- **Number filters and the `ROUND` family follow Excel at 15 significant digits.** A few cells and filtered rows differ from 0.14.0.
- **`motion` is pinned to `15.0.3`.** A host on another `motion` version ships two copies.
- **The message id `errors.notOpened` is gone.** While the package is below 1.0 a message id may change in a minor version.
- **Hosts that enable `allowMacroExecution`:** copy the new `officeview/macro-worker` file to `/officeview-vba.js` in the same deploy as the viewer. The macro wire format is version 8, and a worker and viewer of different versions refuse each other's runs.
- **Hosts that pass their own `viewerWorker`:** deploy the worker and the viewer together.

Known issue: on a phone, text can be selected only by a double tap. Selecting by dragging, and a magnifier, are planned for the next version.

### Added

- **Regional settings for workbook contents (`region`).** `<OfficeFile>`, `useOfficeFile`, `loadOfficeFile` and `parseXlsx` take a `region`, separate from `locale`: `en-US` (default), `en-GB`, `zh-TW`, `zh-CN`, `zh-HK`, `ja-JP`, `ko-KR`, `de-DE` or `es-ES`. It sets what Excel takes from the computer's region: the built-in date, time, currency and accounting formats, the decimal, thousands and date separators of every number format, the system long date and time, the words for AM and PM in East Asian regions, the order of a text date in `DATEVALUE` and `DAYS`, and the format a macro's Currency write gives a cell. Every region is checked against Excel for Windows running under it, and Taiwan includes the Republic of China calendar formats. `TEXT` reads its format string in the region's notation (`TT.MM.JJJJ` and `0,00` under Germany, `dd/mm/aaaa` under Spain) and knows General by its local name. A workbook's chart labels follow its region. A streamed document is drawn by the server, which takes its region from `OV_REGION`. Charts in Word and PowerPoint files, and formulas inside conditional formatting rules, stay `en-US`. With the paged viewer worker, deploy the worker and viewer together.
- Number formats now show `aaa` and `aaaa` (local weekday names, East Asian regions), `mmmmm` (the month's first letter), the system long date and time (`[$-F800]`, `[$-F400]`) and the `上午/下午`, `午前/午後` and `오전/오후` markers. A format with an explicit German, Spanish or Taiwanese language tag (`[$-407]`, `[$-C0A]`, `[$-404]`) uses that language's month and weekday names; they were English before.
- Built-in currency and accounting formats saved without a format code (ids 5 to 8 and 41 to 44) are shown as currency. They were shown as plain numbers.

- The VBA source panel can now display unlocked projects that have an unused zero flag at the end of a compressed chunk, even when another chunk follows. Execution checks still reject those projects.

- Find text across readable VBA modules in local workbooks, documents and presentations. The source panel adds the message IDs `macros.find`, `macros.next`, `macros.previous`, `macros.noMatches` and `macros.location` (name, line).

- **The interface is translated (`locale`, `messages`).** `<OfficeDoc>`, `<OfficeFile>` and `useOfficeFile` now also translate pivot tables, slicers and timelines (menus, field list, dialogs and refusals), the slideshow, local and streamed, and Presenter View. The two props are no longer experimental: while the package is below 1.0 a message id may change in a minor version, and this file will say so. A running show keeps the language it started in, and the presenter clock follows `locale` when it is set. Claude wrote every translation and read each message again to correct it; no native speaker has reviewed one, and the README says so for each language. The card painted where a chart cannot be drawn and the labels of a timeline follow the language too, on screen, in a show and in print; on streamed pages, which the server paints for all readers at once, they do not. The panel that runs macros is translated too, with the message ids `macroRun.*`; the names of VBA and worksheet functions, a fault's technical name and the text a macro shows stay as they are. Without these props nothing changes.
- **The assistant in the reader's language (`@officeview/assistant/ui`).** `<OfficeAssistant>` follows the `locale` of the viewer it is in or beside, or takes its own `locale` and `messages`; `title` and `placeholder` still win. Each language is a file of its own in the package, loaded on demand. `<Pencil>` takes a `label`. The agent's replies, the tools and `describeStep` stay as they are.

- Confirm the active cell and a selected rectangle before using `ActiveCell` and `Selection` in an Excel procedure. Procedure projects reserve both names. Deploy the worker and viewer together.
- Excel macro confirmations preserve repeated spaces in workbook names, sheet names and direct function arguments. Quoted text shows invisible characters such as direction controls as escapes. The underlying values stay unchanged.
- Excel procedures can qualify a literal worksheet name or index with `ThisWorkbook`. That name is reserved in procedure projects.
- Review and recalculate an entire invoice table after a procedure edits its inputs, without applying a filter.
- Add explicit `CDbl`, `CBool` and `CStr` conversions in confirmed procedures and pure functions. The worker reserves these three names.
- Recalculate a filtered invoice dashboard for 250 visible orders out of 1,000. Review shows the visible and full cell counts for large calculated subtotal ranges.
- Filter verified tables with up to 1,000 data rows and 8,192 cells including headers. Sorting and ordinary range filtering keep the 4,096-cell limit.
- Review up to 3,000 calculated table cells in one batch, enough for Gross, Net and Tax on 1,000 orders with or without a filter. A two-column SUBTOTAL can include all 2,000 Net and Tax amounts.
- Read multi-cell ranges into a local `Dim data As Variant` when the procedure uses the value as a two-dimensional array.
- Recalculate discounts and tax in dependent table columns alongside visible dashboard totals.

- Compare invoice calculations and dashboard totals with Excel, including filtered and unfiltered controls up to 1,000 orders.

- Calculate filtered subtotals across multiple columns or ranges and review overlaps before recalculation.

- Added 72 Excel comparisons for filtered subtotals across adjacent, separate and overlapping ranges.

- Recalculate visible Price × Quantity table columns and their dashboard subtotals together after reviewing a filter.

- Added a replayable Excel control for filtered subtotals over calculated table columns.

- Count nonblank visible cells with SUBTOTAL codes 3 and 103 in procedures and reviewed worksheet formulas.

- Recalculate visible line formulas with filtered subtotals and publish the reviewed inputs and dashboard results together.

- Compare seven OfficeView filters and their dashboard totals with rows selected by Excel for Mac in a macro-free workbook.

- Review filtered subtotals on a separate Excel dashboard and recalculate related formulas on both sheets in one confirmed action.

- Filter Excel rows by numeric comparisons, blanks or nonblanks in a confirmed procedure. Combine thresholds on one field or narrow the results across several fields.

- Review and recalculate visible SUBTOTAL formulas and their dependents while a procedure filter is active. Clearing the filter restores the previous formula results and keeps procedure edits.

- Excel procedures can use `WorksheetFunction.Subtotal` to sum, count, average or find the minimum and maximum of a visible data column.

- Added an offline comparison of 37 isolated worker cases with macro-free Excel worksheet controls covering row order, visibility, lookup, rounding and conversion.

- Confirmed Excel procedures can sort a single fixed table, filter its rows and edit the visible cells of a data column. Table headers remain read-only.

- Excel procedures can keep Range references in local variables, release them with `Set … = Nothing` and handle a missing `Find` result with `Is Nothing`.
- Confirmed Excel procedures and custom functions support `UCase`, `LCase`, `InStr`, `Replace`, `Split` and `Join`. These six names are now reserved. Case conversion is limited to ASCII.
- Excel procedures can sort plain rectangles by up to three keys, combine exact filters across fields, edit visible cells and clear the filter while preserving edits. The names `xlAnd`, `xlOr` and `xlCellTypeVisible` are reserved in procedures. After a procedure edits an input, review and recalculate one dependent formula or a batch of formulas with their shared prerequisites. Deploy the viewer and worker together for protocol v7.
- Excel procedures and custom functions can handle selected calculation errors with `On Error`, `Err` and `Resume`. Protection and resource limits remain fatal. The names `Err` and `Resume` are reserved.
- Added VBA `Integer` declarations, checked arithmetic, `CInt` and `CLng`. Numeric assignments and `ByVal` arguments to Integer and Long now round ties to even and check for overflow. The conversion names are reserved.
- Excel procedures now read recognized currency cells through `.Value` at four decimal places. Use `.Value2` to keep the stored number. Deploy the viewer and worker together for protocol v6.

- Added optional typed viewer recordings and an offline comparison with owner-supplied Excel VBA results. Missing observations are reported by input and workflow.

- Added an offline comparison and opt-in Excel worksheet capture for 514 results across 198 business inputs. The generated workbook contains no macros.

- Added `bun run test:excel:precision` for offline comparison with a recorded Excel precision grid. An explicit `--excel` option recalculates the generated macro-free workbook on a Mac.

- **Accent themes (`accent`, `customAccent`).** The chrome takes one accent colour for primary actions, selected states, selection and Find on the page, and focus rings. Seven are built in (`red`, the default, `blue`, `silver`, `forest`, `amber`, `violet`, `teal`), each for light and dark; `accent="custom"` with `customAccent="#RRGGBB"` derives the hover, signal and pale tiers from one colour. The theme root carries `data-ov-accent`, and the four new custom properties `--ov-accent`, `--ov-accent-hover`, `--ov-accent-signal` and `--ov-accent-pale` are the contract a host overrides to brand the viewer. Switching accent or theme does not reload the document, move the layout or change the page's pixels.

- Macro buttons stay within the cell viewport. Clickable shapes follow row and column resizing and span frozen panes. Excel macro views preserve the last row and column on narrow or short screens when applying or resetting results.
- **Inspect VBA source** with the local viewer’s Macros button. Protected projects are withheld.
- **Experimental, opt-in Excel macros** for local interactive XLSM and XLTM workbooks. Deploy the isolated worker and set `allowMacroExecution` to offer individually confirmed procedures, shapes, buttons and direct formula functions. Changes stay in a resettable view. Applying or resetting results preserves the sheet, selection, zoom and scroll position. Later runs can read confirmed formula results. Hidden controls and ambiguous bindings are excluded. Automatic execution and operating-system automation are permanently excluded.
- **Excel formula chains** let you review and calculate a numeric output together with its prerequisites across visible sheets in the same workbook and local VBA functions. The review identifies the participating sheets and cells. One confirmation applies the entire result or keeps the previous view.
- **Read-only Excel range arguments** let a reviewed formula chain pass up to 1,024 numeric cells per rectangle to a VBA function. The review lists input ranges and formula cells before confirmation. Deploy the viewer and worker together.
- **Fixed Excel named ranges** work in confirmed procedures and formula chains. Buttons can update a named rectangle, and formulas can use named cells or total a rectangle with `SUM`.
- **Excel comparison harness** for contributors. Run `bun run test:macros:native` to compare synthetic worker results with archived Excel values. Only the explicit `--excel` option opens a temporary formula-only workbook in Excel for Mac.
- **Excel range statistics** add AVERAGE, MIN, MAX and COUNT to confirmed procedures and reviewed formula chains. Zero counts as a number. The review lists the functions and input ranges. Text entered by a macro stops these calculations to avoid guessing how Excel would convert it.
- **Excel invoice rounding** supports `ROUND`, `ROUNDUP` and `ROUNDDOWN` in confirmed procedures and reviewed formula chains. The review identifies the rounding rule for each affected cell. Worksheet `ROUND` rounds ties away from zero. VBA `Round` retains ties-to-even behavior. Deploy the viewer and worker together.
- **Excel weighted averages** can use `SUMPRODUCT` in confirmed procedures and reviewed formula chains. Procedures also support `WorksheetFunction.Sum` over one numeric rectangle. A zero divisor cancels the run and preserves the previous view. Deploy the viewer and worker together.
- **Excel price and discount lookups** support numeric `INDEX` results, nested `MATCH` and exact `XLOOKUP` in confirmed procedures and reviewed formula chains. Review the input ranges and any numeric fallback before confirming. Deploy the viewer and worker together.
- **Conditional averages, minimums and maximums** are available in confirmed Excel procedures and reviewed chains through `AVERAGEIF`, `AVERAGEIFS`, `MINIFS` and `MAXIFS`. An empty match cancels an average and returns zero for a minimum or maximum. Formula calls use the built-in names ahead of same-named VBA functions. Deploy the viewer and worker together.
- **Conditional totals and counts in Excel macros** let confirmed buttons and reviewed formula chains use `SUMIF`, `COUNTIF`, `SUMIFS` and `COUNTIFS` with numeric comparisons or exact text conditions. The review identifies the functions and input ranges before you run the calculation. Deploy the viewer and worker together.
- **Text lookups in Excel macros** let buttons and reviewed formula chains match product codes with `MATCH` and `VLOOKUP`. ASCII case is ignored, spaces and leading zeros are preserved, and results stay numeric. Deploy the viewer and worker together.
- **Excel search and exact lookups** let confirmed procedures use `Range.End`, `Range.Find`, `Row`, `Column` and numeric `WorksheetFunction.Match` and `VLookup`. Reviewed formula chains support exact numeric `MATCH` and `VLOOKUP`. A missing key discards all pending changes. Procedures now reserve `Rows`, `Columns`, the lookup roots and search constants. Deploy the viewer and isolated worker together for protocol version 3.
- **Excel tables** support confirmed VBA reads and edits through fixed `ListObjects` ranges. Reviewed calculations show the cells behind structured column references such as `Orders[Amount]`. Admitted headers are read-only. Deploy the viewer and isolated worker together.
- **Excel range navigation** lets confirmed VBA procedures process variable-sized batches with `Offset`, `Resize`, `UsedRange` and `CurrentRegion`.
- **Bulk Excel range transfers** let confirmed procedures read, transform and write two-dimensional Variant arrays or copy matching rectangles, including overlapping ranges.
- **Local VBA collections** let confirmed Excel procedures and formula functions append, look up, iterate and remove scalar values by position or key. The worker reserves `New` and `Nothing` and permits construction only of local collections.
- **Whole-day Excel VBA dates** support invoice due dates and aging with `DateSerial`, `DateAdd`, `DateDiff` and date parts. Confirmed actions can read and write supported date cells in 1900 and 1904 workbooks. Date function names such as `Year` and `Day` are now reserved. Deploy the matching worker with the viewer for the new request format.
- **Dynamic local VBA arrays** let confirmed Excel procedures and formula functions size a batch with `ReDim`, change the last upper bound with `ReDim Preserve`, and release storage with `Erase`. Fixed and dynamic arrays share the existing element limits.
- **Excel VBA `For Each` and `With`** let confirmed procedures iterate rectangular ranges and reuse a worksheet or range inside nested blocks. Procedures and direct formula functions can also iterate fixed local arrays. Each range loop accepts up to 4,096 cells.
- **Fixed local VBA arrays** support one or two dimensions, indexed reads and writes, `LBound` and `UBound` in confirmed Excel procedures and worksheet functions. Out-of-range access discards the run. Array and cell assignments resolve their destination after computing the value, including when a helper updates an index through `ByRef`.
- **Excel VBA `ByRef`** lets local helpers update one or more scalar variables in a confirmed action. References cannot target worksheet cells or leave the worker. Worksheet function inputs remain ByVal.
- **Excel VBA `Variant` and `Optional`** support scalar values, trailing ByVal arguments, literal defaults, `IsEmpty` and `IsMissing` in confirmed local workbook actions.
- **Excel VBA `Currency`** supports fixed-point amounts, `CCur` and round-to-even `Round` in confirmed procedures and custom functions. Overflow and lossy worksheet exports discard the run.
- **Excel VBA `Select Case`** in confirmed procedures and direct custom functions supports scalar literal lists, numeric ranges, `Is` comparisons and an optional fallback. Existing sandbox and consent limits apply.

- **`shaping` now covers charts.** With `shaping` on, the text of a chart in a Word document, a slide or a sheet (paged or in the interactive viewer) is measured and drawn by HarfBuzz in the fonts given: titles, axis titles and tick labels, data labels, legends, trendline labels and the labels of the newer chart kinds (treemap, sunburst, funnel). The chart is laid out with the same widths it is drawn with, so labels fit and centre as measured. Chart text is set without kerning or ligatures; text in a family the shaper has no font for, or with a character its fonts lack, stays with the browser.
- **Search highlights and selection follow the shaped glyphs.** With `shaping` on, a find highlight, a selection edge and a click land where each letter was drawn, not at an even share of the text's width: narrow and wide letters, ligatures, letter spacing and right-to-left runs are all placed by the shaper's own cluster positions. Covers Word text, shape and slide text, Excel cells on sheet pages, and the find highlight of a plain cell in the interactive sheet viewer. `TextShaper` gains an optional `carets(shaped)`; text the browser draws is placed as before.
- **`shaping` now covers the interactive sheet viewer (`interactiveSheets`).** Cell text, shapes and text boxes in the interactive viewer, resident and worker-backed, are measured and drawn by HarfBuzz in the fonts given, as on the sheet pages: the grid, double-click auto-fit of a column or row, and the viewer's print pages all use the same shaper, so a width that was measured is the width that is drawn. The viewer loads one shaper per workbook, with smaller caches than a painted page uses, and charges its fonts and caches to the viewer's main-thread memory budget; a shaper that does not fit is not used, the browser draws the text as before, and the viewer's load notices say so. Streamed workbooks, whose tiles are painted by the server, are not shaped.

- **Interface languages (`locale`, `messages`), experimental and unfinished.** `<OfficeDoc>`, `<OfficeFile>` and `useOfficeFile` take a `locale`: `en-US` (the default), `en-GB`, `zh-CN`, `zh-TW`, `zh-HK`, `ja`, `ko`, `de` or `es`. Translated so far: everything around Word and PowerPoint pages (toolbar, menus, search, thumbnails, the Appearance card, printing), streamed pages, the macro source panel, file errors, load notices and loading text, and spreadsheets, local and streamed: headers, tabs, Go To, sort, filter, resizing, copy, print, the status line, and what a screen reader hears about cells, conditional formats and charts. Still in English: pivot tables, slicers and timelines, the slideshow, the panel that runs macros, and the grey card painted where a chart cannot be drawn (on a sheet, the status line gives the reason in the chosen language). In a language other than English, a file that does not open is explained in a plain sentence; `Error.message` and the console stay in English. The message `errors.notOpened` is gone: a more exact one is used. The translations are drafts that no native speaker has reviewed. `messages` replaces single texts with the host's own; its ids may change in any release. A language loads on demand, and without these props nothing changes. The document's content, and the numbers and dates in cells, are never affected.

### Changed

- **A workbook in the large-file view prints.** A worker-backed workbook (on a phone that is most spreadsheets) used to refuse Print. Its active sheet now prints as paper pages from the viewer's own print frame: each page's rows are read from the worker, drawn the way the screen is drawn, and released before the next. The used range prints, on the sheet's own paper, orientation, scale and margins, up to the print page budget. A "Preparing pages to print…" line shows while the pages are read.
- **Print goes through a PDF.** Print (the button and Ctrl/Cmd+P) now writes the pages into one PDF, each at its own size, and prints that PDF from a hidden frame, in the page viewer, the interactive spreadsheet viewer and a streamed document. Page sizes travel with the job, so a page no longer depends on `@page` support or on how a browser fits an image to the paper. A browser that cannot print a PDF from a frame (phones and tablets, or a desktop browser with its PDF viewer off) prints as before. A long document that used to be refused as too large now prints at screen resolution instead.
- **An Excel sheet prints as paper pages.** A sheet used to print as one image of the whole sheet. It now prints on the sheet's own paper size, orientation, margins, scale and fit-to-page setting (Letter, portrait and Excel's default margins where the sheet sets none), broken between rows and columns, down then across. `Paintable` gains an optional `printPages()` that returns these pages for a sheet unit.

- The Appearance card says "Custom color" in American English, the default. `locale="en-GB"` keeps "Custom colour".
- The spreadsheet viewer says "Operation canceled.", "Copy canceled." and, to a screen reader, "Color scale" in American English, the default. `locale="en-GB"` keeps "cancelled" and "Colour scale". Descriptions of conditional formats follow the interface language, no longer the workbook's.
- The spreadsheet status line shows a refusal or a failure in full on a narrow screen, on more rows when it needs them; it used to end in "…". A query that timed out is named once when a sort or filter is refused for it. "Sizes were not restored: not enough memory…" replaces a garbled sentence.
- **Review fixes for the new chrome.** Below 820 px the dock sits at the left of the band, where a centred one ran under the zoom pill (a deck's Present controls were covered from 600 to about 700 px). A streamed spreadsheet now takes `title`, `showToolbar` and `showAppearance` for its identity bar, as a local one does. When `localStorage` refuses the write (denied or full), a mode or accent picked in the Appearance popover still applies, for this page only.
- **Zoom slider, tooltips and wider menus.** From a 1280 px pane the zoom pill has a slider (`Zoom`, 100% to the viewer's maximum in 10% steps, a tick at each 100%) that sets the same zoom the buttons step through. A control's `title` shows as an ink card under it on hover or keyboard focus, with its `aria-keyshortcuts` on a second, mono line; the card is decoration (`aria-hidden`), the `title` attribute is set aside only while the card shows, and touch shows none. Menus are 320 to 380 px wide (never wider than the viewport) with 48 px rows; rows on a touch screen keep their 44 px floor. The Find inspector's list follows the active match a render behind, so bringing a match into view never waits on the list. The eager-entry ceiling in `scripts/eager-budget.ts` moves from 38,720 B to 42,000 B (the entry was already past it; the appearance store and the spine's layout decision add about 1,450 B that must be eager).
- **The assistant follows the viewer's accent.** `<OfficeAssistant>` mounted inside a viewer takes that viewer's `data-ov-accent`, and a custom accent's colours, as it already took its theme; so do the in-show callout and the Pencil's cue marks in every state. Outside a viewer nothing changes. Its stylesheet's fallback colours (used only when no token is defined) are the Precision Paper defaults.
- **The presenter window follows the viewer's accent.** It took the viewer's theme but always the default accent; it now takes the accent too, a custom one included. A slicer with no style of its own draws a selected item on the accent with white text instead of a fixed light blue (a slicer style from the file is drawn as before, and timelines are unchanged). The page viewer's present notice has the error bar down its leading edge.
- **Appearance button (`showAppearance`).** The identity bar has a palette button: a popover with the mode (Light, Dark, System) and the accent (the seven built in, or Custom with a colour field). The choice is kept in `localStorage` under `officeview:appearance` and every viewer on the page follows it. **A viewer given neither `theme` nor `accent` now shows that stored choice** (else `system` and `red`, as before); a host prop always wins and its part is not offered, and with both set, or `showAppearance={false}`, there is no button. A custom accent, the host's or the reader's, passes a contrast guard: darkened until white text on it reaches 4.5:1, its signal tier lightened to 3:1 on the dark desk (`guardAccent` is exported).
- **Dialogs, notices and progress take the Precision Paper overlays.** Dialogs (and the Sort dialog's popover) carry a 5 px accent rule along the top; an in-dialog notice has a 5 px bar down its leading edge (the error colour for an error); the print notice is a slate toast; a running sort or filter shows an accent scan under its progress text (still with reduced motion); a primary button darkens to the accent's hover tier instead of fading. Roles, labels, text and keyboard behaviour are unchanged.
- **The page viewer has a spine and a Find inspector.** Page or slide thumbnails sit in a 220 px column on the left from a 1280 px pane (the pages are laid out in the remaining width, as in any narrower pane); below that the dock's new Pages button opens them over the pages, and compact layouts have none. While Find holds a query, a 344 px card at the top right lists the matches by page with Previous and Next; with `allowCopy={false}` it names a match by page and ordinal and shows none of its text. The column filter popover carries the same accent rule.
- **The page viewer's chrome is rearranged: an identity bar, a command dock and two pills.** The single top toolbar and the status line are replaced by an identity bar above the pages (the mark, the file name, an extension tag such as `.docx`, a View only chip and Find), a slate command dock under them (page navigation, Copy, Print and the Present primary button) and, beside the dock, a status pill and a zoom pill. The dock sits over a band of the desk with its own height, so it never covers a page. Every control keeps its name, role, keyboard path and `data-ov-control` key, and the compact More menu keeps its items and their order; compact layouts put zoom in the dock and open Find in the identity bar. The bar is 56 px (was 40) and the band 64 px (was a 24 px status line), or 76 px in a pane narrower than 820 px, so the pages get less height. The spreadsheet viewer gains the same identity bar (hidden by `showToolbar={false}`), its floating zoom buttons become one horizontal pill, and its active worksheet tab is an ink card. Three tokens are new: `--ov-color-dock`, `--ov-color-on-dock` and `--ov-color-dock-hover`.
- **New default look for the chrome ("Precision Paper").** Every `--ov-color-*` token keeps its name and gets a new default: white chrome on a light grey desk, slate chrome on a dark desk, hairline borders and a red accent in place of the neutral near-black. Selection is no longer Excel green, and Find is no longer yellow and orange: `selection`, `selection-fill`, `find`, `find-active`, `text-selection` and `ring` now follow the accent. Radii are tighter (`--ov-radius-control` 5px, `--ov-radius-panel` and `--ov-radius-sheet` 8px), `--ov-control-height` is 32px, and `--ov-font-family` is `Roboto, "Noto Sans TC", system-ui, sans-serif` (no web font is loaded). Host overrides of any token still win. Only the chrome changes: pages, sheets and charts are drawn exactly as before.
- Large workbooks opened in the paged worker now report macros through the interactive notice and `onMacros`, including after fallback to compatibility mode. Import progress includes the macro scan.
- `motion`, which animates the viewer's menus, dialogs and readouts, is now pinned to `15.0.3` (was `14.4.0`). A host that depends on a different `motion` version ships two copies.

### Fixed

- On a phone or a tablet, Print in the interactive spreadsheet viewer printed the host page around the viewer. It now prints the sheets alone, as paper pages, from the viewer's own print frame, like the paged viewers do there.
- Printing from the interactive spreadsheet viewer printed the host page around the viewer, and left out a sheet too large for the print memory budget. It now prints only the workbook, every sheet included.
- A second VBA sort can use saved text moved by an earlier sort. The macro panel explains ambiguous filter criteria, missing sort headers and the separate limits on writes and computation.

- **Number filters treat decimals as Excel does.** In the sheet's filter menu and in a macro's `Range.AutoFilter`, number conditions now compare at 15 significant digits: Greater Than 0.3 hides a cell holding 0.1 + 0.2, and Equals 0.3 keeps it. In the filter menu, Equals also keeps a number cell that shows the number, such as 0.34 formatted to show `0.3`, and Does Not Equal hides it. Both were measured in Excel ([V60](validation/vba-native/2027-01-01/V60.md)).
- **Macros saved by Traditional Chinese Excel for Mac can be read.** Such a file stores its macro text in code page 10002, which the source reader refused with an encoding error. It now decodes it as macOS does, so the source panel shows the text and the macro can be offered to run ([V61](validation/vba-native/2027-01-01/V61.md)).
- **Macros saved by Japanese, Korean and Simplified Chinese Excel for Mac can be read.** The source reader now decodes the Mac's code pages 10001, 10003 and 10008 as macOS does, beside 10002. In a Japanese file a yen sign in macro text shows as a backslash ([V62](validation/vba-native/2027-01-01/V62.md)).
- **A macro's Currency amounts land in a cell as Excel leaves them.** A procedure that writes a Currency with `.Value` now stores the amount rounded to two decimals, ties away from zero (7.125 becomes 7.13), and a General cell takes the format `$#,##0.00_);($#,##0.00)`, so 100 shows as `$100.00` and -7 as `($7.00)`. A cell that already has a number format keeps it, and `.Value2` stores all four decimals and changes no format. The format stays on the cell for later runs, so a procedure that reads it back with `.Value` gets a Currency, and sorting or filtering that cell is refused like any other formatted cell. Measured in Excel for Mac 16.118; Excel for Windows has not confirmed it. Deploy the worker and viewer together: the macro wire format is now version 8.
- **A Currency can be combined with a Double in a macro.** These used to be refused. A sum or difference is a Currency, with the Double rounded to four decimals first (0.3 + 0.00005 is 0.3001). A product with a Double, and any division of a Currency, is a Double with all its decimals (19.95 × 0.0825 is 1.645875). A comparison treats the Double as a Currency, so 2.35 equals 2.35000001. Measured in Excel for Mac 16.118, where a product and a quotient differ from the language specification.

- **A VBA function that returns a Date in a workbook using the 1904 date system gives Excel's result.** Excel does not shift the returned date into the 1904 system, so the cell holds a serial 1,462 days later than the same date written by a procedure. The viewer used to shift it. Dates a procedure writes, and both cases in a 1900 workbook, are unchanged.

- A confirmed direct Excel function call now uses the same 15 significant digits for numeric formula literals as a reviewed formula chain. Both actions refuse nonzero literals that would become zero. Cell references retain their stored precision.

- **The assistant's button no longer covers the viewer's controls (`@officeview/assistant/ui`).** The floating pencil rises to just above the page viewer's dock and zoom pill, or a sheet's zoom controls and worksheet tabs, and returns to the corner when nothing is there. It covered Zoom in and Fit to width, on a phone Find and More options, and in interactive sheets also Reset zoom, tabs and their scroll button. The viewer's menus open over the button, and the popover stays inside a short window.

- Clicking Print in the paged viewer before the pages have loaded now prints once they arrive. The click used to be dropped without a message; Ctrl/Cmd+P already waited.

- On a phone, moving keyboard focus through the PivotTable Fields sheet keeps the focused control clear of the sheet's heading and footer in newer Chromium versions.

- **Sort dialog on a phone:** the direction box is wide enough to read. It showed only the first letter or two, so ascending and descending looked alike. OK and Cancel stay in view with many levels. In a longer language or a wider font the box moves to its own line instead of cutting its words off.
- **Selected cell under the zoom pill:** in the spreadsheet viewer, the cell you go to, step to or find in the bottom-right corner scrolls clear of the horizontal zoom pill again. A narrow window, where the zoom controls are in the toolbar, no longer keeps that corner empty.
- **Pivot buttons in large workbooks:** collapsing or expanding a pivot item from the keyboard keeps the focus on the button used. It was lost while the background worker's new view loaded. In every viewer, a tooltip that is open when its control is renamed shows the new name: "Expand East" after a collapse, not "Collapse East".
- **Streamed documents:** the line "Text unavailable." now goes away once a paragraph that could not be read has been read.
- `<OfficeFile>` and `useOfficeFile` report an error when a `data` promise rejects with `undefined` or `null`. They stayed on loading for ever.
- The isolated VBA worker now disables two additional legacy synchronous filesystem APIs before accepting input.

- Workbook recalculation retains intermediate precision across cells, edits and restores. Worksheet `ROUNDUP`, `ROUNDDOWN`, `ROUND`, `INT` and final additions and subtractions now follow observed Excel behavior. Formula literals and conditional comparisons use 15 significant digits. Reviewed chains share the arithmetic and criteria rules. Date formatting agrees with DAY near midnight, and DAYS drops each fractional day before subtracting.

- **Excel macro chains** preserve the precision of calculated cells for later formulas, range arguments and view-only results. This corrects calculations that amplify small differences across cells.

- **Excel macro calculations** now match Excel for Mac on three previously differing worksheet formulas. Reviewed chains cancel small residuals in final ungrouped additions and subtractions. ROUND, ROUNDUP and ROUNDDOWN apply 15-digit input precision in chains and WorksheetFunction calls. Deploy the viewer and worker together.

- **Word documents: five layout rules of Chinese and Japanese text (#259).** Each follows its setting and is on when no paragraph or style sets it, as in Word.
  - A line of Chinese or Japanese text ends between characters, not only at spaces, and not before a closing mark (`，。」）`) or after an opening one (`「（`) (`w:kinsoku`). Such lines used to run past the right margin.
  - A line in an East Asian font (PMingLiU, MingLiU, Microsoft JhengHei, Microsoft YaHei, SimSun, MS Gothic, MS Mincho) is 1.3 × the font's ascender and descender, as Word sets it: PMingLiU 12 pt is 15.6 pt, where it was 14.4 pt.
  - One closing mark may stand past the right margin instead of taking the character before it to the next line (`w:overflowPunct`).
  - Two full-width marks side by side (`」，`, `）。`, `：「`) each keep their full width, as in Word. With a font that can set such a pair closer (Noto CJK, in Chrome and on the server), a justified line ran past the right margin by half a character for each pair.
  - A quarter-em gap separates Chinese or Japanese text from a Latin letter or a digit beside it (`w:autoSpaceDE`, `w:autoSpaceDN`).
  - The first line of a paragraph no longer ends a page alone, and its last line no longer starts one alone (`w:widowControl`). This applies to every language, so page breaks in existing documents can move by a line or two. A paragraph that moves to the next page takes its floating pictures with it, and a line whose footnote has no room counts as not fitting.
  - The first line of a paragraph has the room its indent leaves: with a first-line indent it ran past the right margin by the indent, and with a hanging indent it broke that much too early. This applies to every language, so line breaks in existing documents with such indents can move.
  - RTF (`\widctlpar`, `\nowidctlpar`) and ODT (`fo:widows`, `fo:orphans`, `style:text-autospace`, `style:punctuation-wrap`, `style:line-break`) set the same rules. An ODT paragraph has widow control only where its style keeps two or more lines together.
- **Word documents: text that mixes Chinese or Japanese with Latin (#276).** In a run that names both a Latin and an East Asian font, each stretch takes the font of its script; Latin letters used to be set in the East Asian font. The rules for where a line may end now also hold between two runs and two fonts. A justified line of Chinese or Japanese is stretched between its characters to reach the margin. A line spaced by a multiple stays on the page where its text fits, even if the added space passes the bottom margin, and `w:doNotExpandShiftReturn` is read. Line and page breaks in existing documents can move.
- **Word documents: list markers have their own format (#277, #296, #299).** A marker takes the format of its paragraph mark and numbering level, not of the item's first run, so a bold first word no longer makes the number bold. In left-to-right items it stands at the start of the first line with the text at the indent after it; it used to push every line of the item in by its width. `w:suff`, `w:lvlJc` and indents given in characters are followed. Bullets of Word's symbol fonts show as the characters they look like. A marker larger than the item's text makes the first line taller, except with exact line spacing. Line and page breaks in existing documents with lists can move.
- **Streaming server: right-to-left text.** Copying a right-to-left line that has a withheld word or an inline picture gives the text in reading order, and dragging across it selects the whole range (#298). On Linux, Arabic is drawn instead of empty boxes where an Arabic font is installed; more Arabic words are withheld from copy and search there, because their letters now touch (#297).
- **Word documents: underline and strikethrough together (#278).** Text with both shows both; only the underline was drawn. `w:highlight w:val="none"` paints nothing.
- **Precision Paper chrome: seven fixes (#238).**
  - The spine's thumbnails follow the document: switching to another document, or re-making the pages (a watermark), repaints them. They were kept from the first document.
  - The docked spine's room is the viewer wrapper's left padding, not a margin on the pages container, so a host `style` with `width: '100%'` no longer pushes the pages off the right edge and a host `margin` no longer puts the spine over them.
  - A match under the Find card is scrolled to below it, and counts as out of view until it is. Escape or the card's close button now closes the card only: Find keeps its query and matches, and the card comes back with a new query or Ctrl/Cmd+F.
  - A primary button's hover follows the accent it has: 20% darker than `--ov-color-accent`, or the new `--ov-color-accent-hover`. A host that set only `--ov-color-accent` got the default accent's dark red.
  - Presenter View takes the viewer's accent: its own theme root reset it to the default.
  - `<OfficeAssistant>` beside a viewer (not inside it) follows that viewer's theme and accent, the reader's Appearance choice included, and has `accent` and `customAccent` props.
  - A long unbroken title wraps inside its tooltip.
- The page viewer now attributes a delayed navigation event to the controller while `goTo` is still waiting for that page.
- **Brackets in equations no longer grow too tall in large text.** The amount a growing bracket may fall short of its content was a fixed 5 pt, right only near 12 pt. It now scales with the text, as Word's does: the line above an inline (a/b) was 2.8 pt too tall at 24 pt and 5.9 pt at 48 pt.

### Security

- **The bundled XML parser is updated (`fast-xml-parser` 5.11.1 to 5.12.2).** A crafted file could take quadratic time to check its attributes, which could stall opening it (#244). The parser ships inside `dist`, so upgrading officeview is what applies the fix.

## [0.14.0] - 2026-12-25

### Added

- **Word documents can be shaped with HarfBuzz (`shaping`, off by default).** Give `<OfficeFile>` / `<OfficeDoc>` (or `PaintOptions`) the font files to use, and text in those families, or in fonts embedded in the document, is measured by HarfBuzz and drawn as glyph outlines: the same in every browser, whether or not the font is installed. It follows Word's own settings, which the browser ignores: kerning only from the size `w:kern` names, and only the ligatures, number forms, stylistic sets and contextual alternates the run asks for. Text in a family with no font given, or with a character none of the fonts has, is drawn by the browser as before. Covers body text, tables, notes, headers and footers; text boxes, PowerPoint, Excel and charts still use the browser. The shaper is a separate chunk (about 260 kB gzipped) that loads with the first document that uses it.
- **Shaped Word documents order mixed-direction lines by the Unicode bidirectional algorithm.** With `shaping` on, English inside a right-to-left paragraph keeps its word order (it used to come out word-reversed), Hebrew or Arabic phrases inside a left-to-right paragraph run right to left, and numbers and punctuation land where Word puts them. Each word is measured with the same direction levels it is drawn with. Without `shaping` nothing changes.
- **`shaping` now covers PowerPoint slides and the text of shapes.** With `shaping` on, slide text (tables and diagrams included), Word text boxes and shapes, and shapes on an Excel sheet painted by `getPaintables` are measured by HarfBuzz and drawn as glyph outlines in the fonts you supply. Kerning follows the run's `kern` size, character spacing is added between clusters so Arabic and Indic text keeps its joined forms while spaced, and outlined text is stroked along its glyph paths. WordArt with a text warp, Excel cells, the interactive sheet viewer, the slideshow player and charts still use the browser. `TextShaper.paint` takes an optional `'stroke'` mode and `ShapeStyle` an optional `letterSpacingPt`; `DrawingTextStyle` gains `kernFromPt`. Without `shaping` nothing changes.
- **`shaping` now covers Excel cells on paged sheets.** With `shaping` on, the cells of the sheet pages and print pages painted by `<OfficeFile>` and `getPaintables` are measured by HarfBuzz and drawn as glyph outlines in the fonts you supply: plain, wrapped, aligned, rotated and stacked text, shrink-to-fit, and the `#` fill of a number that does not fit, all judged at the shaper's widths. Cell text is set without kerning or ligatures, as Excel sets it. A cell in a family with no font given, or holding a character none of the fonts has, is drawn by the browser as before, and search and selection still find shaped cells. The interactive sheet viewer (`interactiveSheets`, worker-backed and streamed sheets), slicers and charts still use the browser. Without `shaping` nothing changes.
- **Search follows the shaper the page got.** With `shaping` on, `<OfficeDoc>` builds its search index the way the displayed pages were set: without the shaper when the engine did not load for them, and with one more try when it loaded for them and not for the index. Find highlights and click positions then line up with the page when the two loads would have ended differently. If the index's second try fails as well, it is built unshaped and positions in shaped text stay approximate.
- **Macro-enabled files, templates and shows open on purpose, and the viewer says when a file carries macros.** `.docm`, `.xlsm`, `.pptm`, the templates and `.ppsx`/`.ppsm` are recognised by their own content types (they used to open only through a fallback). Macros are never run and the VBA project is never opened. A file that carries macros shows "This file contains macros. They are not run." (`macroNotice={false}` hides it); its document has `macros` (`MacroInfo[]`: the part, its size, whether it is signed, and what in the document points at a macro), which `<OfficeFile onMacros>` hands to the host and `detectMacros()` computes for an `OfficePackage`.
- **The streaming server admits macro-enabled files, templates and shows.** They were refused as `unsupported-format`. Under `visible-only` the VBA project, its signature, Word's VBA data and Excel 4.0 macro sheets are stripped (a `macros-stripped` policy diagnostic each); under either policy the manifest carries the notice `macros-not-run` and the remote viewer shows the macro line.

### Changed

- **An Excel 4.0 macro sheet is no longer read as a worksheet.** Its tab stays, empty, with a `macro-sheet` diagnostic; before, its macro formulas were shown as cells and reached the formula engine.

### Fixed

- **Viewer controller on a busy device**: on the page views, `goTo`, `showMatch` and reads with `reveal` no longer answer `not-moved` when the view has made the move and is only slow to report it. They wait for it (up to 2 s); a view that truly cannot move still answers `not-moved` after 250 ms.
- **The slideshow's corner menu no longer lets keys through while its list is open.** Arrow keys, Page Up/Down and a clicker's keys pressed with the "Assistant" item focused used to move the show; now every key in the open menu is the menu's (Up, Down, Home and End move among its items, Esc closes it). The closed button still keeps only Enter and Space, so a clicker drives the show.
- **The corner menu hides on touch screens.** A touch browser keeps `:hover` on the last tapped element, so after a tap the menu stayed on screen for the rest of the show. Hover keeps it up only on devices that hover.
- **The corner menu leaves no `tabindex` behind.** When the "Assistant" item handed focus back to a show host without a `tabindex`, it added `tabindex="-1"` and never removed it; now it removes it when focus moves on or the show ends.

## [0.13.0] - 2026-12-20

### Added

- **Word pages break where Word breaks them.** A paragraph with `pageBreakBefore` (set on it or inherited from its style, often a heading or chapter style) starts a new page, and a manual page break (Ctrl+Enter) moves the rest of its paragraph to the next page; before, both were ignored and documents showed fewer pages than in Word. No blank page is added at the start of a document or section, or by a break at the end of one.
- **Text wraps around floating pictures as in Word.** A line fills the gaps on both sides of a picture in the middle of the column; a gap too narrow for the next word stays empty; top-and-bottom wrap, the wrap side (left, right, largest) and each picture's own text distances are honoured. Before, only the wider side was used, narrow gaps could paint text over the picture, and every picture had a fixed 12 px gap.
- **Find matches phrases across line and page breaks** in Word, ODT and RTF documents, including table cells, headers, footers, footnotes, justified and right-to-left text and text beside floating pictures. Every piece of the match is highlighted; a match that crosses a page counts once and is highlighted on both pages. Copy across a wrap joins the words with a space.
- **Word footnotes are laid out as in Word.** The body leaves room for each page's footnotes, so a line whose footnote has no room moves to the next page with its note; footnotes sit at the bottom of the page under Word's separator; a footnote that does not fit continues at the top of the next page's footnote area (under the continuation separator), and one longer than a page gets pages of its own. Text that used to be cut off with a `footnote-overflow` warning is now shown, and Find works across the continuation. On a 52-page Word capture every printed line lands on Word's page.
- **A programmatic viewer controller.** `OfficeViewerHandle` (the `ref` handle of `OfficeDoc` and `OfficeFile`) gains `controller()`, which lazy-loads a `ViewerController`: `outline()`, `text()`, `cells()`, `search()`, `showMatch()`, `clearSearch()`, `goTo()`, `where()` and `on()`. It acts through the viewer's own find bar, highlights, tabs and scrolling, so what it does is what the reader sees, even with the toolbar or find bar hidden; reads never move the view, and with `allowCopy={false}` it returns no text and no snippets. Each viewer has one controller, shared by every caller. Events say whether the person or the controller caused them (`source: 'user' | 'controller'`). **Behaviour change for hosts that implement or mock the handle:** add a `controller()` member to the object.
- **Spreadsheets get a controller.** Default (paged) spreadsheets and interactive or worker-backed ones (`interactiveSheets`, large workbooks opened through `OfficeFile`) answer `controller()`. `cells(sheet, range, { reveal })` reads the displayed text of the visible, non-empty cells of an A1 cell or range as a `ViewerCells`: `truncated` is set beyond 5000 cells, and `unavailable` lists formula cells whose value cannot be shown (they count toward the 5000). `goTo()` and `text()` take a `{ sheet: string | number }` target (a name or a 0-based index), and search matches name their `sheet` and, on an interactive sheet, their `cell`. On an interactive sheet `text()` answers `not-supported`; use `cells()`. **Behaviour change for hosts that implement or mock the controller:** `cells()` is a new required `ViewerController` member.
- **Controller errors.** `ViewerError` gains `not-ready` (the viewer is still loading; try again), `not-a-spreadsheet`, `no-such-sheet` and `bad-range`. A call on a viewer that is still loading now answers `not-ready` where it answered `not-supported`. Callers of `controller()` can see two failure shapes: `OfficeFile` waits while it loads and rejects with an `Error` whose message starts `not-ready:` if the load fails or the viewer unmounts first; and every controller call resolves (never rejects) with a `ViewerError` result on failure.
- **Streamed documents get a controller.** A `RemoteOfficeDoc` (`OfficeDoc document={remote}`) answers `controller()` on both streamed paths. In units mode (Word, PowerPoint, and Excel opened with `streamSheets: 'units'`) pages are the server's units, hidden slides included; `text()` reads one page; `search()` drives the viewer's find bar and returns positions only (no snippets), and `caseSensitive` works; outlines carry no titles or headings. A units-mode workbook has no sheet names: `cells()` and `{ sheet }` targets answer `not-supported`. In tiles mode (a streamed workbook) the interactive sheet's controller applies: `cells()` reads the server's displayed text, `search()` returns `sheet` and `cell` with no snippet, and a session without sheet text (no `sheetView`) answers `not-supported` for `cells()` and `search()`. **Every agent read is a person's copy:** `text()` and `cells()` each send exactly one server copy op, audited and counted against the session's copy quota and text rate like a copy the reader makes, so a session's copy policy and caps apply to the agent too. The host's `allowCopy={false}` (or `OfficeFile`'s `no-copy` protection header) also stops the controller's `text()` and `cells()` on a stream (`text-unavailable`, no copy op sent, `outline()` says `copyAllowed: false`), even when the server allows copying; the reader's own copy still follows the server's policy. **A streamed `cells()` is bounded by area, not by non-empty cells:** the range is clipped to the sheet's used extent and then to whole rows while visible rows × visible columns stay within 5000 (one row wider than that keeps its first 5000 visible columns); `truncated` is set when anything visible inside the used extent was left out, and there is no `unavailable`.
- **`goTo()` and `showMatch()` on a stream answer `not-moved` unless the target ends up visible in the browser window.** A viewer the host gives no height (sized to its content) cannot scroll, so these calls answer `not-moved` there: give the viewer a height.
- **A streamed find query the controller set stays with its document.** When the host opens another streamed document (units mode), a find query set by the controller's `search()` is cleared and the find bar closes: the new document is not searched for it. A query the reader typed stays and is searched on the new document, as before.
- **Controller errors for streamed documents.** `ViewerError` gains `too-large` (the text is over the server's copy limit), `quota-exhausted` (the session's copy quota is used up), `rate-limited` (the server is limiting text requests; wait and retry), `bad-query` (a query over the server's 256-character limit) and `sorted-view` (a streamed sheet is sorted in the view, so a range is not one block of it; clear the sort first). A stream session that ends during a call answers `document-changed`, and so does every call made after it ended, in units and tiles mode alike (the message says the stream session ended and the host must reopen the document); the end emits one `document` event. Calling `controller()` again does not help until then: it hands back the same controller, which works again only once the host reopens the document. A resume during a call answers `not-ready` (retry).
- **Re-acquire the controller after a `document` event.** A controller emits `{ type: 'document', source: 'user' }` when its viewer opens another document or goes away, including when the host changes `data`, `document` or `interactiveSheets`. Its asynchronous calls (`outline()`, `text()`, `cells()`, `search()`, `showMatch()`, `goTo()`) answer `document-changed` when in flight, and so do those made on that controller while its viewer is gone (another path, or `OfficeFile` loading new `data`); `where()` and `clearSearch()` return no error. After a `document` event, call `controller()` again: it may hand back the same controller (a spreadsheet's, once the sheet path returns) or a different one; if it is different, unsubscribe from the old one and subscribe on the new one with `on()`. On an interactive sheet, a search that the controller's own later `search()` or `clearSearch()` replaces answers `search-changed`.
- **The controller can drive the running slideshow.** `ViewerController` gains `slideshow()`: the running show of this viewer (started from the toolbar, F5 or `present()`), or null. The returned `ViewerShow` speaks the controller's page numbers (0-based, hidden slides counted) on local and streamed decks alike: `page`, `next()`, `previous()`, `goTo(page)` and `exit()`, plus `ended`. `goTo` answers `no-such-page` for a hidden slide, a slide outside the show's range, or a page out of range, and the show stays where it was. A held `ViewerShow` does nothing once the show has ended (`goTo` answers `not-ready`) or the viewer has opened another document (`document-changed`). While a show runs, `where().page` is the show's page; the view itself still moves only when the show exits. Slide changes during a show raise no `navigate` events. **Behaviour change for hosts that implement or mock the controller:** `slideshow()` is a new required member.
- **A running show can carry a host's own layer and be asked to summon it.** `ViewerShow` gains `layer()` and `onSummon(listener)`, both synchronous, on local and streamed shows. `layer()` returns a container inside the show's host element, above the slide, so a full-screen show includes what the host draws there; it is made on the first call, is the same element after, and is removed when the show ends (then `layer()` is null). It never appears in the presenter window's audience preview, in Presenter View's single-screen swap (it hides while that is up), in a captured slide or in print. It takes no pointer events itself (give its content `pointer-events: auto`). Keys whose target is inside the layer are not show input, except Esc: an Esc its content handles must stop propagating there, or the show exits. In full screen the browser's own Esc leaves full screen, and that ends the show whatever the layer does. While at least one `onSummon` listener is registered, `A` (no Ctrl, Alt or Meta, not typed into a text control, not part of an IME composition) calls the listeners, also on a black, white or paused screen, which `A` does not resume (a held `A` calls them once); and a small menu button appears in the show's bottom-left corner when the pointer moves (it hides after 3 s without movement or when the pointer leaves the show, unless the pointer rests on it, and Tab reaches it; while focused it keeps only Enter and Space, so a clicker's keys still move the show) with one item, "Assistant", that calls them too and then hands focus back to the show unless a listener took it; without listeners `A` does nothing and there is no menu. After the show ends, or once the viewer opened another document, `layer()` is null and `onSummon` returns a no-op unsubscribe. Both members are optional, so a host's mock of `ViewerShow` is not broken; every show this version hands out has them.
- **A deck's outline lists its hidden slides.** `ViewerOutline` gains `hidden`: the 0-based pages of hidden slides, on every deck (local and streamed), empty when none are hidden, and given whatever the copy setting. A streamed show counts shown slides only, so a host that maps a deck page to `present({ from })` on a stream subtracts the hidden pages below it.
- **`controller.presentFrom(page)` maps a deck page to `present({ from })`.** `ViewerController` gains an optional member `presentFrom?(page)`, synchronous, that returns the `from` value `present()` takes to open the show on a deck's 0-based `page`: the page itself on a local deck (hidden slides counted), and its index among the shown slides on a streamed one. It answers `no-such-page` for a hidden or out-of-range page on a streamed deck and for an out-of-range page on a local one, `not-supported` on a viewer that is not a deck, `document-changed` when the viewer is gone or its stream session has ended, and `not-ready` while the viewer is still loading. Otherwise it answers for the document the viewer has open now. The member is optional, so a host's mock of the controller is not broken.
- **`@officeview/assistant` (new package, not yet published).** `createDocumentTools(viewerRef, { limits, requestSlideshow })` turns an `OfficeDoc` or `OfficeFile` ref into seven tools for a language model: `get_outline`, `get_text`, `get_cells`, `search`, `show_match`, `go_to` and `slideshow`, each with a flat JSON Schema, and `run(name, input)`, which resolves with a JSON result or an `{ error, message, retry? }` object and never rejects for model or document errors. Numbers are 1-based; text, matches, cells and outline items are capped (overridable); calls that move the view run one at a time; nothing is cached. `dispose()` retires a tools object: it removes its listener from the viewer, and later calls answer `disposed`. It imports only types from `officeview` (peer dependency `>=0.13.0`) and has no runtime dependency. See [`packages/assistant/README.md`](packages/assistant/README.md).
- **`@officeview/assistant/ui`: an assistant next to the viewer (React, optional).** `<OfficeAssistant viewer={ref} agent={myAgent} />` adds a pencil button over the viewer that opens a chat popover (`placement: 'floating'`, the default; wrap viewer and assistant in a `position: relative` box) or a docked panel (`'docked'`). It streams the agent's reply as plain text, shows a line for every tool step (never document text), has Stop, and puts up "Start slideshow" / "Not now" when the agent calls `slideshow start` (the click calls `present()` itself, on the right slide of a streamed deck with hidden slides). The agent is the host's: `(turn: { message, history, tools, signal }) => AsyncIterable<string> | Promise<string>`, with a provider-neutral `history`. Errors the agent throws go to `onError` and are never shown. Opening another document keeps the conversation and adds an "A different document is open now" divider. The pencil shows seven states (`idle`, `listening`, `thinking`, `working`, `pointing`, `done`, `unsure`). It uses the viewer's `--ov-*` tokens and takes `theme` (pass the viewer's). It is keyboard reachable, its conversation is a polite live log, and Esc closes the popover. `Pencil`, `createAssistantSession` and `describeStep` are exported for hosts building their own UI. `react` and `react-dom` (`>=18`) are optional peer dependencies used only by `/ui`; the core entry still imports nothing at run time. The demo's `?controller` panel has an Assistant mode with a scripted agent.
- **The assistant in a running slideshow (`@officeview/assistant/ui`).** While a show of the viewer runs, local or streamed, `A` or the show's corner menu ("Assistant") summons the assistant into the show: a 56 px pencil on a 64 px round button in the surface colour in the bottom-right and a callout with the latest reply or step line and an input with Send/Stop. Keys typed in it never act on the show; agent steps still move it. ×, a click on the pencil, or `A` from outside the input hide it; Esc clears the input, then hides the callout (a held Esc counts once: its repeats are stopped until release), and a second Esc ends a show in the window. In full screen the callout asks for Keyboard Lock on Esc (Chromium) so the first Esc reaches it; elsewhere Esc leaves full screen and ends the show. The callout keeps no history: the turn and the conversation carry on in the popover or panel. It lives in the show's layer, so it is never in the presenter preview, a captured slide or print. Needs an `officeview` whose `ViewerShow` has `layer()` and `onSummon()`; with an older one the show still covers the assistant. `/ui` now imports `react-dom` at run time (for the portal). The demo gains a four-slide "PowerPoint deck" sample.
- **The pencil is drawn (`@officeview/assistant/ui`).** The placeholder pencil is replaced by a drawn one: a yellow barrel (its own `--ov-assistant-body`, `#f4c84a` light and `#e8b931` dark), a face, arms and a drawn cue per state; `pointing` turns only the rays toward `point` (new optional `point: 'left' | 'up' | 'down'` prop, `PencilPoint` type) and the face stays upright. New tokens `--ov-assistant-ink`, `-glove`, `-limb`, `-accent`, `-tip`, `-wood`, `-eraser`, `-metal` (see the README). Reduced motion shows stills only. A standalone `<Pencil>` outside an assistant root uses the light defaults, so on a dark page set `--ov-assistant-limb` and `--ov-assistant-ink`. The docked header shows it at 32 px.

### Fixed

- **Footnotes and endnotes no longer overlap** on a last page that has both: the endnotes end above the footnote area. A continued footnote is no longer lost to a footnote table on the last page.
- **Opening a large document no longer pauses for seconds** while memory is reclaimed (parsed XML keeps its side data on the node instead of in chained `WeakMap`s).
- **Streaming server: a newer search, select or sheet find always wins.** An older request sent just before it could cancel it, so the reader saw results for a query they had already replaced.

### Changed

- **The published tarball no longer contains `dist/demo/*.d.ts`.** The library's declaration build leaves `src/demo` out.

## [0.12.1] - 2026-12-12

A security fix: a small crafted document could keep the viewer busy for
minutes. Upgrade if you open files you don't trust, including through the
streaming server. 0.12.1 changes nothing else.

### Security

- **Crafted documents no longer freeze the parser.** Three text scans used regular expressions whose running time grew far faster than their input: reading the start of an Excel drawing part (exponential: a 12 KB `.xlsx` kept `loadOfficeFile` busy for over 300 s), checking numeric character references in every XML part, and trimming RTF list markers (both quadratic). Each now reads its text in one pass. Well-formed documents parse exactly as before. The streaming server uses the same parser, so it is fixed too. 0.11.0 and 0.12.0 are affected.

## [0.12.0] - 2026-12-10

Equations drawn as math, and a new neutral look. Word, PowerPoint and Excel
equations are typeset with the bundled STIX Two Math by default (pass
`officeMath={false}` to keep the old rendering). The viewer's controls, menus
and dialogs move to a compact, themeable design built on `--ov-*` tokens.
Check the Changed entries before upgrading: Word page breaks can move, the
spreadsheet's worksheet dropdown becomes tabs, and a strict Content Security
Policy must allow `data:` in `connect-src` for equations.

### Changed

- **Equations are drawn as math.** Word equations, and the equations on PowerPoint slides and Excel sheets (paged or interactive), are now typeset in the bundled STIX Two Math. Before, a Word equation was dropped (see Fixed) and a PowerPoint or Excel equation showed the picture Office saved with it. The font is fetched only for a document that holds an equation, from a `data:` URL inside the math chunk, so a Content Security Policy must allow `data:` in `connect-src` (or `default-src`). Search, copy and screen readers read the equation's text. Pass `officeMath={false}` to `OfficeDoc` or `OfficeFile` to turn this off: a Word equation then shows as linear text and a PowerPoint or Excel equation as its saved picture, which is also what shows if the font cannot be loaded. The slideshow of a local presentation draws equations too, and an animation on an equation plays on the drawn equation. A streamed document follows the server's own setting (`OV_OFFICE_MATH`, off by default), which covers pages, sheet tiles and the streamed slideshow. The low-level `PaintOptions.officeMath`, the worker's render option and the streaming server's setting stay opt-in. The math engine is [`@officeview/omml`](packages/omml/README.md), now also published on its own; officeview bundles it into the lazy math chunk, so nothing extra needs installing.

- **Equations sit closer to Word's layout.** Measured against Word 16.115: matrix and equation-array rows are a full math-font line apart, growing brackets fall slightly short of tall content as Word's do, fractions keep their size inside other fractions and matrix cells of a display equation, a root sign taller than needed is centred on its content instead of hanging below the line, and a line holding an inline equation takes the math font's line height. A ∑ or other n-ary operator inside a line of text puts its limits beside the sign, as Word does; display equations keep them above and below. On the comparison page every line is now within about 3 to 5 px of Word's.

- **What an equation's text holds.** With equations drawn as math, the parts an equation hides (for example a hidden ∑ limit) are left out of search, copy, screen readers and the word count, so they match what is drawn. Search folds Office's automatic math italic to plain letters, so "4ac" finds 4𝑎𝑐, but letters in a chosen math style keep it: a search for "ℝ" finds ℝ, and copy returns ℝ. On a streaming server with `OV_OFFICE_MATH=1`, a display equation that Word breaks across pages can be found, copied and read; its text is served once, on the page holding its first line.

- **A drawn equation keeps its text shadow.** A PowerPoint or Excel equation whose text has a shadow casts it when drawn as math.

- **Word line heights come from font metrics.** Each line's height and baseline now come from the font's own metrics, as in Word, instead of a flat 1.35 × the font size. Text in Calibri, Cambria, Times New Roman, Arial and 31 other common Office fonts sits at Word's line pitch. **Behaviour change:** lines in those fonts are usually a little shorter, so Word documents can break onto pages differently than in 0.11.0, closer to where Word breaks them. Fonts with no known metrics keep the previous spacing.

- **A new, neutral look.** The viewer's controls, menus and dialogs move to a
  compact, neutral design: zinc greys, a near-black primary, 6 px control
  corners and soft shadows. The default values of the `--ov-color-*` tokens
  change; the light muted text is now `#6b6b74` (5.3:1 on the surface, and at
  least 4.8:1 on the hover fill).
  `--ov-color-header-active` is still defined but no longer read. A host that
  sets `--ov-color-accent` still re-brands primary buttons and active states.
- **Focus rings have their own colour.** A new `--ov-color-ring` sets the
  keyboard focus outline, which is now drawn inside the control. **Behaviour
  change:** the focus ring no longer follows `--ov-color-accent`; a host that
  re-brands it sets `--ov-color-ring` too. On touch screens, buttons and menu
  rows show a pressed state, and the browser's grey tap flash is gone.
- **More of the look is themeable.** New tokens, overridable on the theme root
  like the colours: density (`--ov-control-height`, `--ov-menu-list-height`), type (`--ov-font-family`,
  `--ov-text-xs`, `--ov-text-sm`, `--ov-text-base`,
  `--ov-font-weight-medium`, `--ov-font-weight-semibold`), radii
  (`--ov-radius-item`, `--ov-radius-sheet`), destructive colours
  (`--ov-color-destructive`, `--ov-color-on-destructive`), the backdrop behind
  dialogs and phone sheets (`--ov-color-scrim`) and error text
  (`--ov-color-error`). The 44 px touch target on coarse pointers stays fixed.
- **Form-field borders reach 3:1.** A new `--ov-color-input` (`#8b8b93` light,
  `#71717a` dark) draws the borders of text inputs and selects;
  `--ov-color-border` stays the softer colour for panels, dividers, toolbars
  and outline buttons.
- **Spreadsheet toolbar, tabs and status line.** In the interactive viewer:
  - Worksheet tabs sit under the grid, as in Excel, and replace the Worksheet
    dropdown. Arrow keys, Home and End move between tabs; Enter or Space
    switches sheet. With many sheets the strip scrolls, with buttons at both ends.
  - The toolbar is one row: a name box that shows the active cell and jumps to
    an address you type, then Copy, Print and Find. A **More sheet actions**
    (⋯) menu holds the cell-address choice (Displayed or Original cell) and
    Reset sizes. On touch screens under 480 px the zoom buttons move into it.
  - The status line has its own row under the tabs. Errors, warnings and load
    notices come first and wrap, so the whole message shows on a phone.
  - Sorted and filtered columns show a small dot in their header button.

  **Behaviour change:** the Worksheet and address-space dropdowns are gone. Host
  tests that selected a sheet or the address space through them need to use the
  tabs and the ⋯ menu.
- **Pivot controls.** Pivot field and page menus, the PivotTable Fields list,
  and the value-settings and group dialogs move to the new look: dialogs get a
  backdrop, a title and Cancel then OK, and the Summarize / Show Values As tabs
  work with the arrow keys. Slicer and timeline controls keep paper colours,
  gain borders and a focus ring that stays visible in dark mode, and get a
  44 px tap area on touch screens. On a phone, the pivot menus and the filter
  sheet have a backdrop: tapping it cancels, and focus goes back to the button
  that opened the sheet.
- **Page viewer and streamed views.** The page viewer's toolbar is one compact
  row, and its More menu and the Present split button use the same menu as the
  spreadsheet (arrow keys, checkbox rows). In a streamed document, Print and
  Present are buttons over the pages, printing a range opens a dialog, and
  messages sit above the Print/Present row. **Behaviour change:** two
  streamed-view messages are reworded, to "Text selection and search aren't
  available in this view." and "This viewing session has ended." The error code
  stays in `data-stream-error`.
- **Presenter View is always dark**, whatever the viewer's theme. Re-brand it by
  setting `--ov-color-*` on `[data-officeview-presenter-view]`. Its panes stack
  at 640 px wide and below.

### Fixed

- **Word equations no longer disappear.** In 0.11.0 an equation in a Word document was dropped without notice. It is now drawn as math (see Changed). With `officeMath={false}`, or if the math font cannot be loaded, it shows as plain linear text in the paragraph's font (for example `E=mc^2`), display equations centred as in Word, and the paragraph records an `unsupported-math` diagnostic. Search, copy and screen readers include the text either way. An equation inside a legacy VML text box is not shown, and is recorded with its own diagnostic.

## [0.11.0] - 2026-12-02

Excel conditional formatting, interactive pivot tables, and server streaming.
Conditional formatting is drawn wherever Excel's own rendering verified it,
and withheld, never guessed, everywhere else. In the interactive viewer, pivot
tables, slicers and timelines can now be changed. A new streaming mode lets
your server render a document and send the pages to the viewer, so the file
never reaches the browser.

### Added

- **Excel conditional formatting (view-only).** Conditional formatting is drawn
  in the page viewer, in print and PNG/PDF export, in the interactive viewer and
  in large workbooks opened through the viewer worker, in production builds and
  in development builds under React `<StrictMode>`:
  - highlight rules with their formats: cell value comparisons, text that
    contains, begins or ends with a value, blanks and errors, dates occurring,
    top/bottom N and N%, above/below average, and duplicate or unique values;
  - "Use a formula" rules, evaluated per cell by a bounded formula evaluator
    (references, other sheets, and the common logical, text, math, aggregate
    and date functions);
  - two- and three-colour scales, data bars (solid and gradient, borders,
    negative bars and axis, both directions) and icon sets (the built-in
    families and custom icon lists, drawn as original vector icons);
  - rule priority, "Stop if true", and layering over table and pivot styles.

  A rule is drawn only where it was checked against Excel's own rendering
  (Excel for Mac 16.114 and 16.115). Anything else keeps the cell's base
  formatting and is announced as "Conditional formatting unavailable": for
  example colour scales over hidden rows or merged cells, data bars with percent
  bounds, the star, rating and flag icon sets, icons on rows whose font was not
  measured, and formula rules whose result is text. Rules that read today's date
  are withheld once a workbook has stayed open past local midnight, until it is
  reloaded. Screen readers hear "Data bar, 40% of range", "Icon 2 of 3" or the
  cell's position in a colour scale. The code is a lazy chunk, loaded only for
  workbooks with rules. Evidence: `docs/validation/xlsx-cf.md`.
- **Excel table and pivot table styles, slicers and timelines.** Tables draw in
  their table styles (the 60 built-ins and custom styles, with the header,
  totals, first/last column and stripe flags). Pivot tables draw in their pivot
  styles (84 built-ins and custom), in compact, outline and tabular form, with
  their `formats` overrides and Excel's buttons. Slicers and timelines draw in
  their styles. Pivot charts draw no field buttons, as in Excel for Mac. All of
  this appears in every view, print and export included. A pivot whose layout
  cannot be read shows its saved cells and says why. The code is lazy.
  Evidence: `docs/validation/xlsx-pivots.md`.
- **Pivot tables you can change, in the interactive viewer.** Nothing is written
  to the file.
  - Expand and collapse with the ± buttons or Alt+→ / Alt+←. Filter (label,
    value, date, top 10), sort, and pick a report-filter item from the field
    dropdowns, or Alt+↓. **Reset to saved view** goes back to the file.
  - The field list (**Pivot fields** in the toolbar): add, remove and move
    fields between Filters, Columns, Rows and Values. Value field settings:
    summary function, "Show Values As", number format and name. Group dates
    and numbers, regroup and ungroup.
  - Slicers: select or clear an item. Timelines: pick or clear a range or level.
  - Cell references into the pivot, `GETPIVOTDATA` and linked charts follow
    the change. A formula that cannot be recomputed keeps its value and is
    marked as possibly out of date. Large workbooks opened through the viewer
    worker change their pivots in the worker but do not recompute formulas.
  - Only pivots the viewer reproduces exactly from their saved data become
    interactive. A change Excel was not measured on is refused with a message;
    a change that would grow a pivot over other cells shows `#SPILL!`, as
    Excel does. Print shows a changed pivot as saved.

  Checked against Excel for Mac 16.114 on 57 + 46 saved interaction cases.
  Evidence: `docs/validation/xlsx-pivots.md`.
- **Server streaming.** `<OfficeFile data={{ kind: 'stream', url, token }}>`
  opens a stream session: your server renders the document and sends pages,
  slides or sheet tiles over a WebSocket, and the viewer paints them as they
  arrive. When the server allows it, readers get search, selection and copy, a
  screen-reader text layer, print, presenting with notes, animations and audio,
  and workbooks as tiles with find, copy, resizing, sort and filter. New options
  on `<OfficeFile>` and `useOfficeFile`: `streamClient`, `streamFonts`,
  `onStreamNotice` and `streamSheets`. New exports: the `StreamSource` type,
  `isStreamSource` and `StreamSourceMisuseError` (thrown when a stream source
  reaches a byte reader such as `loadOfficeFile`). The client is a lazy chunk;
  byte sources load as before. A reference server is in `server/` (a private
  workspace, not published to npm). See the README's "Server streaming".
  A copy that passes the server's render deadline is refused `copy-timeout`,
  and the viewer says "This selection took too long to copy. Try a smaller
  selection."
- **`officeview/core` entry.** A React-free entry with `isStreamSource`,
  `StreamSourceMisuseError`, the `StreamSource` type and `loadStreamRuntime()`.
- **`preloadTableStyles()`.** Hosts that call `renderSheet` directly await it
  before painting tables and pivots; `getPaintables` and the components load
  the styles themselves.
- **`parseXlsx` option `shareCellStyles`** (default off). Cells with the same
  format share one style object, which saves memory on large sheets. Do not
  mutate a shared style.
- **Faster large-workbook opens in the stream server.** A tiles open parses
  the workbook once, with saved values, shares cell styles and reads the large
  sheet XML once. On the measured one-million-row fixture (Linux
  container, `visible-only` policy), an open went from more than 20 s to about
  6 s. Evidence: `docs/validation/large-open-speed-a.md`
  to `-d.md`.

### Changed

- **`useOfficeFile` result types are wider.** `OfficeFileState`'s ready
  `document` is now `AnyDoc | RemoteOfficeDoc`, and the error `code` can also be
  a stream error code. Code that narrows these exhaustively may need a type
  change. Nothing changes at run time for byte sources.
- **`OfficeDocSource` is wider.** `<OfficeDoc>`'s `document` prop also takes a
  `RemoteOfficeDoc` (a streamed document from `useOfficeFile`). Code that
  narrows it exhaustively may need a type change.
- **Sheet sort and filter refuse ranges that overlap a pivot table.** In the
  interactive viewer, sorting a range that touches a pivot, or filtering a
  range inside one, is refused with a message instead of reordering the
  pivot's cells.

### Fixed

- **Watermark tiles on pages of nearby widths.** Without a text measurer, two
  pages whose widths rounded to the same point size shared one cached mark
  width, so the second page could get the first page's tile spacing.

## [0.10.0] - 2026-10-28

Excel sparklines: line, column and win/loss sparklines drawn in their cells,
checked by pixel comparison against Excel's own rendering, in every
spreadsheet view including worker-backed large files. Also a project website,
and a round of PowerPoint and slideshow fidelity fixes measured against
PowerPoint's own output: text placement, crisp shape outlines, theme shadows,
picture backgrounds and fade timing.

### Added

- **Excel sparklines.** Sparklines (the `x14:sparklineGroups` extension
  written by Excel 2010 and later, LibreOffice and XlsxWriter) used to leave
  their cells empty. All three types are now drawn: line, column and win/loss.
  The viewer honours markers; high, low, first, last and (column and win/loss)
  negative points, each in its own colour; line weight; the horizontal axis; individual, group and
  custom vertical scales; empty cells as gaps, zero or connected; hidden and
  filtered-out data (skipped unless "show hidden data" is on); date axes;
  right-to-left plotting; merged host cells; and data on another sheet.
  Sparklines follow Excel's rules where they are surprising: text counts as 0
  and TRUE as 1, `#N/A` is bridged, a date axis without a date range draws
  nothing, timestamps share their day's slot, and right-to-left keeps first
  and last in data order. They appear in the page viewer, in print and PNG/PDF
  export, in the interactive viewer, and in large workbooks opened through the
  viewer worker, which reads the data off the main thread. The painter is a
  lazy chunk, loaded only for workbooks that contain sparklines; the eager
  bundle grows only by the parser and data resolver and stays under its
  ceiling. A sparkline
  whose data cannot be resolved is not drawn rather than drawn wrong: external
  workbook or defined-name references, a missing sheet, a two-dimensional or
  multi-area range, an unknown type and the resource caps (1,024 groups per
  sheet, 16,384 sparklines per group, 16,384 points per sparkline, 1,048,576
  points per sheet) each leave the cell empty with a `sparkline-*` diagnostic
  on `XlsxSheet.diagnostics` (past the per-sheet point cap, a group-scaled
  group is dropped whole). The exported `XlsxSheet` type gains two optional
  fields, `sparklineGroups` (the parsed groups) and `resolvedSparklines` (the
  render-ready values). Hosts that call `renderSheet` directly use the new
  `preloadSparklines()` export first; without it the sheet paints with no
  sparklines and a `sparkline-painter-unavailable` diagnostic. 51 of 52
  reference comparisons against Excel for Mac pass; the README's new
  "Sparklines" section lists what is drawn and what is still unverified.
- **Project website** at <https://julianshen.github.io/officeview/>: API
  reference, setup guides (Vite, Next.js, webpack, the viewer worker, CSP,
  performance, accessibility, testing, troubleshooting), live examples shown
  next to their source, sample-document demos and a playground with a control
  for every viewer prop. Standalone Vite and Next.js projects are in
  `examples/`.
- **Theme shadows.** Shapes whose style references a theme effect
  (`<a:effectRef>`) now draw the theme's outer shadow. As in PowerPoint, a
  shape's own effect list, even an empty one, replaces it, and the theme
  shadow replaces one inherited from a group. Glow, reflection and 3-D effects
  remain unsupported and diagnosed.
- **Duotone picture backgrounds.** A slide background picture with
  `a:duotone` is recoloured between its two colours instead of painting in
  its original colours, in the viewer and in the slideshow. Duotone on
  ordinary pictures is still diagnosed and not applied.

### Fixed

- **PowerPoint text sits where PowerPoint puts it.** Text baselines follow
  PowerPoint's own line model, measured across fonts, sizes, anchors and line
  spacings, instead of sitting about 0.1 em too high. The first paragraph's
  space before and the last paragraph's space after are ignored, as
  PowerPoint does, and vertically centred text with tight line spacing is
  centred as PowerPoint centres it. Word and Excel text is unchanged.
- **Crisp PowerPoint shape outlines.** Shapes snap to the device-pixel grid
  as PowerPoint does, so a 1 px outline is one sharp pixel instead of two
  half-grey ones. Rotated shapes are not snapped.
- **Background picture opacity.** A background picture's transparency
  (`a:alphaModFix`) is applied instead of being ignored.
- **Tiny stretched pictures.** A stretched picture of exactly 2×2 pixels is
  painted as one flat colour, as PowerPoint paints it, instead of a gradient
  across the slide. Word and Excel pictures are unchanged.
- **Slideshow: shapes filled with the slide background** (`useBgFill`) show
  the background in the show, not just in the viewer. A deck whose master
  relied on this could present as a blank white slide.
- **Slideshow fades ease like PowerPoint's.** Plain fades, and both halves of
  a fade through black, follow PowerPoint's sine curve instead of a linear
  ramp.
- **Slideshow paragraph builds.** Paragraphs animated on click in a slide
  with no build list stay hidden until their entrance, instead of showing
  from the start; and mask effects on a paragraph build (blinds, wipe and
  similar) sweep PowerPoint's text box rather than the painted bitmap's.
- PowerPoint text, outlines and shadows move by a few pixels as a result of
  these fixes. Hosts that keep their own pixel goldens of PowerPoint slides
  should expect to re-record them.
- **Charts with data labels draw in browsers.** Painting a data label looked its
  width up by reading `ctx.font` back from the canvas, but browsers normalise that
  string, so the lookup missed with "Chart text was not measured during layout"
  and the chart was replaced by its "This chart could not be drawn" card. Labels
  now use the font string they were measured with. Affected any chart with data
  labels (for example labelled columns, pies with percentages, waterfall and
  funnel); node-canvas, used by the test suite, does not normalise, which is why
  tests did not catch it.
- **A rapid Next-Next in a slideshow starts the next transition from the right
  slide.** Pressing Next again while the slide just reached was still being
  prepared could start the following transition (its outgoing frame, and a
  Morph's outgoing side) from the slide before it. The slide being left is now
  always the one most recently entered, at its arrival state if it never
  finished entering.

## [0.9.0] - 2026-10-24

The UI restyle: a Fluent (Office 365) look for every viewer surface, light and
dark themes, a toolbar and status line for the page viewer, and isolated paged
print, plus full-screen PowerPoint slideshow with Presenter View, media,
3-D transitions and Morph.

### Breaking

- **Hosts must import the stylesheet.** The viewer chrome is now styled by a
  shipped stylesheet instead of inline styles. Add, once per app:

  ```ts
  import 'officeview/style.css'
  ```

  Without it the viewer renders unstyled and logs
  `[officeview] style.css not loaded` once per page. The stylesheet ships no
  reset or preflight and every rule is scoped to the viewer's theme root
  (`[data-ov-theme-root]`), so it does not restyle the host page. Print
  suppression (`allowPrint={false}`) in the page viewer also relies on it; see
  the README's "Copy and print prevention".

### Added

- **Light and dark themes**: a `theme` prop (`'light' | 'dark' | 'system'`,
  default `'system'`, which follows `prefers-color-scheme`) on `OfficeDoc` and
  `OfficeFile`. Every chrome colour, radius and shadow is a documented
  `--ov-*` custom property that hosts override from any selector targeting
  `[data-ov-theme-root]`. Document content stays white paper in both themes.
- **Page viewer toolbar** (Word, PowerPoint, RTF, ODT, static XLSX): file name,
  Find, zoom, Copy and Print in a slim top toolbar instead of floating controls,
  with a touch/narrow layout (44px targets, "More" menu). New `showToolbar`
  (default `true`) and `title` props; `OfficeFile` derives the file name from
  the `File`, the URL or a `Content-Disposition` header.
- **Page navigation**: previous/next page or slide with a "3 / 12" readout.
- **Fit to width**: a layout mode that fits the page width to the viewer,
  re-rasterised at that width while scrolling stays native.
- **Word count** in a new status line for Word, RTF and ODT.
- **Isolated paged print**: the page viewer prints only the document's pages, as
  page-size images in a hidden same-origin frame; host content never reaches
  the printout.
- **Motion** for menus, dialogs, the mobile filter sheet, the sheet picker, the
  zoom readout and click feedback. Chrome only (canvases never animate), lazy
  loaded, and `prefers-reduced-motion` is honoured.
- **Charts in Word and PowerPoint, and many more chart types everywhere.** One
  lazily loaded chart engine now draws the charts of all three Office formats.
  Word and PowerPoint charts are drawn natively instead of as their fallback
  picture, with their data read from the chart's saved values or its embedded
  workbook. New families: pie of pie and bar of pie, bubble, radar (marker,
  line, filled), 2-D contour and wireframe contour, stock (high-low-close,
  open-high-low-close, with volume), and the Office 2016+ waterfall, funnel,
  histogram, Pareto, box & whisker, treemap and sunburst. New elements: date and logarithmic axes, display units,
  secondary axes, number formats, data labels, markers and gradients, smoothed
  lines, trendlines, error bars, rich titles, legend options, multi-level
  category labels, chart style and colour parts, and user shapes. 3-D surface
  charts are a placeholder card; region map charts keep their fallback
  picture. Each chart has an accessible description, and the page viewer lists
  every page's charts by name. The README's new "Charts" section
  lists what is drawn and what is not.
- Chart memory and work are bounded per document (64 MiB desktop, 32 MiB
  mobile; 4,096 points and 64 series drawn; 262,144 path segments per chart).
  Past a bound an element is dropped with a diagnostic, or the chart becomes a
  placeholder card that says why; a chart is never left blank.
- Dependencies: `lucide-react` (icons, replacing Unicode glyphs) and `motion`
  (pinned to `14.4.0`). Both load only in lazy chunks; the eager bundle does not
  grow. Because the pin is exact, a host that depends on a different `motion`
  version ships two copies.
- **PowerPoint slide backgrounds and master/layout artwork.** Slides now show
  their designed background: solid, gradient, pattern, picture or theme
  background style (`bgRef`), inherited from the slide, then its layout, then
  its master. They also show the master's and layout's non-placeholder artwork
  (logos, bands, rules and pictures), honouring `showMasterSp`. Shapes marked
  "use slide background fill" show the slide's resolved background. This works
  in the viewer, in print and in the worker. The code loads lazily, the first
  time a PowerPoint document is painted, so the eager bundle does not grow. Hosts that call `renderSlide`
  directly use the new `enrichSlideAppearance(doc)` export first (see the
  README's "Slide appearance"). Limits: tiled picture backgrounds are
  stretched, picture effects are not applied, charts and diagrams on a master
  show as cards, and master and layout text is painted but cannot be searched
  or copied.
- **PowerPoint slideshow.** PowerPoint documents can be presented full
  screen with their transitions, entrance/emphasis/exit/motion animations,
  timings, auto-advance, click triggers and hyperlinks. Start from the new
  Present button in the slide toolbar ("From beginning", "From current
  slide"), with F5 / Shift+F5 inside the viewer, or from the host through the
  viewer's new `ref` (`OfficeViewerHandle.present()`, which resolves to a
  `SlideShowSession` with `next`, `previous`, `goTo`, `exit` and `ended`).
  PowerPoint's Slide Show keys work, Esc always exits, hidden slides, slide
  ranges, looping and kiosk shows are honoured, and an end-of-show slide
  closes the show. New props: `allowPresent`, `presentShortcuts`,
  `slideShowMotion` (`prefers-reduced-motion` is followed by default: a
  crossfade of at most 200 ms and builds that jump to their end state), and
  the events `onSlideShowStart`, `onSlideShowEnd`, `onSlideShowSlideChange`
  and `onSlideShowDiagnostic`. `present()` must be called inside a user
  gesture; failures reject with a typed `SlideShowError` (`gesture-required`,
  `not-presentable`, `already-presenting`, `load-failed`, `cancelled`,
  `invalid-slide`). If full screen is refused (for example an iframe without
  `allow="fullscreen"`) the show runs in the window. The show draws with
  WebGL2 and falls back to Canvas 2D, within a bounded memory workspace
  (512 MiB desktop, 256 MiB mobile). Its code is a lazy chunk; the eager
  bundle ends smaller than before. Limits: custom shows play the whole deck,
  and macOS may capture F5.
  Every approximated or refused effect is reported through
  `onSlideShowDiagnostic`. See the README's "Slideshow" section.
- **Slideshow Presenter View, audio and video.** `present({ presenterView })`
  (and the Present menu's "Presenter View", or Alt+F5 / Shift+Alt+F5) opens a
  presenter window with the current slide, the next click or slide, speaker
  notes, an elapsed timer and clock, slide controls, an all-slides grid and an
  "Effect notes" panel. With the browser's Window Management permission the
  presenter window and the full-screen audience go to different screens
  ("Use both screens", "Swap displays"); the default `presenterView: 'auto'`
  opens the window only when that placement is ready, so a plain Present
  stays full screen on one screen. If the window is blocked, Presenter View
  runs inside the viewer and Alt+F5 switches it with the audience picture
  (`session.presenter` is `'window'`, `'swap'` or `'none'`). Audio, video,
  PowerPoint's media commands, sound across slides, transition sounds and
  sounds attached to animations (loop until next sound, stop previous sound)
  now play where the browser decodes the format; an undecodable clip keeps its
  poster and a refused autoplay offers "Click to play". Text builds by word
  and by letter animate each word or letter. Embedding: an iframe needs
  `allow="window-management"` for two-screen placement, and a sandboxed one
  needs `allow-popups` for the presenter window (the README's example no longer
  combines `allow-scripts` with `allow-same-origin`, which lets a same-origin
  frame remove its own sandbox), and a host CSP must allow officeview's
  stylesheet URL (the presenter window inherits it). The eager bundle stays
  under its ceiling (35,937 B). Limits: video plays in an overlay that shape
  effects do not move, and some Presenter View thumbnails show no pictures.
- **Slideshow 3-D transitions and Morph.** The 26 3-D transitions (vortex,
  switch, flip, ripple, honeycomb, prism, doors, window, ferris, gallery,
  conveyor, glitter, warp, shred and the prstTrans presets fall over, drape,
  curtains, wind, prestige, fracture, crush, peel off, page curl single and
  double, airplane and origami) draw as WebGL2 shaders; on Canvas 2D, or when
  a shader cannot draw, they play their 2-D look-alike, diagnosed. Morph (by
  object, word and character) pairs the objects two slides share and
  interpolates their position, size, rotation and colour on both backends,
  fading the rest. No catalogue row is pending any more: every effect except
  the never-supported ones (macros, OLE) plays as itself or its closest
  look-alike. The 3-D and Morph rows are
  approximations, not verified against PowerPoint captures. Limits: objects
  that differ in geometry, picture, group, table or chart crossfade; a Morph
  on the first slide, or under memory pressure, fades. The eager bundle is
  unchanged (35,935 B); the shaders and Morph are in the lazy slideshow chunk.

### Changed

- **Excel chart references into another workbook** (`[1]Sheet1!…`, directly or
  through a defined name) still read blank, and now carry a
  `chart-data-external-reference` diagnostic. External workbooks are never
  fetched in any format.
- **Fluent look** for the spreadsheet viewer, the page viewer and the shared
  shell: system font stack, 4px controls, 6px panels, soft layered shadows,
  Lucide icons, Excel-green cell selection, Fluent menus, sort/filter dialogs
  and mobile filter sheet.
- **Disallowed actions are hidden**: with `allowCopy={false}` or
  `allowPrint={false}` the Copy or Print button is hidden rather than shown;
  the blocking behaviour is unchanged.
- **The print guard is per instance**: `allowPrint={false}` hides only its own
  viewer from print output, so a sibling viewer that allows printing still
  prints.
- **Native controls follow the theme**: the theme root sets `color-scheme`
  (`light` or `dark`), so scrollbars, select option lists, checkboxes and the
  search clear button match the viewer theme. Scoped to the viewer; the host
  page's `color-scheme` is untouched.
- **A failed lazy chunk no longer blanks the host**: if the page viewer's
  toolbar chunk or zoom module cannot load (for example after a redeploy
  removed the old hashed file, or a CSP blocks it), the pages still render
  without the toolbar, or without zoom, and one `console.warn` is logged. If
  the interactive spreadsheet chunk cannot load, the viewer shows
  "Spreadsheet viewer could not load. Reload to retry." instead.

## [0.4.0] - 2026-10-03

The first release with more than the original three formats. Adds two whole
document formats, a page watermark, and header-driven policy for protected
downloads.

### Added

- **Rich Text (`.rtf`)** — parsed straight from the byte stream (RTF is plain
  text, not a zip, so it never goes through `OfficePackage`) and mapped onto the
  same intermediate model as `.docx`, so pagination, painting, search and
  selection come from the existing pipeline rather than a second renderer.
  Runs, font and colour tables, alignment, indents, spacing, page setup and
  `\sect` sections, `\uN` unicode with `\ucN` fallback skipping, `\'hh`
  code-page escapes decoded through `\ansicpgN` or the font's `\fcharsetN`,
  tables, inline `\pict` images, and list paragraphs.
- **OpenDocument text (`.odt`)** — rendered through the Word layout engine via a
  shared ODF core, so search, selection and zoom behave identically.
- **Watermarks** — per-page text via a `watermark` prop or an
  `X-OfficeView-Watermark` response header. Placed `center`, `tile`, `header` or
  `footer`, with rotation and opacity. Painted into the page bitmap so it
  travels with the document and the content sits on top of it.
- **Copy/print prevention policy** — `allowCopy` / `allowPrint` props, and
  `X-OfficeView-Protection` for server-driven policy. The header wins over the
  prop and is sealed to the source it arrived with.
- **Protected HTTP downloads** — `{ url, headers, credentials }` and `Request`
  sources for authenticated fetches, with progress.
- **Streaming ingestion** — `fetch()`, `Response`, `Blob` and `ReadableStream`
  sources with live progress via `loading={({ loaded, total }) => ...}`.
- **Zoom maths on the public API** — `clampZoom`, `clampPan`, `stepZoom`,
  `zoomAt`, `panTransform`, `pinchTransform`, `transformCss`, `MIN_ZOOM`,
  `MAX_ZOOM`, so a host can drive the same transform for its own chrome.
- A validation harness that renders the same fixtures through a native Office
  capture for side-by-side comparison (`validation/office-reference/`).

### Fixed

- Streaming: a test read a corpus binary that is fetched rather than vendored,
  so it failed on any fresh clone.
- RTF: four rounds of independently-found defects around code pages, unicode
  fallback skipping, nested list-marker groups and marker capture.
- Watermarks: centre placement sat half a text-width off (it also rotated about
  the text's right edge rather than its centre), tiled marks overlapped because
  spacing ignored text width, the mark polluted the text index, a comma in the
  header silently truncated the text, and spreadsheets/slides rendered unmarked.
- A flaky zoom test now waits for the invariant it claims instead of racing an
  unrelated signal, and its coverage was extended with the discriminating
  counterpart so it cannot pass vacuously.

### Known limitations

- Copy/print prevention and watermarks are deterrents, not DRM.
- RTF does not render `\emfblip`/`\wmetafile`, shapes, fields or embedded
  objects, and flattens nested tables.
- `.rtf` has no real-file corpus yet; the other formats do.
- Text layout uses browser `measureText` with no font shaping, so line breaks
  can differ slightly from Word's exact metrics.

[0.16.0]: https://github.com/julianshen/officeview/releases/tag/v0.16.0
[0.15.0]: https://github.com/julianshen/officeview/releases/tag/v0.15.0
[0.14.0]: https://github.com/julianshen/officeview/releases/tag/v0.14.0
[0.13.0]: https://github.com/julianshen/officeview/releases/tag/v0.13.0
[0.12.1]: https://github.com/julianshen/officeview/releases/tag/v0.12.1
[0.12.0]: https://github.com/julianshen/officeview/releases/tag/v0.12.0
[0.11.0]: https://github.com/julianshen/officeview/releases/tag/v0.11.0
[0.10.0]: https://github.com/julianshen/officeview/releases/tag/v0.10.0
[0.9.0]: https://github.com/julianshen/officeview/releases/tag/v0.9.0
[0.4.0]: https://github.com/julianshen/officeview/releases/tag/v0.4.0