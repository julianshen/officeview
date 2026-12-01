# Changelog

All notable changes to officeview are recorded here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project uses [semantic versioning](https://semver.org/spec/v2.0.0.html).

Note: releases up to and including v0.3.0 predate this file and are recorded only
in git history.

## [Unreleased]

### Changed

- **A server-rendered copy that takes too long now says so.** When a copy (a document selection, or a sheet selection in a streamed workbook) passes the server's render deadline, the server answers the new refusal `copy-timeout` instead of `policy-refused`, and the viewer shows "This selection took too long to copy. Try a smaller selection." instead of "Copy failed." Nothing is copied, counted or audited, as before. An older viewer reads the unknown code as `policy-refused`. Evidence: `docs/superpowers/specs/2026-11-07-server-streaming-design.md` (refusal table).
- **Conditional formatting that reads the clock is withheld after local midnight, until the document is reloaded; an Excel capture of that state registered nothing.** This entry has two parts.
  - **The withhold (a behaviour change):** when a workbook stays open past local midnight, the viewer now withholds the cells of rules that read today's date (time-period rules, formula rules calling `TODAY()` or `NOW()`) and the cells whose rules read a value computed from the clock at load. Before, it re-evaluated those rules for the new day while keeping the load day's `TODAY()` values, a state Excel had never been measured in. These cells keep their base formatting and are announced as unavailable (`cf-unmeasured-across-midnight`). Every other cell, and every same-day view, is unchanged.
  - **The capture (no behaviour change):** a pre-registered one-shot Excel 16.115 capture across the night of 2026-11-30 decided that nothing registers, so the withhold stays. Its screenshots were unmeasurable: on the night's 1920×1080 frames the grid markers rendered as (16,246,159), outside the pre-registered renderings, so 0 marker pixels were found. Excel's AutoRecover message bar was not the cause, contrary to the capture commit's message.
  - **Post-capture finding, not registered:** Excel's DisplayFormat moved the clock rules to the new day, but the screen kept the load day's paint until Calculate Now.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.25.
- **Percent thresholds in colour scales and icon sets now follow Excel's arithmetic.** Excel computes a percent threshold as lo + ((hi − lo)·p)/100 (multiplication first); the viewer used lo + (p/100)·(hi − lo), which can differ by one unit in the last place and so draw a colour-scale step or an icon bucket one off.
  - **Evidence:** pre-registered Excel 16.115 captures (`stage2-scale-percent-order`, `stage5-icon-percent-order`) matched multiplication first at every decisive cell for percent bounds, and the viewer's existing arithmetic for percentile bounds (unchanged).
  - **Formula bounds:** with that arithmetic a formula-resolved colour-scale bound is used as its exact value, so formula-bounded cells withheld until now paint (`scale:formula-bounds-v2`).
  - **Reach:** 31 captured cells repainted (each now Excel's colour or icon) and 77 newly painted, all at Excel's fill; no correctly painted cell changes. Data bars are unchanged.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.24.
- **Some 3-colour colour-scale cells are now withheld.** The affected cells lie strictly inside the upper segment of a 3-colour Excel colour scale, between the midpoint and the maximum, with any kind of bounds. They are withheld when the interpolation step is a whole number on some colour channel.
  - **Why:** a dedicated Excel 16.115 capture (`stage2-scale-num-segment`) showed Excel drawing such cells one unit off production's interpolation at some fractions (1/3, 2/3, 1/5, 1/7, 1/15) but not at others. No pre-registered explanation matched.
  - **What you see:** these cells keep their base formatting and are announced as unavailable (`cf-unmeasured-upper-segment-whole-product`).
  - **Reach:** this stops 5 mispainted cells of a min / percentile / max scale. It also withholds 17 cells, across 5 captured cases, that were already painted correctly.
  - **Unchanged:** the lower segment, 2-colour scales and every other cell paint as before. No capability changed (345 verified).
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.15.
- **Follow-up measurement of those colour-scale cells, and a slightly wider withhold.** A second Excel 16.115 capture (`stage2-scale-upper-whole`, exploratory) drew each of 127 test cells either at the viewer's interpolation or exactly one step closer to the midpoint colour.
  - **What it showed:** which cells move depends on how the cell's position works out in floating point, not on the fraction itself, the colours or the scale's span. No candidate formula explains it.
  - **What changes:** the upper-segment withhold now also catches a step that lands within a tiny tolerance (1e-11) of a whole number. Before, it caught only exactly whole products. Excel moved such cells too, where the computed position missed the whole number by a rounding error.
  - **Reach:** 2 more captured cells are withheld. Both were painted correctly before (`stage2-scale-thresholds` E4 and its replica). No capability changed.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.16.
- **A third measurement of those cells, and a new withhold for 2-colour scales and lower segments.** A pre-registered Excel 16.115 capture (`stage2-scale-upper-window`) tested whether upper-segment cells under min, percent or percentile bounds, which land within 1e-11 of a whole step, could be painted again.
  - **What it showed:** neither pre-registered reading matched. Excel drew most such cells one step smaller, but not all. So these cells stay withheld, and nothing was registered.
  - **A mispaint found:** Excel drew 2-colour scales and 3-colour lower segments one step smaller wherever the computed step lands a rounding error below a whole number. The viewer painted them one step off.
  - **What changes:** those cells are now withheld (`cf-unmeasured-guard-boundary`). They keep their base formatting and are announced as unavailable.
  - **Reach:** 14 captured cells, all in this test workbook, all mispainted before; no correctly painted captured cell is lost. No capability changed.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.17.
- **Those 2-colour and lower-segment cells paint again, exactly.** A pre-registered Excel 16.115 capture (`stage2-scale-raw-floor`) tested how Excel draws a step that lands a rounding error below a whole number in 2-colour scales and 3-colour lower segments.
  - **What it showed:** Excel drew all 67 test cells at the raw floor of the step, with no rounding tolerance. That covers min / max, percent, percentile, literal, inverted and mixed bounds, the midpoint-above-max re-sort, both colour orders and four spans. All 34 control cells drew as expected. The pre-registered reading `raw-floor` matched and is registered (`scale:guard-boundary-raw-floor`; 346 verified capabilities).
  - **What changes:** these cells are painted at Excel's colour instead of being withheld (`cf-unmeasured-guard-boundary`).
  - **Reach:** 81 captured cells paint exactly: the 14 withheld after `stage2-scale-upper-window` and the 67 of this capture. No captured cell is mispainted, and no other cell moves.
  - **Still withheld:** a 3-colour lower segment bounded by two literal `num` thresholds (the earlier num-segment withhold), a segment with a formula bound in this shape, and every upper-segment cell the earlier withholds cover.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.18.
- **Data bars over all-equal ranges now paint where Excel's drawing is measured.** Before, every data bar whose numeric cells were all equal was withheld.
  - **Lowest / highest value bounds (min/max), all equal:** the bar is half the cell's bar span. It carries no "N% of range" text, since the value has no position in a zero-width range. That holds at 0/100 lengths for the default direction and for explicit left-to-right or right-to-left bars (the right-to-left half grows from the right edge), and at the default 10/90 lengths for the default direction.
  - **Number bounds with a real range (for example num 0/100) over equal values:** the bar is drawn as for any other value: full at the top bound, the minimum length at the bottom one (no bar at 0/100), proportional in between, and announced at the value's position. All-negative bounds draw at 0/100 only.
  - **Why:** a pre-registered Excel 16.115 capture (`stage3-bar-all-equal`) matched exactly one reading per shape at every test cell, and every control cell drew as expected (`bar:all-equal-distinct-bounds`, `bar:degenerate-equal-ltr`, `-rtl`, `-10-90`; 350 verified capabilities).
  - **Reach:** 51 captured cells now match Excel's pixels: the 36 all-equal cells of that capture (at the bottom bound under 0/100, C2:C4 draw no bar, as Excel), `stage3-bar-degenerate` B2:B6 and `stage3-bar-geometry` H2:H6 and I2:I6. No captured cell is mispainted, and no other cell moves.
  - **Still withheld:** a single numeric cell, equal number bounds (num 0/0), number bounds of mixed sign, gradient or bordered bars, formula bounds, the explicit-direction bars on a right-to-left sheet, and percent or percentile bounds over equal values.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.19 and §14.z.20.
- **3-colour scales with two number thresholds paint their lower half again.** Cells in the lower segment of a 3-colour scale whose bounds are both literal numbers were withheld at most positions, because Excel had drawn two upper-segment cells of that shape one step off.
  - **What it showed:** a pre-registered Excel 16.115 capture (`stage2-scale-literal-lower`) drew all 46 test cells in the lower segment exactly as the viewer computes any lower segment, across two palette kinds, both colour orders, five spans and negative, fractional and re-sorted bounds. All 20 control cells drew as expected.
  - **What changes:** those lower-segment cells are painted at Excel's colour instead of being withheld (`cf-unmeasured-num-segment-fraction`).
  - **Reach:** 114 captured cells paint exactly; no captured cell is mispainted, and no other cell moves.
  - **Still withheld:** the upper segment of such a scale, where Excel's drawing is still unexplained.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.21.
- **3-colour scales paint their upper half exactly.** Cells in the upper segment of a 3-colour scale were withheld at whole step products and wherever both thresholds were literal numbers, because Excel drew some of them one step off the viewer's rounding.
  - **What it showed:** a search over all 302 captured upper-segment cells found one arithmetic that reproduces every one (Excel's position on the whole scale, 1 + f, then the local fraction (1 + f) − 1 and floor). A pre-registered Excel 16.115 capture (`stage2-scale-upper-segment`) then drew all 86 test cells exactly so, including six where it moves some channels of a cell and not others, and cells a few ulps below the maximum.
  - **What changes:** those cells are painted at Excel's colour instead of being withheld (`cf-unmeasured-num-segment-fraction`, `cf-unmeasured-upper-segment-whole-product`, `cf-unmeasured-upper-near-top`).
  - **Reach:** 349 captured cells paint exactly; no captured cell is mispainted, and no other cell moves.
  - **Still withheld:** a formula-bounded upper segment, a scale colour that is not opaque, and non-default colour spaces or roundings.
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.22.
- **Formula-bounded colour scales stay withheld where they did.** A pre-registered Excel 16.115 capture (`stage2-scale-formula-bounds`) tested whether a formula bound (a cell reference or an expression) is used exactly as the same number typed in, or rounded to 15 digits first.
  - **What it showed:** Excel used the exact number in seven of eight groups, but a percent bound drew as if rounded; the likelier cause is how Excel computes a percent threshold, which is not yet measured.
  - **What changes:** nothing. Formula-bounded cells at a rounding boundary stay withheld (`cf-unmeasured-guard-boundary`, `cf-unmeasured-upper-segment-whole-product`, `cf-unmeasured-upper-near-top`).
  - Evidence: `docs/validation/xlsx-cf.md` §14.z.23.

### Added

- **Excel colour scales with a formula bound that reads a blank cell.** A colour-scale `type="formula"` bound that evaluates
  to a blank cell now reads as 0 in any position (first, last, or the midpoint of a 3-colour scale), which is what Excel
  16.115 does (`formula:cfvo-nonnumeric-blank`, matched reading `zero`; 345 verified capabilities, 51 Stage 5). That
  includes a relative bound whose A1 window wraps off the sheet onto a blank cell. Still withheld: a bound that evaluates to
  text, to the empty string of `=""` or to an error (`formula:cfvo-nonnumeric-text`, `-empty-string`, `-error`, matched
  `withheld`). Excel paints nothing for such a rule, and the viewer keeps the rule unresolved, so the cell keeps its base
  formatting and is announced as unavailable, and no lower-priority rule paints in its place. Non-numeric bounds of data
  bars and icon sets, and boolean results, stay withheld too. Evidence: `docs/validation/xlsx-cf.md` §14.z.14.

- **Excel colour scales over several ranges.** A colour scale whose range lists several rectangles (for example
  `B2:B5 D2:D5`) now paints, with its statistics (min, max, percentile midpoint) taken over all of its ranges together,
  which is what Excel 16.115 does (`scale:scope-disjoint`, matched reading `union`; 341 verified capabilities). This also
  unlocks the multi-range colour scales with formula bounds, which agree with their Excel captures. Newly withheld: a
  cell of a 3-colour scale that lies strictly inside a segment bounded by two literal `num` thresholds where the segment
  fraction times 2^20 is not a whole number (for example num 0/30/60 at values 40 and 50). Excel drew such cells one unit
  higher per colour channel than the viewer's interpolation, by a rule not yet explained, so they keep their base
  formatting and are announced as unavailable until a follow-up measurement settles it. Still withheld: colour
  scales over hidden rows, merged cells, whole columns or duplicated blocks, and overlapping scales. Evidence: `docs/validation/xlsx-cf.md` §14.z.13.

- **Excel formula conditional formatting rules (view-only).** "Use a formula" rules, `cellIs` rules whose value is a
  reference or a formula, and text, blank and error rules whose formula differs from the one Excel writes are now
  evaluated per cell by a bounded formula evaluator, compose with the other rule kinds, and paint wherever Excel 16.115's
  own rendering verifies them (47 Stage 5 capabilities): the formula dialects, relative and pinned anchors and the edge
  wrap, number/boolean/blank/error truth, the logical, information, text, math, aggregate, conditional-aggregate, date,
  row/column and `TODAY()` functions, hoisted whole-column aggregates (an error in the column propagates, as Excel shows) and `COUNTIF` frequency, reference, relative,
  expression and blank `cellIs` operands, divergent predicates, saved values under manual calculation, stopIfTrue and
  priority composition with fills, scales and bars, references to other sheets (also as a `cellIs` operand), formula
  colour-scale bounds, formula data-bar bounds, formula icon-set thresholds (measured against a glyph key captured at the centred placement
  Excel gives Normal-style cells) and the x14 standalone colour scale. On Excel's own oracle workbooks every formula cell is
  Excel's reading or withheld. Everything else keeps its base formatting and is announced as unavailable: shapes Excel
  rewrites or refuses (`activePresent` on scales, bars and icon sets; a time-period formula that differs from its
  period; a reference to a missing sheet; a non-numeric formula bound), readings production does not implement (text and
  range truth, error operands), and stopIfTrue ahead of an icon set.

- **Excel formula conditional formatting: relative formula bounds of colour scales, data bars and icon sets.** A
  bound such as `=MAX(B2:B7)` written on a rule's first cell now paints, read the way Excel 16.115 reads it: as if the
  formula sat in A1, so the example reads `MAX(A1:A6)`. This covers colour scales, data bars and icon sets on one range,
  and icon sets and data bars on several ranges (relative or absolute bounds) (`formula:cfvo-relative` and
  `formula:cfvo-scope-multi-range`, reading `anchor-a1`; 47 Stage 5 capabilities, 340 verified in total). Still
  withheld at the time: colour scales over several ranges (since published, see above), and a bound whose shifted window
  leaves the sheet and reads blank cells (a non-numeric bound). Evidence: `docs/validation/xlsx-cf.md` §14.z.11–§14.z.12.

- **Excel formula conditional formatting: an error in a whole-column aggregate propagates.** A rule such as
  `A2>AVERAGE($A:$A)` or `A2=MAX($A:$A)` over a column that holds an error (`#DIV/0!`) formats no cell, which is what
  Excel 16.115 shows. Viewer behaviour does not change: it already evaluated these rules that way, and the reading
  (`error-propagates`) is now registered and published as the 44th Stage 5 capability
  (`formula:hoist-aggregate-errors`), which takes the verified total to 336. Evidence: `docs/validation/xlsx-cf.md` §14.z.9.

- **Excel time-period rules (view-only): a rule's formula is classified, not ignored.** A conditional formatting
  "dates occurring" rule whose `<formula>` is the one Excel itself writes for its period (today, yesterday, tomorrow,
  last 7 days, this/last/next week, this/last/next month) is evaluated as before. A rule whose formula disagrees with its
  `timePeriod` attribute used to paint from the attribute; it is now withheld, because Excel evaluates the formula and which
  of the two it follows is measured only in Stage 5 (`formula:predicate-timeperiod-divergent`). Every Stage 1 clock
  measurement is unchanged. A time-period rule on several ranges also stays withheld while multi-range anchoring is
  unmeasured.

- **Excel icon sets (view-only).** Conditional formatting icon sets now evaluate and paint in resident, worker-backed
  and paged views, in print and export, wherever Excel 16.115's own rendering verifies them. Buckets follow Excel's
  readings for every built-in family (base and x14), num, percent, percentile and mixed thresholds, `gte`, `reverse`,
  custom icon lists with `NoIcons`, degenerate and out-of-domain scopes, participation and scope shapes; on Excel's
  own oracle workbooks production's icon equals Excel's glyph class on 549 cells and disagrees on none. The icons are
  original vector glyphs (no Microsoft artwork), drawn to Excel's measured frame and colours; 39 of the 54 glyph
  classes pass the approximation check and the other 15 (stars, ratings, flags and a few redrawn classes) stay
  withheld. An icon paints only on the measured geometry: Calibri 11 regular on 15, 18 or 30 pt rows (including the
  sheet default height), centred, or bottom-aligned on a row whose every cell is Calibri 11 regular, with left text or
  short right-aligned numbers; everything else keeps its base formatting with no icon. A painted icon announces 「圖示 b/k」 / "Icon b of k";
  a withheld one announces "Conditional formatting unavailable". Details are in `docs/validation/xlsx-cf.md` §12–§13.

- **Excel data bars (view-only).** Conditional formatting data bars now paint in resident, worker-backed and paged
  views, in print and export, wherever Excel's own rendering verifies them: solid and gradient fills (gradient toward
  white over the bar's length, with or without a border), borders, min/max, number (`num`) and automatic bounds (percentile bounds
  when every value lies within them), Excel's default 10/90 lengths, the dotted axis with negative bars, left-to-right and right-to-left, theme/indexed colours,
  automatic axis and negative colours, `showValue="0"`, and composition with fills and colour scales. Every geometry
  was measured from Excel 16.114 captures and the painter reproduces them (555 painted bars compared with Excel's
  pixels, edges within 1 px; 255 gradient bars compared in colour within 8 per channel, 250 of them also in geometry). Shapes whose captures could not discriminate
  the question (percent bounds, positional bounds, merged hosts, minimum visible width, copy text and the
  default negative border), equal or single-value scopes, values beyond num/percentile/formula bounds, stop-if-true bars,
  standalone x14 bars and every unresolved shape stay withheld
  with their base formatting and announce "Conditional formatting unavailable". A painted bar announces
  "Data bar, N% of range" (「資料橫條 N%」 in zh-TW). Conditional formatting preparation is bounded by a deterministic work-unit cap instead of a
  50 ms wall clock, so whether a rule paints no longer depends on machine load. Details are in
  `docs/validation/xlsx-cf.md` §11.

- **Excel colour scales (view-only).** Two- and three-colour conditional formatting scales now paint in
  resident, worker-backed and paged views, in print and export, with min/max/num/percent/percentile thresholds,
  theme/indexed/rgb endpoint colours and fill-slot composition against other rules. Fills match Excel's display
  format exactly on 364 of 398 measured cells; the other 34 stay withheld and keep their base formatting
  (overlapping scales, expression rules with stop-if-true, text cells under a lower fill, and scales over hidden
  rows, merged regions, disjoint ranges, whole-column or duplicated scopes, or non-Office theme palettes, whose Excel behaviour the saved fixtures
  could not discriminate and which are re-measured later). Three-colour inversions and ties, lone out-of-range
  percent or percentile bounds, and equal-priority fills with the scale first also stay withheld. Accessible descriptions read the cell's
  position in the range. Formula thresholds, `activePresent`, and standalone x14 scales remain unresolved.
  Details are in `docs/validation/xlsx-cf.md`.

- **Pivot slicer and timeline controls (Stage 5, view only).** Single-target slicer
  selection/clear and timeline range, level and clear actions update resident or
  worker-backed pivots without editing the file. Timeline labels use measured
  English/Traditional Chinese caption conventions; unknown locales retain fallback.
  Unmeasured modifier/multi-select gestures, table slicers, multi-target UI controls,
  cross-filter ordering, timeline dragging and scrolling remain unavailable.
  Selection admission now precedes item copies, hidden-item comparison is linear,
  and linked staging retains construction memory until cancelled producers drain.

- **Excel table and pivot table styles, slicers and timelines (view-only).**
  - Excel tables now draw in their table styles: the 60 built-ins and custom styles, with the header, totals,
    first/last column and stripe flags. Cell formats layer over the style as in Excel, and as in Excel there are no
    gridlines inside a pivot and none under a filled table or pivot cell.
  - Pivot tables are shown as saved, in their pivot styles (84 built-ins and custom), with `formats` overrides, the
    compact indent and Excel's buttons. The interactive viewer draws the ± and field dropdowns; page mode and export
    draw what Excel prints.
  - Slicers and timelines are drawn per style, with item states, columns, scroll position, timeline level and
    selection.
  - Pivot charts keep their link to the pivot table but draw no field buttons. Excel for Mac draws no pivot-chart
    field buttons, and neither do we; Excel for Windows does, and we have no Windows reference to match yet.
  - The page viewer, print and PNG/PDF export, the interactive viewer and large workbooks opened through the viewer
    worker draw the same styles and pivot `formats`, and say why a pivot is not styled. In the worker each
    pivot, pivot cache, slicer and timeline part is read up to 8 MiB on desktop and 4 MiB on mobile; a pivot over
    that limit shows its cells with their stored formatting, and says so.
  - A pivot whose saved layout is missing or invalid also shows its cells with their stored formatting, with a
    diagnostic, and never stops the rest of the workbook from rendering.
  - The code is lazy chunks, loaded only for workbooks that need them, in the viewer worker too: a large workbook
    without a styled table, pivot, slicer or timeline loads none of it.
  - Pivot interaction (expand and collapse, filter, sort, field list) and clicking slicers and timelines come in
    later releases.
- **Excel reference comparison for tables, pivots, slicers and timelines.** `bun scripts/pivot-compare.ts --stage 1`
  compares the viewer with Excel for Mac 16.114 captures of every built-in table, pivot, slicer and timeline style
  and of the pivot layouts; 237 of 239 cases pass. Per-case tolerances and the known differences are in
  `docs/validation/xlsx-pivots.md`.
- **Pivot recomputation engine (library only; no visible change yet).** Pivots can be recomputed from the cache
  records saved in the file: layout forms, subtotals and grand totals, every summary function and "show values
  as" mode, sorting, label/value/top-10/date filters, date and number grouping, and calculated fields. A
  faithfulness check compares the result with the file's saved cells. Nothing calls the engine yet; pivot
  interaction (Stage 3) will use it, and only when a pivot is proven faithful.
  - The engine is checked against 126 Excel-saved cases built by driving Excel for Mac 16.114; 120 match Excel
    cell for cell, and the other 6 are refused with a named reason: variance and standard-deviation totals, one
    sort case and calculated items. No case mismatches. Behaviours Excel was not measured on are refused, not
    guessed.
  - 1,000,000 records compute in about 140 ms (axes and values). The code is in the lazy pivots chunk; the eager
    bundle is unchanged.
- **Pivot tables you can change, in the interactive viewer.** The ± buttons and field dropdowns now work, with the
  mouse or the keyboard. The grid stays one Tab stop: move to a cell with a pivot control, then press Alt+↓ to
  open its filter or report-filter menu, or Alt+→ / Alt+← to expand or collapse its item. The cell's description
  names the control and its key.
  - **What you can do:**
    - expand and collapse an item, an entire field or everything;
    - choose items;
    - set a label, value, date or top-10 filter, or clear filters;
    - sort by label or by value;
    - pick a report-filter (page) item;
    - go back with **Reset to saved view**.
  - **Faithful pivots only.** Only pivots the engine proves faithful to the file's saved cells become interactive.
    Others stay exactly as saved and say why.
  - **The result is Excel's.**
    - Captions are computed as Excel writes them, including the zh-TW ones.
    - Linked pivot charts redraw, one series per column line.
    - Columns autofit the way Excel does unless you resized them.
    - A pivot that refreshes on open is rebuilt from its source range on its first change.
  - **Formulas follow the change.** Cell references into a pivot, ranges over it and `GETPIVOTDATA` recompute, and so
    do the charts on those cells.
    - When a formula can't be recomputed, it keeps its value and the sheet says it may be out of date. That covers
      formulas whose recompute is over a work limit, and `GETPIVOTDATA` arguments of a shape Excel was not measured on.
      Each such cell also gets a small corner mark; its tooltip, and the cell's description for screen readers, say
      why.
    - Large workbooks opened through the viewer worker don't recompute formulas. They show that notice instead.
  - **Refusals.**
    - A change that would grow a pivot over a value or over another pivot commits as Excel 16.114 saves it. The pivot
      shows one `#SPILL!` cell at its top-left, its other cells are empty, and the column widths are kept. The
      announcement names the blocking cell. A later change that fits shows the pivot again, and Reset shows its
      saved view.
    - A change that would cover a merged cell, a spill range or a noted cell is still refused, with a message that
      names the cell, because Excel was not measured on those. So is an overlapping change to a pivot with linked
      charts or page fields.
    - Sheet sort refuses on a range that touches a pivot, with Excel's message.
    - Sheet filter refuses on a range inside a pivot. A filter beside a pivot is allowed, as in Excel.
  - **Large workbooks.** Workbooks opened through the viewer worker change their pivots in the worker, with the same
    results. A change stays when you switch sheets and back.
  - **Print** shows a changed pivot as saved, and the formulas and charts that read it print their saved values too.
  - **Checked against Excel.** The changes are checked against 57 Excel-saved interaction cases built by driving
    Excel for Mac 16.114, plus 7 hand-run recipes: every expand, collapse, filter, sort and page case matches Excel's
    saved layout, and so do the chart, autofit, `GETPIVOTDATA` and refresh cases. Details are in
    `docs/validation/xlsx-pivots.md`.
- **Pivot table field list, value field settings, and grouping.** The interactive viewer now lets you restructure
  pivot tables, configure value aggregations, and group date or numeric fields.
  - **Field list panel:**
    - Open the field list from the toolbar or field dropdown menus;
    - Search fields with real-time filtering, or sort the field list A–Z;
    - Check fields or drag-and-drop them between the four placement areas (Filters, Columns, Rows, Values);
    - Move Values (`-2`) between Rows and Columns, position Values first among row fields, reorder data fields, or
      remove all fields down to an empty pivot canvas;
    - Docked desktop side panel reflows the grid alongside the sheet; coarse-pointer and narrow displays switch to a
      bottom sheet;
    - **Reset to saved view** restores the original layout from the file.
  - **Value field settings:**
    - Open settings from Values field dropdowns, field list chips, or the grid Values button;
    - Choose from 11 summary functions (`Sum`, `Count`, `Average`, `Max`, `Min`, `Product`, `Count Numbers`, `StdDev`,
      `StdDevp`, `Var`, `Varp`);
    - Configure 15 "Show Values As" calculation modes (including `% of Grand Total`, `% of Column Total`, `% of Row Total`,
      `Difference From`, `% Difference From`, `Running Total In`, `% of Parent Total`, and `Rank`), with dynamic base
      field and base item (`(previous)`, `(next)`, or explicit items);
    - Apply 15 built-in number format presets (General, Currency, Accounting, Percentage, Date, Text) or retain existing
      custom format IDs without authoring styles parts (Ruling S4-I);
    - Custom names or localized default captions (`加總 - ...`, `平均值 - ...`), with duplicate disambiguation
      (`Sales2`, `Sales3`).
  - **Grouping:**
    - Group date fields by seconds, minutes, hours, days, N-day intervals (e.g. 7-day buckets), months, quarters, or
      years, forming multi-level date hierarchies (such as Years › Quarters › Months) with virtual parent fields;
    - Group numeric fields by start, end, and interval bounds, coalescing blanks and negative values into the lower bound
      bucket (`<start 或 (空白)`);
    - Regroup to adjust intervals or hierarchy levels, and ungroup to restore original base fields and items;
    - Ungroup saved manual discrete groups (ad-hoc selection grouping is out of scope, Ruling S4-J).
  - **The result is Excel's:**
    - Linked pivot charts update categories, series, and shapes when fields move, data fields are added or removed, or
      Values moves between Rows and Columns;
    - Cell references and `GETPIVOTDATA` recompute when measures are renamed or recalculated;
    - Inline off-axis fields materialize into cache shared items in first-appearance order, preserving mixed types and blanks;
    - Cross-axis moves between Rows and Columns preserve sorts, filters, hidden items, and collapsed states (Ruling S4-E).
  - **Refusals:**
    - Arbitrary new custom format strings without an existing style refuse (Ruling S4-I);
    - Creating ad-hoc manual groups from grid selection refuses (Ruling S4-J);
    - Grouping on the Filters (page) axis refuses;
    - Variance and standard deviation with subtotals or grand totals refuse as `pivot-values-unsupported` (S2-AA);
    - Unmeasured or contradictory caption locales refuse as `pivot-caption-locale`, requiring an explicit custom name;
    - Pre-allocation memory admission refuses changes exceeding memory quotas (`pivot-memory-limit`) and refunds holds
      without leaking.
  - **Large workbooks:** Paged workbooks opened through the viewer worker support all field list moves, value settings,
    and grouping operations in the worker with the same results and strict candidate memory admission.
  - **Checked against Excel:** Verified against 46 Stage 4 Excel-saved interaction cases built by driving Excel for
    Mac 16.114, plus 36 reclassified Stage 2 cases: all match Excel's saved layout cell for cell. Details are in
    `docs/validation/xlsx-pivots.md`.

### Fixed

- **Conditional formatting now draws under React StrictMode.** In development builds wrapped in `<StrictMode>`, the
  interactive sheet viewer (`interactiveSheets`) drew no data bars, colour scales, icons or highlights, though their
  accessible labels were present, and each paint recorded a `cf-resource-limit` diagnostic. Production builds were not
  affected.

- **Formula conditional formatting reads text the way the worksheet does.** A formula rule used to count characters
  under a different Unicode compatibility version from the workbook's own formulas, so `LEN` of an emoji was 1 in a
  rule but 2 on the sheet, and `=LEN($A$1)=1` painted where Excel's worksheet semantics say it is false. Rules now
  evaluate under the workbook's own compatibility version (a parsed workbook: UTF-16 code units, as its formulas).

- **The worker-backed view no longer reads the clock for sheets whose rules never use it.** Conditional formatting
  in the worker sampled the clock on every preparation; it now samples it once, only when a rule reads it (`TODAY()`,
  a time-period rule), as the resident view already did.

- **The forced-paged view announces its painted data bars** ("Data bar, N% of range") instead of "Conditional formatting unavailable", deciding each bar from the host the frame paints it in.

- **Conditional-formatting cell text recovers instead of sticking on base formatting.**
  When a CF text preparation failed or was refused while the worker was still
  loading, the cell kept its base text even after the worker could serve the
  CF format. A scopeless preparation now retries on worker updates (dropping
  the failed cache entry and re-reading fresh), bounded per key so a
  persistently refused preparation fails closed to base text.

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

[0.10.0]: https://github.com/julianshen/officeview/releases/tag/v0.10.0
[0.9.0]: https://github.com/julianshen/officeview/releases/tag/v0.9.0
[0.4.0]: https://github.com/julianshen/officeview/releases/tag/v0.4.0