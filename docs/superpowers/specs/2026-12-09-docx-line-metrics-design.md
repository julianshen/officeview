# Word line heights from font metrics — design

Status: proposed 2026-12-09. Owner chose approach 1 (built-in metrics table) in conversation.

## Why

Word documents in officeview run taller than in Word, so they paginate differently: page breaks fall elsewhere, and
long documents get more pages. Every single-spaced line is `1.35 × font size` (`LINE_HEIGHT_FACTOR` in
`src/docx/layout.ts`, unchanged since the first commit), for every font. Word uses the font's own line height, which
is 1.14–1.23 × for common Office fonts. On a Times New Roman test page, our text ran about 20% taller than Word's.

This came out of comparing equations with real Word (OMML follow-up #1). Line height matters there too, but it is a
general text-layout fix, so it ships on its own.

## What Word does (measured 2026-12-09)

Word 16.115 for Mac, 12 pt, `w:line="240" w:lineRule="auto"`, exported to PDF and rasterised at 288 and 720 dpi:

| Font | Word pitch / size | hhea (asc + desc + gap) / upm |
|---|---|---|
| Times New Roman | 1.150 | 1.1499 |
| Arial | 1.146 | 1.1499 |
| Calibri | 1.221 | 1.2207 |
| Cambria | 1.175 | 1.1724 |
| Georgia | 1.138 | 1.1362 |

- **Line height** = `(hhea ascender + |descender| + lineGap) / unitsPerEm × size`, within 0.4% for all five.
- **Baseline** sits `(lineGap + ascender) / unitsPerEm × size` below the line's top: the whole line gap goes above the
  text. Measured within 0.2 pt for Times New Roman, Arial, Calibri, Cambria, Georgia and Courier New.
- **The browser can't supply this.** Canvas `fontBoundingBox` has no line gap (Chromium: Times New Roman 1.11 vs
  Word's 1.15). Calibri, Cambria and Aptos are usually not installed, so canvas reports the substitute font (1.11 vs
  Word's 1.22).

## Goals

- Single, multiple (`auto`) and `atLeast` line spacing match Word's line heights and baselines for the fonts in the
  table, whether or not the browser has the font.
- Pagination follows: the same text breaks onto the same pages as in Word, within the limits of word widths.
- Equation lines (`officeMath`) and inline pictures keep growing by what stands proud of the text, now measured
  against the real text metrics.

## Non-goals

- `w:docGrid` / `linePitch` (East Asian line grid, common in zh-TW and ja documents). It isn't handled today and stays
  out; it is the next item if CJK pagination matters.
- Character widths: substituted fonts still have their own advances, so lines can still break at different words.
- PowerPoint and Excel text: their line spacing has its own rules.
- Windows Word differences: the table comes from the Mac font files Word ships. Windows Word computes from the OS/2
  `win` metrics plus the line gap; for the fonts below the totals agree, but this wasn't measured on Windows.

## Anti-goals

- No per-document heuristics or "looks closer" fudge factors. Every number in the table is read from a font file.
- Don't change `exact` line spacing, which is already right by definition.

## Approaches considered

1. **Built-in metrics table (chosen).** Ship `{ upm, ascender, descender, lineGap }` for common Office and system
   fonts, read from the font files Word ships and macOS's. Unknown fonts fall back to canvas metrics. Right for most
   real documents even when the browser substitutes the font.
2. **Canvas metrics only.** Simplest, but about 3.5% short for Times New Roman and 9% short for Calibri when it isn't
   installed (Calibri was Word's default for years, Aptos is today's).
3. **Approach 1 behind an opt-in flag first.** No baselines move now, but two layout paths would live side by side
   until the default flips. Not chosen.

## Design

- **`src/docx/line-metrics.ts`** (new): `FONT_LINE_METRICS`, keyed by lower-cased family name, values in font units,
  generated once by a script (`scripts/font-line-metrics.ts`) that reads `hhea`/`head` from font files and records
  each file's name and version. Initial list: Calibri, Calibri Light, Cambria, Aptos, Aptos Narrow, Candara, Consolas,
  Constantia, Corbel, Century Gothic, Book Antiqua, Garamond, Gill Sans MT, Franklin Gothic Book, Lucida Console,
  Century Schoolbook, Bookman Old Style, Times New Roman, Arial, Arial Narrow, Georgia, Verdana, Tahoma, Trebuchet MS,
  Courier New, Comic Sans MS, Impact, Microsoft Sans Serif; Segoe UI and the CJK defaults (PMingLiU, MingLiU,
  Microsoft JhengHei, MS Mincho, MS Gothic, SimSun, Microsoft YaHei) where a font file is available, otherwise left
  out. `lineMetrics(family, sizePt)` returns `{ ascent, descent, gap }` in px.
- **Unknown fonts:** `measure.metrics` (canvas `fontBoundingBoxAscent/Descent`, no gap). Where no canvas metrics exist
  (node without fonts), keep today's `0.8 / 0.2 × 1.35` split so headless output doesn't change for unknown fonts.
- **Line height per line, not per paragraph:** a line's single-spacing height is the largest `gap + ascent` over its
  runs plus the largest `descent`. Today the paragraph's largest font size is used for every line. An empty line uses
  the paragraph mark's run properties.
- **Spacing rules:** `auto` multiplies the single height (where the extra goes, above or below, is measured in Word
  before coding); `atLeast` is `max(value, single)`; `exact` unchanged.
- **Baseline:** `top + gap + ascent` (scaled for `auto`). The painter's `size × factor × 0.8` ascent goes; it reads the
  line's baseline from layout.
- **Equations and pictures:** the `holdsMath` and inline-picture code in `flush` uses the line's real text ascent and
  descent instead of `size × 1.35 × 0.8`. `MATH_LINE_CLEARANCE_EM` is re-checked against the Word capture in
  `compare-tmp` (OMML follow-up #1).
- **Tables, headers, footers, footnotes, text boxes** use the same line code, so they follow automatically.

## Verification

- A committed fixture `tests/fixtures/word-line-metrics/` with the Word PDFs' measurements (pitch and baseline per
  font, Word version, date) and a test that lays out the same documents and checks each font's line pitch within
  0.3 pt and baseline within 0.3 pt.
- Unit tests for: per-line height with mixed fonts; `auto` 1.15 / 1.5 / 2.0; `atLeast` below and above the single
  height; unknown font fallback; empty paragraph.
- A side-by-side sheet (Word PDF vs officeview) for the Times New Roman page used in the equations comparison and a
  Calibri report-style document, attached to the PR.

## Cost and baselines

A trial run with a flat 1.15 broke 27 tests in 11 files; about 20 tests in 8 files are docx tests (reference flow,
Word compatibility, equation line spacing, the stream recorder, docx and omml-docx goldens). The 12 corpus docx goldens
weren't run without the corpus files and will change too. The PR lists every changed expectation and golden for owner
approval before anything is re-recorded; existing test files get new tests appended, and changed expectations only
with that approval.

## Left to the builder

- Where Word puts the extra space of `auto` multiples (measure first).
- The exact list of CJK font files available to read.
- How `measure.metrics` exposes canvas metrics per family without measuring every run twice (cache by font string).
