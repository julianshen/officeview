# officeview

React components that render Office documents (Word `.docx`, Excel `.xlsx`, PowerPoint `.pptx`, Writer `.odt`, Rich Text `.rtf`) on an HTML `<canvas>` — pixel-faithful rendering, **not** translation into DOM/HTML. Works on desktop and mobile browsers.

**[Website](https://julianshen.github.io/officeview/)** · [Documentation](https://julianshen.github.io/officeview/docs/) · [Guides](https://julianshen.github.io/officeview/guides/) · [Examples](https://julianshen.github.io/officeview/examples/) · [Live demos](https://julianshen.github.io/officeview/demos/) · [Playground](https://julianshen.github.io/officeview/playground/)

Standalone [Vite](examples/vite-react) and [Next.js](examples/nextjs) projects are in [`examples/`](examples).

To let a language model read and move the viewer, [`@officeview/assistant`](packages/assistant) turns a viewer `ref` into seven tools (outline, text, cells, search, show a match, go to, slideshow) with JSON Schema definitions and one `run(name, input)` function. It makes no model call itself and has no runtime dependency; you pass its definitions to your own model and its calls back to `run`. It is not published yet.

## Architecture

```
OOXML/ODF bytes (zip) ──▶ OfficePackage (cached part reader)
                      ├─▶ parseDocx  ──▶ layoutDocx (line-breaking, pagination) ─▶ renderPages
                      ├─▶ parseOdt ──▶┘  (Writer maps onto the same flow model)
                      ├─▶ parseXlsx  ──▶ computeMetrics (fixed grid)           ─▶ renderSheet
                      └─▶ parsePptx  ──▶ slideMetrics (EMU geometry)           ─▶ renderSlide
                                                      │
                              <OfficeFile> (auto-detect + async load) ─┴─▶ <OfficeDoc>
                                                                          stacked per-page canvases,
                                                                          DPR-aware + hi-dpi when zoomed,
                                                                          responsive width,
                                                                          pinch/drag/wheel zoom,
                                                                          in-viewer text search
```

- **OOXML/ODF parsed directly** (JSZip + fast-xml-parser) — no HTML intermediate
- Coordinates: DOCX in twips→px (96dpi), PPTX in EMU→px, XLSX in px
- Per-page `<canvas>` stacked in a native scroll container; native momentum scroll at fit, transform-pan while zoomed
- `devicePixelRatio`-aware backing store (capped 3x); when zoomed, only *visible* pages re-render at the zoom-aware scale
- `ResizeObserver` (with fallback) keeps page scale responsive to container width
- Canvas 2D text layout via `measureText`; Word documents, slides and shape text can opt in to [HarfBuzz shaping](#text-shaping-harfbuzz)

This diagram describes the default page path. Opt-in XLSX sheet mode uses a
resident/paged source and bounded viewport tiles; see the interactive viewer below.

## Usage

```tsx
import { OfficeFile } from 'officeview'
import 'officeview/style.css'

<OfficeFile data={fileBytes} loading={<Spinner />} />
```

**Import the stylesheet once** (since 0.5.0). The viewer chrome (toolbar, status
line, menus, dialogs, spreadsheet headers) is styled by `officeview/style.css`;
without it the viewer renders unstyled. The stylesheet is self-contained and
scoped: it ships no reset or preflight, and every rule targets the viewer's
theme root, so it never restyles the host page. When the stylesheet is missing,
the viewer logs `[officeview] style.css not loaded` once per page.

**Dependencies.** The chrome uses `lucide-react` for icons and
`motion` (pinned to `15.0.3`) for animation, both loaded only in lazy chunks.
Because the pin is exact, a host that also depends on a different `motion`
version will ship two copies of it.

**Entry points.** The package has four:

| Import | What it is |
| --- | --- |
| `officeview` | The components, the loaders and the low-level parse and paint API. |
| `officeview/style.css` | The viewer stylesheet (required, see above). |
| `officeview/worker` | The viewer worker, for large spreadsheets (see [Interactive spreadsheet viewer](#interactive-spreadsheet-viewer)). |
| `officeview/core` | A React-free entry for [server streaming](#server-streaming): `isStreamSource`, `StreamSourceMisuseError`, the `StreamSource` type and `loadStreamRuntime()`, which loads the stream client code on demand. It imports no parser or painter. |

Or with a pre-parsed model:

```tsx
import { OfficeDoc, loadOfficeFile } from 'officeview'
const doc = await loadOfficeFile(bytes)
<OfficeDoc document={doc} />
```

The format is detected from the bytes, so `.docx`, `.xlsx`, `.pptx` **and `.rtf`
all go through the same `loadOfficeFile`**. To parse RTF directly, use
`parseRtf(bytes)`, or `isRtf(bytes)` to test the magic without loading:

```tsx
import { parseRtf } from 'officeview'
const doc = parseRtf(rtfBytes)
```

### Props worth knowing

```tsx
<OfficeDoc
  document={doc}
  theme="dark"              // 'light' | 'dark' | 'system' (default: follow the OS)
  title="Q3 report.docx"    // file name in the identity bar (OfficeFile derives one)
  showToolbar={false}       // hide the identity bar and the dock band
  showZoomControls={false}  // hide the zoom controls
  showSearch={false}        // hide Find (Cmd/Ctrl+F opens it otherwise)
  pageGapPx={16}
  watermark={{ text: 'CONFIDENTIAL', placement: 'tile' }}
/>
```

- `theme` sets the colour theme; see [Theming](#theming). `<OfficeFile>` passes
  it, `showToolbar` and `title` through.
- `title` overrides the file name shown in the identity bar. Without it,
  `<OfficeFile>` uses the `File` name, the last URL path segment or a
  `Content-Disposition` filename when one is available; with no name only the
  mark and a kind tag show.
- `showToolbar` (default `true`) controls the page viewer's chrome (Word,
  PowerPoint, RTF, ODT and static XLSX): the identity bar above the pages and
  the desk band below them. Hosts with their own UI can turn both off. On the
  spreadsheet viewer it hides the identity bar only.

The chrome has three parts:

- **Identity bar** (56 px, 48 px compact), above the pages: the officeview
  mark, the file name, an **extension tag** (`.docx`, `.xlsx`, `.pptx`…, taken
  from the file name; a name without one shows the document kind), a **View
  only** chip, and Find. The extension tag is the only format identity: there
  are no per-application colours or letter tiles.
- **Command dock**, a slate slab over the desk band under the pages: page
  navigation (previous/next with "3 / 12", "Slide 3 / 12" for PowerPoint),
  Copy, Print and, for PowerPoint, the **Present** primary button. The band
  takes the pages' backdrop and its own height (64 px, or 76 px in a narrow
  pane), so the dock never covers a page.
- **Spine**, the page (or slide) thumbnails on the left. From 1280 px it has
  its own 220 px column; in a narrower pane the dock's Pages button opens it
  over the pages (Esc closes it and returns to the button). Compact layouts
  have none. Thumbnails are canvases painted from the document's own pages, so
  the spine puts no document text in the DOM.
- **Find inspector**, a 344 px card at the top right while Find holds a query:
  the matches by page, Previous and Next. With `allowCopy={false}` a match
  reads "Page 3, match 2" instead of its line of text. Esc or its close button
  closes the card and returns to the Find field; Find keeps its query, and the
  card comes back with a new query or Ctrl/Cmd+F. A match under the card is
  scrolled to below it.
- **Status pill** and **zoom pill**, at the band's left and right: the current
  page or slide and, for Word, RTF and ODT, a **word count** (body paragraphs,
  table cells, text boxes, footnotes and endnotes; not headers, footers or
  comments); zoom out / zoom % / zoom in and a **fit-to-width** button, and
  from a 1280 px pane a **zoom slider** over the same range. Below 820 px the
  status becomes one line above the dock.
- **Tooltips**: a control's `title` shows as an ink card on hover or keyboard
  focus, with its keyboard shortcut on a second line. The card is decoration;
  the control's accessible name does not change, and touch shows none.

On touch devices and panes narrower than 600 px the dock spans the width with
44px targets: zoom moves into the dock, Find collapses to a button that opens
the field in the identity bar, and Fit, Copy and Print move into a "More" menu.

**Selecting by touch.** On a page, press and hold a word to select it, and keep
the finger down to drag the selection further; a finger that moves before the
hold scrolls as usual. A finished selection has a handle at each end to adjust
it and a menu beside it (Copy, Select all, Find for the selected text, and
Share where the browser offers it), and a loupe above the finger shows the text
the finger covers. While the on-screen keyboard is up, Find brings each match
into the part of the page the keyboard leaves in view. A double tap still selects a word, and a tap elsewhere clears
the selection. In the spreadsheet viewer a tap selects a cell, and the two
handles on the selection's corners drag it into a range. Near the top or bottom
edge the document scrolls under the finger. A mouse sees none of this.

The spreadsheet viewer has the same identity bar above its own toolbar (the
name box, Copy selection, Print, Find and More), a zoom pill at the grid's
corner, the worksheet tabs and its status line.

**Give the viewer a constrained height.** Page tracking (the "3 / 12" readout)
and Previous/Next scroll the viewer's own container, never the host page. In a
host that lets the viewer grow to its full content height, the container never
scrolls, so the readout stays on the first page and Previous/Next have nothing
to scroll. Put the viewer in a sized box, for example a flex column with
`height: 100vh` and the viewer as `flex: 1 1 auto; min-height: 0`.

In page mode, search is built in: type in the bar (or press `Cmd/Ctrl+F`), use `Enter` / `Shift+Enter`
or the arrows to walk matches, `Escape` to clear. Matches are highlighted on the canvas
and the active match is scrolled into view. The text index is built lazily on the first
search by replaying each page's paint into a recording context, so it covers all three
formats without a separate text model.

### Languages

`locale` sets the language of the viewer's own text: its toolbar, menus, dialogs, notices, error messages, slideshow
and Presenter View, and what a screen reader hears.

```tsx
<OfficeFile data={url} locale="zh-TW" />
```

| `locale` | Language | Translation |
| --- | --- | --- |
| `en-US` (default) | English (United States) | original |
| `en-GB` | English (United Kingdom) | original |
| `zh-CN` | Chinese, Simplified | reviewed by Claude |
| `zh-TW` | Chinese, Traditional (Taiwan) | reviewed by Claude |
| `zh-HK` | Chinese, Traditional (Hong Kong) | reviewed by Claude |
| `ja` | Japanese | reviewed by Claude |
| `ko` | Korean | reviewed by Claude |
| `de` | German | reviewed by Claude |
| `es` | Spanish | reviewed by Claude |

**Reviewed by Claude** means that Claude wrote the translation and read every message again to correct it. No native
speaker has reviewed any of these languages. To review one, run `bun scripts/i18n-review.ts <folder>`: it writes one CSV file per language with every
message in English, its translation and where it is read. The words follow Microsoft Office
([glossary](docs/i18n/glossary.md)).

- A tag near one of these works too: `de-AT` gives German, `en-AU` British English, `zh-MO` Hong Kong Chinese. Any other
  tag gives American English and one console warning.
- Each language is one file, loaded when it is first used. Until then the toolbar's place stays empty, for at most
  3 seconds; then, or if the file fails to load, the text is English.
- Changing `locale` keeps the document, the scroll position, the selection, sorting and filters. A running slideshow
  keeps the language it started in.
- `messages` replaces single texts with your own, by id: `messages={{ 'paged.present': 'Start' }}`. It works without
  `locale`. Keep the object the same between renders (`useMemo`). `ViewerMessages` types the ids and their arguments.
  While the package is below 1.0 an id may change in a minor version; the changelog says so.
- `useOfficeFile` takes both in its options, for the `message` and `notices` it returns.
- [`@officeview/assistant`](packages/assistant) has the same languages and follows the viewer beside it.
- **Not translated:** the document itself, and the numbers and dates in its cells (they follow `region`, below); the text a
  macro shows; the technical details of an unusual error, which follow a translated sentence; and `Error.message`, the
  diagnostics a host receives and the console.
- On **streamed** pages and sheets, two texts are part of the picture the server paints once for all readers, so they
  do not follow `locale`: the card painted where a chart cannot be drawn is in English, and timeline labels are in the
  workbook's language.

### Regions

`region` sets what Excel takes from the computer's regional settings instead of from the file: how a workbook's
dates, times, numbers and currency amounts are shown. It is separate from `locale`, so English menus can show Taiwan
dates. The default is `en-US`, and only spreadsheets use it.

```tsx
<OfficeFile data={url} locale="en-US" region="zh-TW" />
```

| `region` | Short date | Number | Currency |
| --- | --- | --- | --- |
| `en-US` (default) | `1/31/2027` | `1,234.56` | `$1,234.56`, `($1,234.56)` |
| `en-GB` | `31/01/2027` | `1,234.56` | `£1,234.56`, `-£1,234.56` |
| `zh-TW` | `2027/1/31` | `1,234.56` | `$1,234.56`, `-$1,234.56` |
| `zh-CN` | `2027/1/31` | `1,234.56` | `¥1,234.56`, `¥-1,234.56` |
| `zh-HK` | `31/1/2027` | `1,234.56` | `HK$1,234.56`, `(HK$1,234.56)` |
| `ja-JP` | `2027/01/31` | `1,234.56` | `¥1,234.56`, `-¥1,234.56` |
| `ko-KR` | `2027-01-31` | `1,234.56` | `₩1,234.56`, `-₩1,234.56` |
| `de-DE` | `31.01.2027` | `1.234,56` | `1.234,56 €`, `-1.234,56 €` |
| `es-ES` | `31/01/2027` | `1.234,56` | `1.234,56 €`, `-1.234,56 €` |

Every region was compared with Excel for Windows running under that region
([the readings](docs/validation/xlsx-region.md)).

What follows the region:

- **Built-in date and time formats**, which a file stores as a number without a format: the short date, the date
  with time, the long date and the time (`[$-F800]`, `[$-F400]`), and under Taiwan the Republic of China calendar
  formats (`116/1/31`).
- **Separators** of every number format, and of General: the decimal mark, the thousands mark, and the date separator
  a `/` stands for (`dd/mm/yyyy` shows `31.01.2027` in Germany).
- **The system long date and time** (`[$-F800]`, `[$-F400]`), in the region's language: `Freitag, 1. Januar 2027`.
- **The words for AM and PM** under China, Hong Kong, Japan and Korea (`1:30 下午`).
- **`aaa` and `aaaa`**, the local weekday names of the East Asian regions.
- **Built-in currency and accounting formats**, and the format a macro's Currency write gives a cell.
- **Chart labels** of a workbook's charts: data labels, axis labels and the default date axis format.
- **Text dates** in formulas: `DATEVALUE("1/2/2027")` is 1 February in the United Kingdom, 2 January in the United
  States, and an error in Taiwan, where Excel reads only a year-first date.
- **`TEXT` format strings**, which Excel reads in the region's notation: `TEXT(x,"TT.MM.JJJJ")` and `TEXT(x,"0,00")`
  under Germany, `TEXT(x,"dd/mm/aaaa")` under Spain. A string in another notation, which Excel would misread there
  (`yyyy-mm-dd` under Germany shows `yyyy-30-dd`), is refused and shows `#NAME?`.

What does not change:

- A format saved in the workbook. A cell formatted `"NT$"#,##0.00` or `[$-409]mmmm d, yyyy` looks the same everywhere,
  and a format with an explicit language (`[$-407]`) uses that language's names in any region.
- Month and weekday names of a plain `mmmm` or `dddd`. They follow the language Excel is installed in, not the region,
  and are English here in every region.
- The values. Only how they are shown.

Good to know:

- A tag near one of these works too: `ja` is Japan, `zh-Hant` Taiwan, `de` Germany. A country without a row, such as
  `de-AT` or `es-MX`, is not folded into its neighbour, because its separators or currency differ. It gives `en-US`
  and one console warning.
- A streamed document is drawn by the server, so its region is the server's setting (`OV_REGION`, see
  [server/README.md](server/README.md)), not this prop.
- Charts inside Word and PowerPoint files, and formulas inside conditional formatting rules, are read as `en-US`.
- Changing `region` opens the file again, because formulas that read text dates are calculated when it opens. A
  source that can be read only once, such as a `Response`, keeps the region it was opened with.
- `useOfficeFile` and `loadOfficeFile` take `region` in their options, and `parseXlsx` in its own.
- **Not covered yet:** streamed documents and chart labels, which stay `en-US`; text that a formula turns into a
  number, such as `VALUE("1.234,5")`, which is still read the US way; month names and two-digit years in text dates
  outside the United States and the year-first regions; and `TEXT` with a format that has a separator or a letter
  under `de-DE` and `es-ES`, where Excel expects that region's own codes (`TT.MM.JJJJ`). Such a formula shows `#NAME?`
  instead of a guess.

### Theming

The viewer has a light and a dark theme. By default it follows the operating
system (`prefers-color-scheme`); the `theme` prop forces one:

```tsx
<OfficeFile data={fileBytes} theme="light" />   {/* 'light' | 'dark' | 'system' */}
```

**Theme root.** Each viewer's outer wrapper carries `data-ov-theme-root`, plus
`data-ov-theme="light|dark|system"` and a per-instance `data-ov-instance` id.
Every token and every rule in `style.css` hangs off that element, and every
toolbar, menu, dialog and the mobile filter sheet render inside it. The inner
`data-officeview-root` region still receives your `className` and `style`
unchanged and carries no library classes.

**Re-branding.** Tokens are CSS custom properties. The library defines them
under `:where([data-ov-theme-root])`, which has zero specificity, so any host
rule that targets the theme root wins without `!important`:

```css
.brand [data-ov-theme-root] {
  --ov-color-border: #c8c6c4;
}
/* Dark-only overrides */
.brand [data-ov-theme-root][data-ov-theme=dark] {
  --ov-color-border: #484644;
}
```

A `theme="system"` viewer switches its dark set inside
`@media (prefers-color-scheme: dark)`; target
`[data-ov-theme-root][data-ov-theme=system]` in the same media query to
override it there. Two viewers on one page resolve their own tokens, so each can
have its own theme and overrides.

Presenter View is its own theme root, always dark: it re-declares the dark
tokens, so a rule aimed only at the viewer's theme root (by class or
`data-ov-instance`) doesn't reach the in-page (single-screen) Presenter View.
To restyle it, set `--ov-color-*` on `[data-officeview-presenter-view]`. Your
linked (`<link rel="stylesheet">`) and `<style>` sheets are copied into the
presenter window, so a rule there reaches it too. Constructed sheets in
`document.adoptedStyleSheets` are not copied: put the rule in a linked or
`<style>` sheet if the presenter window must see it.

**Accent.** The chrome uses one accent colour for primary actions, selected
states, selection and Find on the page, and focus rings. Seven are built in;
the `accent` prop picks one (default `red`) and sets `data-ov-accent` on the
theme root:

```tsx
<OfficeFile data={fileBytes} accent="teal" />
<OfficeFile data={fileBytes} accent="custom" customAccent="#7A3E9D" />
```

| `accent` | Name | `--ov-accent` | `--ov-accent-hover` | `--ov-accent-signal` | `--ov-accent-pale` |
|---|---|---|---|---|---|
| `red` | Precision Red | `#b32a2a` | `#8f1f1f` | `#d75353` | `#f7e6e6` |
| `blue` | Precision Blue | `#0b5fa5` | `#084a82` | `#2e86c8` | `#e3eef7` |
| `silver` | Wafer Silver | `#4a545e` | `#333b43` | `#9aa6b0` | `#e8ebed` |
| `forest` | Forest Jade | `#1f6b4a` | `#175238` | `#3e9b6e` | `#e2f0e8` |
| `amber` | Copper Amber | `#a85b12` | `#86480e` | `#d98e3b` | `#f7ebdd` |
| `violet` | Iris Violet | `#5b4cad` | `#483b8a` | `#8577d6` | `#e9e6f7` |
| `teal` | Circuit Teal | `#0e6e7e` | `#0a5663` | `#2e9db0` | `#e0f0f3` |

The four `--ov-accent*` properties are the source: `accent` is the base tier,
`hover` its pressed and hover shade, `signal` the lighter tier used for rings
on the dark desk, and `pale` the selected wash in light. The accent colour
tokens in the table below read them, so a host can brand the viewer by
overriding the four properties and nothing else. `accent="custom"` sets
`--ov-accent` to `customAccent` (`#RRGGBB`) and derives the others: hover 12%
darker, signal 22% lighter, pale 90% white. Wafer Silver also sets a cooler
light desk (`--ov-color-backdrop: #eceef0`, `--ov-color-text: #2e343a`).
Changing the accent or the theme never reloads the document or moves the
layout, and never changes the page's own pixels.

**Contrast guard.** A custom accent is darkened until white text on it reaches
4.5:1, and its signal tier is lightened until it reaches 3:1 on the dark desk.
`guardAccent('#RRGGBB')` returns what will be applied.

**Appearance button.** The identity bar's palette button lets the reader pick
the mode (Light, Dark, System) and the accent (the seven, or Custom with a
colour field, which says when the guard darkened it). The choice is kept in
`localStorage` under `officeview:appearance` and every viewer on the page
follows it. A host prop always wins: with `theme` set the mode is fixed and
not offered, with `accent` set the accent is; with both set, or with
`showAppearance={false}`, there is no button. Neither prop set, the viewer
shows the stored choice, else `system` and `red`.

Colour tokens (`--ov-color-<name>`), shown for the default accent:

| Token | Light | Dark | Used for |
|---|---|---|---|
| `--ov-color-surface` | `#ffffff` | `#22282f` | Raised panels: menus, dialogs, popovers, the filter sheet. Never paper. |
| `--ov-color-chrome` | `#ffffff` | `#22282f` | Identity bar, sheet toolbar and status line background. |
| `--ov-color-field` | `#ffffff` | `#1c2127` | Text inputs and selects. |
| `--ov-color-border` | `#d9d9d9` | `#39434e` | Panel, toolbar, divider and outline-button borders (decorative). |
| `--ov-color-input` | `#949494` | `#6b7680` | Borders of text inputs and selects (3:1). |
| `--ov-color-text` | `#333333` | `#f2f2f2` | Primary chrome text. |
| `--ov-color-muted` | `#666666` | `#b9c0c8` | Secondary text (status line, hints). |
| `--ov-color-icon` | `#4a5560` | `#d7dde3` | Toolbar and header icons. |
| `--ov-color-hover` | `#ececec` | `#39434e` | Hover and pressed background. |
| `--ov-color-accent` | `#b32a2a` | `#b32a2a` | Primary buttons, pressed toggles and checked controls. Follows `--ov-accent`. |
| `--ov-color-accent-hover` | 20% darker than `accent` | 20% darker than `accent` | A primary button under the pointer. Unset by default, so it follows a host's own `--ov-color-accent`; set it to choose the hover colour. |
| `--ov-color-on-accent` | `#ffffff` | `#ffffff` | Text and icons on `accent` (4.5:1 or more for every built-in accent). |
| `--ov-color-header` | `#f2f2f2` | `#22282f` | Spreadsheet row/column header background. |
| `--ov-color-header-text` | `#4a5560` | `#d7dde3` | Spreadsheet header labels. |
| `--ov-color-header-active` | `#f7e6e6` | `#4a393f` | Selected chrome wash: `--ov-accent-pale` in light, an 18% signal tint of the desk in dark. |
| `--ov-color-gridline` | `#d9d9d9` | `#39434e` | Dividers between spreadsheet header cells only (canvas gridlines stay `#d0d0d0`). |
| `--ov-color-ring` | `#b32a2a` | `#d75353` | Keyboard focus outline, active tab rule and native check marks: `--ov-accent` in light, `--ov-accent-signal` in dark. |
| `--ov-color-destructive` | `#8f1f1f` | `#e57373` | Destructive buttons. Darker than the red accent so the two do not read alike. |
| `--ov-color-on-destructive` | `#ffffff` | `#1c2127` | Text on `destructive`. |
| `--ov-color-scrim` | `rgba(51,51,51,.4)` | `rgba(0,0,0,.6)` | Modal dialogs, the mobile field list, and the phone pivot-menu and filter sheets. |
| `--ov-color-error` | `#8f1f1f` | `#e57373` | Error text. |
| `--ov-color-dock` | `#3c4854` | `#3c4854` | The command dock under the pages: a slate slab, the same in both themes. |
| `--ov-color-on-dock` | `#ffffff` | `#ffffff` | Text, icons and the focus ring on the dock (9.3:1). |
| `--ov-color-dock-hover` | `#4a5764` | `#4a5764` | Hovered and pressed dock controls, and the dock's dividers. |
| `--ov-color-backdrop` | `#f2f2f2` | `#2b333b` | Area around the pages or sheet. The `background` prop overrides it. |
| `--ov-color-selection` | `#b32a2a` | `#b32a2a` | Cell selection border (drawn on paper). Follows `--ov-accent`. |
| `--ov-color-selection-fill` | `rgba(179,42,42,.12)` | `rgba(179,42,42,.12)` | Cell selection fill (on paper): the accent at 12%. |
| `--ov-color-find` | `rgba(179,42,42,.14)` | `rgba(179,42,42,.14)` | Find match highlight (on paper): the accent at 14%. Drawn over the text, so it must stay translucent. |
| `--ov-color-find-active` | `#b32a2a` | `#b32a2a` | Active Find match outline (on paper). Follows `--ov-accent`. |
| `--ov-color-text-selection` | `rgba(179,42,42,.28)` | `rgba(179,42,42,.28)` | Page viewer text selection (on paper): the accent at 28%. |
| `--ov-color-pending` | `#eceff3` | `#e1dfdd` | Tile "Loading…" placeholder. |
| `--ov-color-pending-text` | `#605e5c` | `#605e5c` | Placeholder text, on `pending`. |
| `--ov-color-freeze` | `#5f6368` | `#5f6368` | Frozen-pane divider (on paper). |

The last eight are drawn on the document's white paper in both themes, so the
accent ones keep the base accent tier in dark instead of the lighter signal
tier. If you override them, keep
strokes at 3:1 or more against white.

Slicer and timeline controls set their own `--ov-color-ring` inline, so a host's ring override does not reach them.

Radii and shadows: `--ov-radius-control` (`5px`), `--ov-radius-panel` (`8px`),
`--ov-radius-item` (`4px`) for menu rows, `--ov-radius-sheet` (`8px`) for the
top corners of the phone bottom sheet,
`--ov-shadow-rest` (`0 1px 2px rgba(0,0,0,.05)`, dark alpha `.4`) and
`--ov-shadow-popover` (`0 18px 40px -12px rgba(0,0,0,.22)`, dark alpha `.55`).

Density and type, the same in both themes: `--ov-control-height` (`32px`)
is the height of buttons, fields and menu rows and the side of icon buttons;
`--ov-font-family` (`Roboto, "Noto Sans TC", system-ui, sans-serif`) and
`--ov-text-base` (`13px`) set the chrome's base font; `--ov-text-xs` (`11px`),
`--ov-text-sm` (`12px`), `--ov-font-weight-medium` (`500`) and
`--ov-font-weight-semibold` (`600`). `--ov-menu-list-height` (`240px`) is the
height of the filter menu's scrolling value list. The 44px minimum touch target on coarse
pointers is an accessibility floor and is not themeable: a smaller
`--ov-control-height` never shrinks a touch target below it.
The library loads no web font: provide Roboto and Noto Sans TC on the page
if you want them, otherwise `system-ui` applies.

In both themes the defaults meet WCAG contrast for text 4.5:1, and for
form-field borders and the focus ring 3:1; panel borders and dividers are
decorative and lighter. Check your own values against the same rules.

**Paper stays paper.** Dark mode darkens the chrome, the headers, the menus and
the backdrop around the content. The document itself is never themed: page
canvases and the worksheet stay white, authored fills and text keep their
colours, and the sheet's canvas gridlines stay `#d0d0d0`, in both themes. No
token (including `surface`) colours the paper. A host `background` prop still
overrides the backdrop token.

**When overrides take effect.** DOM chrome follows token changes immediately,
because it reads the custom properties through CSS. Canvas overlays (cell
selection, Find highlights, text selection, the freeze divider and tile
placeholders) read the tokens in script. They re-read them on mount, when the
`theme` prop changes, when the system colour scheme changes, and when the theme
root's `style`, `class`, `data-ov-theme` or `data-ov-accent` attribute changes; themed tiles are
then repainted, never served stale from a cache. A change made only through an
ancestor stylesheet (for example toggling a class on `<body>` that a rule
`.brand [data-ov-theme-root]` keys on) is not observed: overlays pick it up at
the next `theme` change or when the viewer remounts.

**Host CSS isolation and its limit.** `style.css` has no global rules: no
preflight, no `:root`, `:host`, `@property` or universal selectors, and no
`!important` utilities. Two layout rules in the spreadsheet viewer (the Find
bar placement and the zoom controls' bottom offset) and the `allowPrint={false}`
print guard do use `!important`, all scoped to the theme root. Its utilities
are unlayered and scoped to the theme root at specificity (0,2,0), so common host resets (`button { all: unset }`,
`* { box-sizing: content-box }`, `html { font-size: 10px }`, `.app button`)
do not reach the viewer chrome. Host rules with specificity (0,2,0) or higher
that target viewer elements, or rules with `!important`, can still override the
chrome. Re-brand through the tokens instead. Viewer dialogs are z-20, and phone
sheets z-3/z-4 inside the grid popup's z-7, so a host's sticky header must sit
below z-20.

### Interactive spreadsheet viewer

`interactiveSheets` enables the experimental XLSX viewport on `OfficeFile` or
`OfficeDoc` (default **off**; other formats ignore it). It provides worksheet
navigation, tiled rendering, selection/find and absolute 25%–400% zoom, initially 100%.
With the flag off, spreadsheets keep the legacy fit-width pages and the interactive
code is not loaded — with one exception: a large workbook already opened in the
viewer worker stays in the interactive viewer if the flag later turns off, because
the legacy renderer has no resident rows for a worker-backed workbook.

**Sizing.** The interactive viewer is a flex item: in a sized flex-column host
(for example `display: flex; flex-direction: column; height: 100vh`) it fills the
host's height; in an unsized host its grid pane defaults to 400px tall. A visible
status line under the grid and its worksheet tabs reports record counts, the saved-values policy and other
notices. The viewer chrome uses its own system font stack, not the host page's.

For large files, supply `OfficeFile` with a **module worker factory**. For example,
with a bundler that supports module workers, create an entry in your application:

```ts
// viewer-worker.ts
import 'officeview/worker'
```

```tsx
import { OfficeDoc, OfficeFile } from 'officeview'

const createViewerWorker = () => new Worker(
  new URL('./viewer-worker.ts', import.meta.url),
  { type: 'module' },
)

<OfficeFile data={file} interactiveSheets viewerWorker={createViewerWorker} />
```

Large workbooks opened by the worker report the same `macros` as the resident parser, including in compatibility mode. The interactive
viewer shows one macro notice and calls `onMacros` once per workbook. Hiding the notice keeps the callback active.

With Vite, set `worker: { format: 'es' }` in `vite.config`: the worker code-splits
its lazy large-file modules, which Vite's default `iife` worker format rejects at
build time. Other bundlers need module-worker (ES module) output for this entry.

For an already-parsed model, use `<OfficeDoc document={doc} interactiveSheets />`.
Small admitted files use the object path; each large document gets a worker,
released on replacement/unmount. Without a usable factory, large files use
compatibility parsing with **“Large file — opened in compatibility mode”** and
no large-mode memory/performance guarantee. `OfficeDoc` views an existing model;
its earlier parsing/allocation cost still applies. Pre-parsed models have no
worker route: `OfficeDoc` has no `viewerWorker` prop and always uses the object
path, so parse large workbooks from bytes through `OfficeFile`/`useOfficeFile`.

Changing `interactiveSheets` or `viewerWorker` on a mounted `OfficeFile` re-opens
re-readable sources (bytes, `Blob`, `{ url }`) under the new route. One-shot
sources — a `Response`, `ReadableStream`, `Request` or any `Promise` (including a
`Promise<Blob>` and a bodyless GET `Request`, which are pinned conservatively) —
are consumed by their first load, so they keep the document and route they
opened with until you pass a fresh source.

#### Capacity, admission and storage

Full addressability is **1,048,576 rows × 16,384 columns** (`XFD1048576`), or
**2^34 possible cells**. Sparse/blank regions stay compact; admitting all those
cells simultaneously exceeds current populated-data limits.

Profiles define these aggregate app-accounted budgets across the document's
sheets, caches and outstanding operations; browser overhead is additional:

| Pool | Desktop D | Mobile M |
|---|---:|---:|
| Main thread | 64 MiB | 32 MiB |
| Worker | 512 MiB | 256 MiB |
| Canvas/bitmap | 128 MiB | 64 MiB |
| Prepared columns, within worker budget | 64 MiB / 8 columns | 32 MiB / 4 columns |

Admission selects D/M automatically for desktop versus phones/tablets, including
iPadOS. The interactive viewer uses that same profile for all of its pools: a
worker-backed viewer uses the profile its source was admitted with, and a
resident (non-worker) viewer detects the device the same way. So on a phone or
tablet the main-thread pools (copy admission, controls memory, the
text-overflow cache) and canvas/bitmap presentation (device-scale admission,
tile cache, images) get the M caps. The M table is not an end-to-end mobile
compliance claim. There is no public profile-selection prop.

Principal default admission gates are:

| Gate | D | M |
|---|---:|---:|
| Object candidate: compressed bytes | 32 MiB | 16 MiB |
| Object candidate: non-drawing XML total | 6 MiB | 3 MiB |
| Object candidate: parsed row / cell records | 100,000 each | 50,000 each |
| Paged path: compressed / expanded XML | 256 MiB / 2 GiB | 128 MiB / 1 GiB |
| Paged path: cell records | 2^25 | 2^24 |

Object admission also budgets predicted parser/evaluator memory (256/128 MiB).
Part/string sizes, ZIP validation and storage quota add gates. Outcomes include
paging, diagnosed compatibility or typed refusal; missing paged content stays
loading/incomplete rather than silently truncated.

Large pages use OPFS/IndexedDB, or bounded memory when estimated stored bytes fit
32 MiB (D) / 16 MiB (M). Storage denial/quota reports free-space/smaller-file/reopen
guidance; remote spooling can require downloading and opening locally.
**Known restriction:** default Playwright WebKit fails OPFS writes for files
requiring persistent pages, without retrying IndexedDB. Tested small memory-backed
files work; real Safari is unverified.

#### View and value semantics

Operations are **view-only**: source cells, formulas and references stay unchanged.
Small files use the existing formula engine when admitted; large paged files and
files exceeding evaluation resources use saved values, with
**“Showing saved values — N formulas not recalculated (file too large)”**;
during import the count may be pending. Missing formula caches are unavailable.

- **Sort:** 1–8 keys permute whole rows, protect table headers/totals and keep
  hidden rows pinned. Text uses natural, locale-aware `Intl.Collator` ordering
  with optional case sensitivity; dates sort as serial numbers. Errors and
  blanks remain after normal values in both directions, with blanks last.
  Equal keys use original source-row order as the final tie-break.
- **Structural safety:** operations wait/refuse on incomplete metadata, body
  merges or fixed-array/dynamic spill extents, including spill children.
  Sorting refuses neighboring nonblank data outside the selected columns and
  affected cell-anchored drawings. Filtering refuses drawing-position changes,
  including changes above an anchor. Absolute drawings stay fixed. Tables are
  supported through their declared range/header/totals metadata.
- **Filters:** AND-combined column rules over one range: values/blanks, numeric,
  date and text/wildcards. Dates honor 1900/1904 and the resolved time zone, include
  the ending day's times, and start weeks Sunday. Text conditions include strings
  and mixed-column formatted number/date/boolean text; errors/blanks fail even
  negated conditions. File-authored filters start as a hidden-row snapshot;
  color/top-N rules are not editable viewer predicates. A real filter can reveal
  matching snapshot-hidden rows in its body; Clear restores the saved snapshot.
- **Filter text matching and value lists:** case-insensitive, accent-sensitive
  NFD → ignorable removal/full case folding → NFD, retaining ZWJ, variation
  selectors and tag characters. Folding/grapheme data is pinned
  to Unicode 16.0, including Turkish/Azeri folding. Substring endpoints respect
  grapheme boundaries; wildcard `?` consumes one canonical grapheme, `*` any
  number, and `~` escapes metacharacters (invalid escapes are rejected).
  An empty canonical query means no search. Raw UTF-16 values/checkbox keys remain
  exact: `item2` and `item02` are different filter values despite natural-sort
  equivalence. Search covers values beyond the 10,000-value display prefix.
  Searched Select All updates every matching value while
  preserving choices outside the search; blanks have a separate explicit choice.
  Cancel/Escape discard drafts; incomplete/over-budget domains are diagnosed.
- **View-only resizing:** drag a column header's right edge or a row header's
  bottom edge (a guide line follows the pointer; the size applies on release),
  or double-click the edge to fit the content of the visible and already-loaded
  rows (at most 2,048 rows / 1,024 cells; no full-sheet scan). On touch, the
  active column gets a 44px handle on its edge and the active row a 44px handle
  in the header corner (drag vertically). Keyboard: Alt+Shift+Left/Right
  (column) and Alt+Shift+Up/Down (row) step 8px on the active cell or a focused
  header, Alt+Shift+Enter fits; each change is announced. Sizes are kept per
  sheet for the viewer session (through scroll, zoom, sort/filter and sheet
  switches; a resized row keeps its height when a sort moves it), **never written
  to the file**, and **Reset sizes** restores the workbook's widths and heights.
  Hidden rows/columns stay hidden. Print still uses the workbook's sizes.

#### Copy, print and accessibility

Copy emits displayed-value text in current display order, omitting hidden rows
and columns. The clipboard ceiling is **8 MiB of serialized UTF-16**, including
separators/escaping; session scratch limits can refuse earlier. Oversized copy
says **“Copy is too large. Select a smaller range.”** Missing values wait and can
be cancelled. `allowCopy`/`allowPrint` and server protection continue to apply.

Built-in Print uses the static sheet output, not the sorted/filtered viewport,
laid out on paper pages and printed as a PDF (see
[Copy and print prevention](#copy-and-print-prevention)). Worker-backed workbooks
currently refuse this action. Whole-sheet
static output beyond the legacy **16,384-row × 4,096-column** grid, or a drawing
sheet beyond its raster limits, reports `large-export-limit` and
**“This sheet is too large to export as one image. Choose a range or print selected pages.”**
Drawing-sheet rasters additionally have a 16,384px side / 64 MiB RGBA ceiling.
Print images share the viewport's bitmap budget; unavailable output is diagnosed.
Supply a host range/selected-page workflow when needed.

One grid Tab entry owns a bounded row/header/cell tree with active/selection/sort
state. Arrows/Home/End/Ctrl-or-Cmd edges navigate; Enter moves down, Shift extends
selection, F2 enters header controls, Alt+Down opens a filter, and Ctrl/Cmd+F opens
find. Escape closes popups before clearing selection and restores focus. Touch
header controls are 44px buttons; for the active cell's column narrower than that, a
44px "Actions for column …" button in the header corner opens its select, sort and
filter buttons (clipped headers keep their owned bounds); inputs keep native
editing keys. **Behavior change:**
Ctrl/Cmd+wheel blocks browser page zoom over every viewer, including its controls.

OffscreenCanvas is optional for sheet mode; font failure uses diagnosed fallbacks,
storage denial reports refusal/incomplete, and context restoration drops tiles
and repaints both layers. Performance receipts cover desktop Chrome kernels only;
functional automation also covers Playwright WebKit. **Actual Safari, iPad/physical
touch and VoiceOver are not run**; release readiness remains open.

#### Parser and load-state API

`parseXlsx(pkg, options)` adds `valuePolicy: 'engine' | 'cached'` (default
`'engine'`) and optional `evaluation` caps: `maxArrayCells`, `maxArraySide` and
`maxMaterializedCells`. This is the object parser; use `OfficeFile` with a worker
for the admitted paged route. `shareCellStyles: true` (default off) gives cells
that use the same cell format one shared `style` object instead of a copy each,
which saves memory on large sheets. With it on, do not mutate a cell's `style` or
`borders`: the change would reach every cell that shares them.

`useOfficeFile(source, options)` accepts `interactiveSheets` and `viewerWorker`,
and the stream options of [Server streaming](#server-streaming).
Its `OfficeFileState` has `status: 'loading' | 'ready' | 'error'`: ready supplies
`document` and optional `notices` (render `notices` yourself — `OfficeFile`
shows them only outside sheet mode, so a hook integrator who drops them hides
messages such as the saved-values line); error supplies `message` and optional typed
`code`/`reason` for admission refusals. `OfficeFile`'s `error` renderer receives
the message string; use the hook when handling structured refusal metadata.
For a stream source, `document` is a remote document (pass it to `<OfficeDoc>`
as usual) and `code` can be a stream error code.

### Streaming files

`<OfficeFile>` accepts anything byte-shaped, so you can hand it a download instead of
waiting for the whole file to land in memory:

```tsx
<OfficeFile data={fetch('/deck.pptx')} loading={<Spinner />} />
<OfficeFile data={await response.blob()} />
<OfficeFile data={response.body!} />          // a ReadableStream
<OfficeFile data={{ url: '/report.docx', headers: { Authorization: 'Bearer …' } }} />
```

`data` accepts `ArrayBuffer | Uint8Array | Blob | Response | ReadableStream<Uint8Array>`,
a `{ url, headers?, credentials? }` descriptor, a `Request`, or a promise of any of
these. To show real progress, pass a *function* instead of an element:

```tsx
<OfficeFile
  data={fetch('/report.docx')}
  loading={({ loaded, total }) =>
    total ? <Progress value={loaded / total} /> : <Spinner label={`${loaded} bytes`} />
  }
/>
```

`total` is present when the source declares a size (a `Response` with `Content-Length`, or
a `Blob`); a bare `ReadableStream` has no known total, so `loaded` counts up and `total`
is `undefined`. `loading` may still be a plain element — it just won't receive progress.

The same options work headlessly:

```ts
import { loadOfficeFile } from 'officeview'
const doc = await loadOfficeFile(fetch('/report.docx'), {
  onProgress: (p) => console.log(p.loaded, p.total),
})
```

With a byte source, rendering starts only after the last byte arrives (see
[What streaming does and does not buy](#server-driven-copyprint-protection) below).
To show pages while a file is still being processed, use server streaming.

### Server streaming

With a stream source, the file never reaches the browser. Your server opens it,
renders it and sends the rendered pages, slides or sheet tiles over a WebSocket.
The viewer paints each one as it arrives.

```tsx
<OfficeFile
  data={{ kind: 'stream', url: 'wss://viewer.example.com/stream?doc=report', token }}
  onStreamNotice={(n) => console.log(n.code, n.unit)}
/>
```

`data` takes a `StreamSource`: `{ kind: 'stream', url, token? }`. `url` is your
server's WebSocket endpoint. `token` is optional proof for your server's open
decision; it is sent once at the start of the session and never put in a URL.
You need a server that speaks officeview's stream protocol. The reference server
is in [`server/`](server/README.md). It is a private workspace: it is not on npm
and not part of the `officeview` package, and a deployment supplies its own
`authorize` and `resolveDocument` hooks.

Stream options, on `<OfficeFile>` and `useOfficeFile` (ignored for byte sources):

| Option | Type | What it does |
| --- | --- | --- |
| `streamClient` | `(source: StreamSource) => WebSocket`-like | Opens the socket. Default: `new WebSocket(source.url)`. |
| `streamFonts` | `{ baseUrl: string }` | Where you serve the server's font pack (`pack.json` and its font files). Only sessions that send drawing commands instead of images need it. The pack is not in the npm package. |
| `onStreamNotice` | `(notice: { code: string; unit?: number }) => void` | Load notices, per-page failures, resumes and the code a session ended with. |
| `streamImages` | `'png'` | The format of streamed page images and sheet tiles. Unset (the default), it asks for lossless WebP, which has the same pixels in fewer bytes, and gets PNG from a server that does not support it. A browser that cannot decode lossless WebP is detected and keeps PNG. `'png'` keeps PNG. |
| `streamSheets` | `'tiles' \| 'units'` | How a streamed workbook is shown. Unset (the default), it asks for server-painted tiles with selection, find, copy and screen-reader text, and falls back to page images on an older server. `'tiles'` asks for tiles only; `'units'` asks for page images. |

What a reader gets, when the server allows it:

- search, text selection and copy, and a screen-reader text layer (the server
  answers all of these; the browser builds no text index);
- print;
- presenting a deck, with speaker notes, animations and audio;
- workbooks as tiles, with selection, keyboard navigation, column and row
  resizing, find and copy, and, on a server that supports it, sort and filter.

A streamed document zooms with two fingers, or with Ctrl/Cmd and the wheel, up
to five times its opening size; once the fingers rest, the pages in view are
drawn again at a sharper scale the server offers. Where the server allows
copying, a finger selects as on a local page: press and hold, drag, adjust with
the two handles, and Copy or Select all from the menu. The server holds the
text, so a hold starts from the few letters under the finger, not a whole word,
and the menu has no Find or Share. The `watermark` prop is ignored: the
server paints the mark. A copy that takes the server too long says "This
selection took too long to copy. Try a smaller selection." A dropped connection
resumes the same session within the server's grace period (30 seconds in the
reference server, `detachGraceMs`). A session that ends shows
"This viewing session has ended." (the code is on the alert's
`data-stream-error`) and calls `onStreamNotice` with that code; to recover,
pass a new source.

The stream client is a lazy chunk, so pages that only load files never download
it, and byte sources load exactly as before. A `StreamSource` never reaches
`fetch`: `loadOfficeFile` and the byte readers throw `StreamSourceMisuseError` if
given one. `isStreamSource(value)` tests for one. Hosts without React can import
both from `officeview/core`.

### Protected downloads (headers and auth)

When officeview downloads the file itself, attach the headers that protect it:

```tsx
<OfficeFile
  data={{ url: '/report.docx', headers: { Authorization: `Bearer ${token}` } }}
/>
```

```ts
// headless, with cookies forwarded
const doc = await loadOfficeFile({
  url: 'https://files.example.com/report.docx',
  headers: { Authorization: `Bearer ${token}` },
  credentials: 'include',
})
```

A `Request` works too, and carries method/mode/cache control with it:

```ts
await loadOfficeFile(new Request(url, { headers: { Authorization: `Bearer ${token}` } }))
```

Alternatively, do your own authenticated fetch and hand over the promise:

```ts
await loadOfficeFile(fetch(url, { headers: { Authorization: `Bearer ${token}` } }))
```

Non-2xx responses fail fast as `HTTP <status> while downloading the document`
instead of a confusing zip error downstream — and headers are never copied
into error messages. (A bare `fetch()` promise reports no progress while the
request is in flight; progress starts once it resolves to a `Response`.)

### Server-driven copy/print protection

Copy/print prevention (`allowCopy`/`allowPrint`, default on) can also come from
the server instead of the embedder's props. When the document is downloaded
over HTTP, the response may carry:

```http
X-OfficeView-Protection: no-copy, no-print
```

Each token denies one capability; unknown tokens are ignored and a missing
header allows everything, so old servers need no changes. The viewer merges
the header policy with its props most-restrictive-wins: a server denial stays
denied even with `allowCopy` set, so there is no prop for devtools to flip
back on — the policy is sealed in component state from the already-consumed
response headers, and it resets whenever `data` changes.

Be clear-eyed about what this buys: it stops casual copying (shortcuts, context
menu, selection, print stylesheets and the print dialog path) under control of
the document owner rather than page markup. It is not DRM — pixels on a screen
can be screenshotted and client JavaScript can be patched by a determined
attacker. It raises the bar from "toggle a boolean" to "intercept the traffic".

**What streaming does and does not buy.** This paragraph is about byte sources;
[server streaming](#server-streaming) works differently. Ingestion is genuinely streamed: chunks are
read incrementally, progress is reported as they arrive, and a large download shows a real
bar rather than an indefinite spinner. But **rendering still starts only after the final
byte arrives** — an OOXML file is a zip, and its central directory (the index of what is
inside) lives at the *end* of the file, so nothing can be located until the download
completes. This is a property of the format, not of this implementation; progressive
page-by-page rendering would require either a format that streams (ODF, or
SpreadsheetML/WordprocessingML delivered over a non-zip transport) or a full incremental
zip parser that reads local file headers as they go.

### Copy and print prevention

Two props close the deliberate affordances for extracting content. Both default to `true`,
so existing usage is unchanged:

```tsx
<OfficeDoc document={doc} allowCopy={false} allowPrint={false} />
```

`allowCopy={false}` removes drag text selection and the `Cmd/Ctrl+C` handler, and
**hides** the Copy button (it is not shown disabled); it also swallows native copy and
context-menu events inside the viewer and opts the container out of browser text
selection. Search, zoom and pan are untouched.

`allowPrint={false}` **hides** the Print button, swallows `Cmd/Ctrl+P` while the viewer
has focus, and hides the viewer from the browser's print output. The print rule is scoped
to that viewer instance (its theme root's `data-ov-instance`), so the rest of the host
page, and any sibling viewer that allows printing, still print normally. `<OfficeFile>`
accepts both props too (they come through the underlying `OfficeDocProps`).

In the page viewer (Word, PowerPoint, RTF, ODT, static XLSX) the print rule lives in
`style.css`. If the host never imports the stylesheet, the viewer injects an equivalent
instance-scoped rule once its lazy toolbar chunk has loaded; until then, printing from
the browser's own menu can still include it. Import `style.css` if you rely on print
suppression.

When printing is allowed, the Print button (and `Cmd/Ctrl+P`) prints **only the document**. The viewer draws each
page, writes the pages into one PDF, each at its own size, and prints that PDF from a hidden same-origin frame. The
print dialog then works with real pages: a Word page, a slide and a spreadsheet page each keep their size and
orientation, no page spills onto a second sheet of paper, and host content never reaches the printout. An Excel sheet
prints as paper pages, in the page viewer and in the interactive viewer alike: the sheet's own paper size, orientation,
margins, scale and fit-to-page setting (Letter, portrait and Excel's default margins where it sets none), broken
between rows and columns, down then across. A job too large to hold in memory is refused with a notice rather than
printed partially.

A browser that cannot print a PDF from a frame (phones and tablets, or a desktop browser with its PDF viewer turned
off) keeps the earlier behaviour: the page viewer prints a hidden frame of page images, and the interactive
spreadsheet viewer prints its print-only canvases through the host page (see
[Copy, print and accessibility](#copy-print-and-accessibility)).

**Be clear about what this is.** These are deterrents, not DRM, and it is worth saying so
before you rely on them:

- Rendering to a canvas already means the browser holds no selectable text for the
  document, so there is nothing for a reader to `Cmd+A`-copy in the first place. What
  `allowCopy` removes is *our own* extraction path.
- Preventing print removes the document from the browser's print pipeline — a real
  `Ctrl+P`, and "Save as PDF" from the print dialog, produce a page without the document
  in it. It does not stop a reader taking a screenshot, opening devtools, or removing the
  stylesheet.
- Neither prop is a security boundary. If you need actual confidentiality, serve the
  document to an authorised user and treat the rendering as a preview.

### Watermarks

Stamp text on every page, either from a prop or from the HTTP response header:

```tsx
<OfficeFile
  data={fetch('/report.docx')}
  watermark={{ text: 'CONFIDENTIAL', placement: 'tile', rotate: -45, opacity: 0.18 }}
/>
```

```http
X-OfficeView-Watermark: text=CONFIDENTIAL; placement=tile; rotate=-45; opacity=0.15
```

| Field | Values | Default |
| --- | --- | --- |
| `text` | any string (percent-encode non-ASCII) | required; empty disables |
| `placement` | `center`, `tile`, `header`, `footer` | `tile` |
| `rotate` | degrees clockwise | `-45` |
| `opacity` | `0`..`1`, clamped | `0.15` |
| `color` | any CSS colour | `#000000` |
| `fontSize` | points; omit to scale with page width | 7% of page width |

Pairs are separated by `;` only, so a comma in the text stays data (`text=DRAFT,
DO NOT COPY` round-trips intact; encode a literal `;` as `%3B`). Values are
percent-decoded, and a malformed header is ignored rather than allowed to break
the load. An unusable colour falls back to the default instead of silently
painting nothing.

Two deliberate choices:

- **The header wins over the prop.** The server is the authority on what a document
  is stamped with, so a client cannot quietly downgrade a `CONFIDENTIAL` mark.
- **The mark is excluded from search.** It is painted into the page bitmap, which
  is also what the text index replays, so the replay mutes the watermark —
  otherwise searching the mark matched every page and its baselines merged into
  the indexed line text.
- **It is painted into the page bitmap**, before the content, so it travels with
  the document instead of being removable by hiding an element, and the document's
  own text sits on top of the mark rather than being washed out by it.

Like copy/print prevention this is a deterrent, not DRM: it marks a page, it does
not protect a secret inside it.

### Equations

Equations are drawn as math by default: Word equations, and those on PowerPoint slides and Excel sheets
(paged or interactive), are typeset in the bundled STIX Two Math. The math code and its font are a separate chunk (about
760 kB gzipped) that loads the first time a document holding an equation is shown, and never for one without. Search, copy and screen readers still read the
equation's text.

```tsx
<OfficeDoc document={doc} officeMath={false} />
```

`officeMath={false}` keeps the earlier rendering: a Word equation as linear text (`E=mc^2`), and a
PowerPoint or Excel equation as the picture Office saved. That is also what shows if the chunk cannot
be loaded. A local presentation's slideshow draws equations too, and an animation on an equation plays on the
drawn equation. A streamed document is drawn by the server, which has its own setting (`OV_OFFICE_MATH`, off by
default) for pages, sheet tiles and the streamed slideshow. The low-level `PaintOptions.officeMath`, the
worker's render option and the streaming server's setting are separate and stay off unless set.

The font is built into the math chunk and read with `fetch` from a `data:` URL, so a Content Security Policy
must allow `data:` in `connect-src` (or in `default-src`, when there is no `connect-src`); if it does not,
equations fall back as above.

### Text shaping (HarfBuzz)

By default the browser shapes text: officeview measures with `measureText` and draws with `fillText`. That
always kerns and always sets standard ligatures, which Word does only when the document asks, and it depends
on the fonts installed. `shaping` hands Word documents, PowerPoint slides and the text of shapes to
[HarfBuzz](https://harfbuzz.github.io/) instead:

```tsx
const shaping = useMemo(() => ({
  fonts: [
    { family: 'Carlito', data: carlitoRegular },            // ArrayBuffer or Uint8Array of a .ttf / .otf
    { family: 'Carlito', bold: true, data: carlitoBold },
  ],
  aliases: { Calibri: 'Carlito' },   // draw Calibri text with Carlito (same metrics)
  fallback: ['Noto Sans'],           // families tried for characters the run's font lacks
}), [carlitoRegular, carlitoBold])

<OfficeFile data={source} shaping={shaping} />
```

- **What it changes.** Text in a family that has a font (from `fonts`, or embedded in the document) is
  measured by HarfBuzz and drawn as glyph outlines. It looks the same in every browser, whether or not the
  font is installed, and follows Word's own settings: kerning only from the size `w:kern` names, and only the
  ligatures, number forms, stylistic sets and contextual alternates the run asks for. Arabic, Hebrew, Indic
  and Thai text is shaped by HarfBuzz, and lines that mix directions are ordered by the Unicode
  bidirectional algorithm: English inside a right-to-left paragraph keeps its word order, and Hebrew or
  Arabic inside a left-to-right paragraph runs right to left.
- **Whose font wins.** Yours: a font in `fonts` for the family, then your alias, and only then a font the
  document embeds under that name. Embedded fonts are used whether or not a `registerFont` adapter registered
  them for the browser; `embedded: false` keeps the document's fonts from the shaper altogether.
- **What it leaves alone.** A browser cannot read installed font files, so text in a family with no font
  given stays with the browser, as does any piece holding a character none of the given fonts has (CJK,
  emoji) or a colour glyph. Each piece is measured and drawn the same way, so the two never disagree.
- **Scope.** Word documents: body text, tables, footnotes and endnotes, headers and footers, text boxes and
  shapes. PowerPoint: slide text, tables and diagrams as painted by `<OfficeFile>` and `getPaintables`.
  Excel: cells, shapes and text boxes on the sheet pages and print pages painted by `<OfficeFile>` and
  `getPaintables`, and in the interactive sheet viewer (`interactiveSheets`, resident and worker-backed),
  including its auto-fit and print pages; cell text is set without kerning or ligatures, as Excel sets it.
  Charts in all three formats: titles, axis and data labels and legends are measured and drawn by the shaper
  in the families it has fonts for, without kerning or ligatures.
  Find highlights, selection edges and clicks follow the shaped glyphs: each letter is placed where the
  shaper set it, not at an even share of the text's width. Streamed sheets (painted by their server)
  and the slideshow player still use the browser. In shapes and slides, kerning follows the
  run's `kern` size, character spacing is added between clusters (joined scripts keep their forms), and
  outlined text is stroked along the glyph paths; WordArt that bends its text (a text warp) stays with the
  browser. A left-to-right Word line holding an inline picture orders each word but not the line, and text
  in a Word table cell with rotated text keeps the simpler placement used without shaping. Glyph outlines
  are not hinted.
- **Cost.** Off by default, and then nothing loads and no pixel moves. On, the shaper is a separate chunk
  (about 260 kB gzipped) that loads with the first document. Keep the options object's identity stable: a
  new object lays the document out again. The interactive sheet viewer keeps its shaper for as long as the
  workbook is open, so it counts the font files and a bounded cache (about 5 MB plus the fonts' size) against
  its memory budget; fonts too large for what is left are not loaded, and a notice says the browser is
  drawing the text.
- **Content Security Policy.** In the published build HarfBuzz's WebAssembly is read from a `data:` URL, so
  the policy must allow `data:` in `connect-src` and `'wasm-unsafe-eval'` in `script-src`. If the shaper
  cannot load, the document is drawn by the browser and `getPaintables(...).shapingDiagnostics` says why.

Fonts must be TrueType or OpenType files (not WOFF). `PaintOptions.shaping` and the worker's render option
take the same object. The design and the later stages are in
[docs/superpowers/specs/2026-12-24-harfbuzz-shaping-design.md](docs/superpowers/specs/2026-12-24-harfbuzz-shaping-design.md).

### Slide appearance

PowerPoint slide backgrounds (solid, gradient, pattern, picture and theme
`bgRef`, inherited slide → layout → master) and the master's and layout's
non-placeholder artwork (logos, bands, rules) are attached by a lazily loaded
enrichment step. `<OfficeFile>`, `<OfficeDoc>`, print and the worker run it
for you before painting.

**Hosts that call `renderSlide` directly run `enrichSlideAppearance` first.**
Without it the slides paint as before, with only the solid background colour
and no master or layout artwork:

```ts
import { parsePptx, enrichSlideAppearance, renderSlide } from 'officeview'

const doc = await parsePptx(pkg)
await enrichSlideAppearance(doc)   // loads its code on demand; runs once per document
// enrichment adds background and artwork pictures to doc.images, so decode them after this
renderSlide(doc.slides[0], ctx, metrics, images)
```

`enrichSlideAppearance` needs the document `parsePptx` returned. A cloned or
deserialised document (for example one posted from a worker) has no package
handle, so it paints as before and records a `no-package` diagnostic in
`doc.diagnostics`. Known limits are listed in
[`docs/validation/slideshow.md`](docs/validation/slideshow.md).

### Slideshow

PowerPoint documents can be presented as a full-screen slideshow, with their
transitions (3-D transitions and Morph included), animations, timings, click
triggers, audio and video, and with
Presenter View (speaker notes, the next slide and a timer) in a second window
or on the same screen. The show engine is a
lazily loaded chunk (`src/slideshow/`); it is fetched the first time a show
starts (or when the pointer reaches the Present button), so the eager bundle
carries only the start code. It draws with WebGL2 and falls back to Canvas 2D.

**Starting a show.**

- The PowerPoint toolbar has a **Present** button. The button starts from the
  current slide; its menu offers "From beginning", "From current slide" and
  "Presenter View". It is hidden with `showToolbar={false}` or
  `allowPresent={false}`.
- With focus inside the viewer, **F5** presents from the beginning and
  **Shift+F5** from the current slide; **Alt+F5** (Shift+Alt+F5 from the
  current slide) presents with Presenter View. `presentShortcuts={false}`
  turns the keys off. Ctrl/Cmd+F5 stays the browser's reload.
- Hosts can start a show themselves through the viewer's `ref` (below).

**Keys during the show** (PowerPoint's Slide Show keys):

| Action | Input |
|---|---|
| Next build or slide | click, Space, Enter, →, ↓, PageDown, N, swipe left, wheel down |
| Previous build or slide | ←, ↑, PageUp, P, Backspace, swipe right, wheel up |
| First / last slide | Home / End |
| Go to slide n | type the number, then Enter |
| Black / white screen | B or `.` / W or `,` (any key except Esc resumes) |
| Pause / resume an automatic show | S or `+` |
| Switch between Presenter View and the audience view (one screen) | Alt+F5 |
| Exit | Esc or `-` |

Esc always exits, in every mode, including kiosk shows. Previous snaps to the
previous click checkpoint without playing anything backwards. Hidden slides
are skipped by next and previous; go-to-slide can still show them. Clicking a
shape with a trigger runs its interactive animation, and clicking a shape with
a hyperlink follows it (slide jumps, and `http:`, `https:` and `mailto:` links
in a new tab); other clicks advance. The show ends on a black "End of slide
show, click to exit." slide, unless it loops. After the show, the viewer
scrolls to the last slide shown and focus returns to where it was.

**Host API.** `OfficeDoc` and `OfficeFile` accept a `ref` that exposes an
`OfficeViewerHandle`:

```tsx
import { useRef } from 'react'
import { OfficeFile, SlideShowError, type OfficeViewerHandle } from 'officeview'

const viewer = useRef<OfficeViewerHandle>(null)

<button onClick={() => {
  // Call present() synchronously inside the click handler: no await before it.
  viewer.current?.present({ from: 'beginning' })
    .then((session) => session.ended)
    .catch((e) => { if (e instanceof SlideShowError) console.warn(e.code) })
}}>Present</button>
<OfficeFile ref={viewer} data={fileBytes} />
```

- `present(opts?)` takes `from` (`'beginning'`, the default; `'current'`; or a
  0-based slide index, which may be a hidden slide) and `presenterView`
  (below). It resolves to a `SlideShowSession` with `slideIndex`, `buildIndex`,
  `surface` (`'fullscreen'` or `'in-window'`), `presenter` (`'window'`,
  `'swap'` or `'none'`), `next()`,
  `previous()`, `goTo(slideIndex)`, `exit()` (idempotent) and `ended`, a
  promise that resolves exactly once when the show exits for any reason and
  never rejects.
- **Gesture rule.** Browsers allow full screen only during a user gesture, and
  an `await` can lose it. So call `present()` **synchronously** inside the
  host's click or key handler: it requests full screen before its first
  `await`. Where the browser reports no user activation
  (`navigator.userActivation`), it rejects with `'gesture-required'` and opens
  nothing.
- **One show per page document.** A second `present()` in the same document,
  from any viewer, rejects with `'already-presenting'`.
- **Full screen refused is not an error.** The show then runs in the window,
  over the viewer's page, with a notice and a "Click for full screen" control;
  `session.surface` is `'in-window'`.
- Unmounting the viewer, replacing its document or setting
  `allowPresent={false}` ends a running show.

**Presenter View.** `presenterView` chooses it:

- `true` opens a second browser window for the presenter in the same gesture,
  before full screen. It shows the current slide (a mirror of the audience
  picture, animations included), the next click or slide, the speaker notes
  (with A+ / A−), an elapsed timer and the clock, Previous / Next / End show /
  Black screen buttons, "See all slides", a "Go to slide" field, "Swap
  displays" and a collapsible "Effect notes" panel listing what was
  approximated or refused. `session.presenter` is `'window'`.
- `'auto'` (the default) opens the window only when officeview has already
  prepared a two-screen placement: the browser has the Window Management
  permission, so Presenter View can open on one screen and the audience go
  full screen on the other. Otherwise a plain Present shows the audience only,
  full screen, and Presenter View is one Alt+F5 (or menu choice) away. (A
  popup costs the click's user activation in Chromium, so opening it without a
  placement would leave the audience out of full screen.)
- `false` shows the audience only (`'none'`).
- **One screen.** If the window is blocked or cannot open, the show starts on
  Presenter View inside the viewer (`'swap'`), and Alt+F5 switches between
  Presenter View and the audience picture.
- **Two screens.** Where the browser supports Window Management, "Use both
  screens" asks for the permission on a click and places the windows; in
  other browsers drag the window to the other screen (a one-time hint says
  so).
- Presenter input (its buttons and keys) works in kiosk shows; audience input
  stays blocked. Esc in either window ends the show, and closing the viewer
  closes the presenter window.

**Audio and video.** Audio and video on slides play on the show's timeline
(including PowerPoint's play, pause, resume, stop and toggle-pause commands
and sound across slides), and transition sounds and sounds attached to
animations play, wherever the browser decodes the format. A clip the browser cannot decode keeps its poster picture,
diagnosed; one the browser refuses to start (autoplay) shows a "Click to
play" button and the show continues (a refused sound has no poster, so it is
only diagnosed). Video plays in an overlay at its shape's
position. Media is read lazily, at most 512 MiB per file.

**3-D transitions and Morph.** PowerPoint's 3-D transitions (vortex, switch,
flip, ripple, honeycomb, prism with its Cube / Box / Rotate variants, doors,
window, ferris, gallery, conveyor, glitter, warp, shred, and the prstTrans
presets fall over, drape, curtains, wind, prestige, fracture, crush, peel off,
page curl, airplane and origami) draw as GPU shaders on WebGL2. On Canvas 2D,
or when a shader cannot draw (memory, compile), each draws its catalogued 2-D
look-alike (dissolve, push, checker, split or fade), diagnosed. Morph (by
object, word or character) moves, resizes, rotates and recolours the objects
the two slides share (by `!!` name, then name and kind, then text, then
geometry) and fades the rest, on both backends. Both are close look-alikes,
not frame-exact copies of PowerPoint: PowerPoint does not publish how it draws
them, and no PowerPoint capture has been compared yet. Reduced motion turns
each into a crossfade.

`present()` rejects with a `SlideShowError` whose `code` is one of:

| Code | When |
|---|---|
| `gesture-required` | the browser reports no user activation for the call |
| `not-presentable` | the document is not a PowerPoint deck, or `allowPresent` is false |
| `already-presenting` | a show is already starting or running in the same page document |
| `load-failed` | the slideshow chunk or the show data could not be loaded ("Slideshow could not load. Reload to retry.") |
| `cancelled` | the start was cancelled before it finished: Esc, unmount, document change, `allowPresent` withdrawn |
| `invalid-slide` | `from` is not an integer slide index in range |

**Props.** `OfficeFile` passes all of them through to `OfficeDoc`.

| Prop | Type | Default | What it does |
|---|---|---|---|
| `allowPresent` | `boolean` | `true` | `false` hides Present and makes `present()` reject with `not-presentable` |
| `presentShortcuts` | `boolean` | `true` | F5 / Shift+F5 start a show while focus is inside the viewer |
| `slideShowMotion` | `'auto' \| 'full' \| 'reduced'` | `'auto'` | `'auto'` follows `prefers-reduced-motion`; `'reduced'` turns transitions into a crossfade of at most 200 ms and jumps each build to its end state |
| `onSlideShowStart` | `() => void` | | the show has started |
| `onSlideShowEnd` | `() => void` | | fires exactly once per started show, before `session.ended` resolves |
| `onSlideShowSlideChange` | `(slideIndex: number, buildIndex: number) => void` | | the slide or the click checkpoint changed |
| `onSlideShowDiagnostic` | `(diagnostic: SlideShowDiagnostic) => void` | | an effect was approximated, replaced by a stand-in or refused; deduplicated per effect and slide, never per frame |

Reduced motion never adds motion: a cut stays a cut. PowerPoint itself ignores
the operating-system setting; following it is a deliberate accessibility
choice that `slideShowMotion="full"` overrides.

**Embedding.** In an iframe, full screen needs the host's permission:

| Need | Host requirement | When refused |
|---|---|---|
| Full screen | iframe `allow="fullscreen"` (and the host page's Permissions-Policy) | the show runs in the window, with a notice and a diagnostic |
| Presenter View window | a `sandbox` iframe must include `allow-popups` | Presenter View runs on one screen, inside the viewer (`popup-blocked`) |
| Two-screen placement | iframe `allow="window-management"` | the presenter window opens where the browser puts it; the presenter can drag it (`placement-*` diagnostics) |
| Presenter View styles | a CSP whose `style-src` allows officeview's stylesheet URL (the presenter window inherits the page's CSP; host nonces are not copied into it) | Presenter View works with browser default styles (`presenter-styles-blocked`) |

For example:
`<iframe src="…" allow="fullscreen; window-management">`.
Link officeview's stylesheet (`officeview/style.css`) rather than inlining it,
so a host CSP of `style-src 'self'` covers the presenter window too.

officeview does not need a `sandbox`. If you add one, use
`sandbox="allow-scripts allow-popups"` and leave out `allow-same-origin`.

> **Warning.** Never combine `allow-scripts` with `allow-same-origin` for a
> framed page served from the embedding page's own origin. That page can then
> reach its parent and remove its own `sandbox` attribute, so the sandbox
> protects nothing.

Without `allow-same-origin`, the frame has an opaque origin:

- its requests carry `Origin: null`, so the framed page's module scripts and
  the deck it fetches must be served with CORS headers that allow them (a
  linked stylesheet applies without CORS);
- browser storage is unavailable, so officeview does not remember that the
  presenter dismissed the two-screen drag hint.

If the framed page must keep its own origin, serve it from a different origin
than the embedding page (for example another subdomain). Then
`allow-scripts allow-same-origin allow-popups` still sandboxes it, because a
cross-origin frame cannot reach its parent's `<iframe>` element.

**Known limits.**

- **macOS often captures F5** (dictation), so the key may never reach the
  page. The Present button, or a host button calling `present()`, is the
  reliable start.
- **"Browsed by an individual" (`p:browse`) shows** are presented the normal
  way (full screen), with a diagnostic.
- **Custom shows** (`p:custShow`) play the whole deck, with a diagnostic.
- **Kiosk shows** block clicks, keys, triggers and hyperlinks (Esc still
  exits) and restart after their `restart` time; the host API still
  navigates.
- **Media limits.** An indefinite clip started by a play command never
  ends its media node on the timeline, so an effect waiting on that clip's end
  does not run (effects timed after the command, as PowerPoint writes them,
  do). Video sits in an overlay that effects on its shape do not move. TIFF
  pictures do not paint in Chrome or Firefox.
- **Presenter View limits.** Grid thumbnails other than the current and next
  slides show no pictures; words and letters built one at a time are
  clipped to their boxes, so italic overhang and text shadow are cut. There
  is no pen, laser pointer or highlighter.
- **3-D and Morph limits.** 3-D transitions are look-alikes, and on Canvas 2D
  they play their 2-D look-alike. Morph is an approximation: objects that
  differ in geometry, picture, group, table or chart crossfade (dipping up to
  25 % at the midpoint), word and character pairs move with their shape, a
  Morph on the first slide (or one whose previous slide is not ready) fades in
  instead, and on a tight memory budget a Morph falls back to a fade. Each
  case is diagnosed.
- No effect is silently skipped: everything approximated, replaced or refused
  reaches `onSlideShowDiagnostic`. The full effect catalogue, the validation
  record and the remaining limits are in
  [`docs/validation/slideshow.md`](docs/validation/slideshow.md).

## Current coverage

**Word (.docx)** — paragraphs and runs (bold/italic/underline/strike/size/color/highlight), alignment incl. justify, indents, spacing, line spacing, page size and margins, section breaks, pagination, hyperlinks, embedded images (inline **and** floating/anchored, incl. `behindDoc`), tables (spans, vertical merges across rows *and* page breaks, shading, borders, per-row heights, `w:vAlign`, repeating header rows), headers/footers on every page with live `PAGE`/`NUMPAGES` fields, `w:titlePg` first-page variants, and list numbering (decimal, bullet, alphabetic, roman, nested levels) with hanging indents. Chinese and Japanese text follows Word's line rules, each by its setting: lines end between characters but not before a closing mark or after an opening one (`w:kinsoku`), one closing mark may stand past the right margin (`w:overflowPunct`), a quarter-em gap separates it from Latin letters and digits (`w:autoSpaceDE`, `w:autoSpaceDN`), and seven East Asian font families (PMingLiU, MingLiU, Microsoft JhengHei, Microsoft YaHei, SimSun, MS Gothic, MS Mincho) get Word's taller line; others, such as DFKai-SB, do not yet. No first or last line of a paragraph stands alone on a page (`w:widowControl`). A line's room counts its first-line or hanging indent. RTF (`\widctlpar`, `\nowidctlpar`) and ODT (`fo:widows`, `fo:orphans`, `style:text-autospace`, `style:punctuation-wrap`, `style:line-break`) set the same rules. Not covered: the paragraph's language (the marks are those of Traditional Chinese, Simplified Chinese and Japanese together), a document's own lists of marks (`w:noLineBreaksBefore`, `w:noLineBreaksAfter`), Korean line breaking, spreading a justified line between Chinese characters, `w:keepNext` and `w:keepLines`.

**Excel (.xlsx)** — sheets, shared and inline strings, numbers/booleans, styles (fonts, fills, borders, number formats incl. percent, thousands, date serials), custom column widths and row heights, and merged cells painted across their full range with interior gridlines masked out. Charts (see [Charts](#charts)), line, column and win/loss sparklines (see [Sparklines](#sparklines)), table and pivot table styles, slicers and timelines (see [Tables](#tables)) and conditional formatting (see [Conditional formatting](#conditional-formatting)) are drawn in place. In the interactive viewer, pivot tables, slicers and timelines can be changed (see [Changing pivot tables](#changing-pivot-tables)).

**PowerPoint (.pptx)** — slides, shapes (rect/roundRect/ellipse) with fills, outlines and rotation, text bodies (runs with color/bold/italic/typeface, alignment, insets, vertical anchor, wrapping), embedded pictures with `a:srcRect` cropping, and tables (`a:tbl` grid, `gridSpan`/`rowSpan`/merges, cell fills, banding and first-row styling resolved from `tableStyles.xml`). Slide backgrounds (solid, gradient, pattern, picture and theme `bgRef`, inherited slide → layout → master) and the master's and layout's non-placeholder artwork (logos, bands, honouring `showMasterSp`) are attached by a lazily loaded enrichment step that `getPaintables` (and so `<OfficeDoc>`, print and the worker) runs before painting. A host that calls the low-level `renderSlide` directly sees the slides without them unless it first awaits `enrichSlideAppearance(doc)`, which is exported for that purpose and loads its code on demand.

**Writer (.odt)** — paragraphs and runs (bold/italic/underline/strike/size/color/background), alignment, indents, spacing, line spacing, headings with outline levels and outline numbering, lists (bullets, decimal/alpha/roman with `display-levels`, continue/start control) with hanging indents, tables (spans, covered cells, shading, borders, per-row heights, `vertical-align`, repeating header rows), inline and floating/anchored images (wrap modes, `behindDoc`, z-order), page layouts and master pages with headers/footers, and live page-number/page-count fields. Rendered through the same layout engine as Word, so search, selection and zoom work unchanged. Known gaps: text boxes and vector shapes, change tracking and annotations (accepted/ignored), multi-column text, nested tables, and per-cell padding beyond the table default.

**Rich Text (.rtf)** — parsed directly from the byte stream (RTF is plain text, not a zip, so it never goes through `OfficePackage`) and mapped onto the same intermediate model as `.docx`, which means pagination, painting, search and selection come from the existing pipeline rather than a second renderer. Supported: runs (bold/italic/underline/strike/size/font/colour/highlight), the font and colour tables, paragraph alignment incl. justify, indents, spacing and line spacing, `\par`/`\line`/`\tab`, page size/margins/`\sect` sections incl. landscape (writers store landscape pages in their final orientation, so explicit `\paperw`/`\paperh` are honoured rather than rotated again), `\uN` unicode (with `\ucN` fallback skipping, group-scoped `\uc`, and negative/surrogate-pair recovery), `\'hh` code-page escapes decoded through `\ansicpgN` or the active font's `\fcharsetN` (using a complete built-in windows-1251 table for runtimes whose `TextDecoder` lacks it -- and, for consistency, on every runtime, because Node decodes the encoding's undefined byte `0x98` differently from the standard. `\deff` supplies the default font and its charset before any explicit `\fN`, and Symbol/Wingdings `\'hh` bytes are resolved through a Symbol glyph table (`\'b7` is a bullet), falling back to the raw byte for codes outside the table; list markers in `{\pntext}` and `{\listtext}` decode through the same code-page logic as body text), tables (`\trowd`/`\cellx`/`\intbl`/`\cell`/`\row` with borders, shading and vertical alignment), inline pictures (`\pict` with `\pngblip`/`\jpegblip` hex payloads), and list paragraphs (`\pntext`/`\listtext`/`\ilvl`). Deliberately not rendered: `\emfblip`/`\wmetafile` vector metafiles, drawing shapes, fields and embedded objects — these are skipped rather than mis-rendered. Nested tables (`\itap` > 1) are flattened into the outer table.

**Macro-enabled files, templates and shows** — `.docm`, `.xlsm` and `.pptm`, the templates (`.dotx`, `.dotm`, `.xltx`, `.xltm`, `.potx`, `.potm`) and shows (`.ppsx`, `.ppsm`) open exactly like the plain file. Detection leaves the VBA project unopened. By default no macro runs. A file that carries macros shows one line, "This file contains macros. They are not run." (`macroNotice={false}` hides it), and its document has `macros`, a `MacroInfo[]` that `<OfficeFile onMacros>` also hands to the host. Each entry names the part (`xl/vbaProject.bin`, or an Excel 4.0 macro sheet), its declared size and whether a signature part is attached (the signature is not verified); the first entry's `bindings` list what in the document points at a macro: spreadsheet shapes and form-control buttons, macro names in the workbook, Word `MACROBUTTON` fields and PowerPoint macro actions (up to 256). An Excel 4.0 macro sheet keeps its tab but is empty: its formulas are neither shown nor evaluated. A cell whose formula calls a VBA function shows its saved value. `detectMacros(pkg, kind)` runs the same check on an `OfficePackage`. Binary formats (`.xlsb`, `.doc`, `.xls`, `.ppt`) and add-ins are unsupported. The streaming server admits these files too: under `visible-only` it strips the VBA project, its signature, Word's VBA data and macro sheets before anything is parsed, and the session manifest carries the notice `macros-not-run`, which the remote viewer shows as the same line.

**Page viewer (default)** — stacked per-page canvases, DPR-aware and hi-dpi when zoomed, pinch/drag/wheel/double-tap zoom with clamped panning, in-document text search with match navigation and highlighting, and text selection (drag, double-click for a word, triple-click for a line; by touch, press and hold then drag, with handles and a loupe) with copy via `Cmd/Ctrl+C` or an on-screen button. Opt-in interactive spreadsheets use the grid behavior described above. When page tracking is slow, a navigation event for the target of a pending `goTo` still reports `source: "controller"`.

### Python cells

A workbook with Python in Excel cells opens like any other, and no Python runs. Its document has `python`, a `PythonInfo`: the part that holds the code (`xl/python.xml`), the workbook's start-up code, each script as stored, and each Python cell with its script index, whether it returns an Excel value or a Python object, and the references it passes (the script names them `%P2%`, `%P3%` and so on). Cells are listed in Excel's calculation order: sheets in tab order, then row by row. Up to 4,096 cells are listed and `cellCount` counts them all.

The viewer shows one line, "This workbook contains Python. Saved results are shown.", in its own language; `pythonNotice={false}` hides it.

Each Python cell shows the result the file saved. A Python cell with no saved result stays empty. A cell that returns a Python object shows the text Excel shows for it, such as `DataFrame` or `Image`, and its entry in `python.cells` has `result`: the Python type, the object's text form, and the saved card, which is a table preview (`preview`) or the plot's picture part (`image`). A plot returned as an Excel value is reported as `result.kind === 'image'` and is drawn in its cell: the whole picture, in its own proportions, centred in the cell (or in the merge the cell starts). At most 1,024 pictures are drawn in cells; a cell past that, or one whose picture cannot be read, keeps the fallback the file saved.

Choose **Python** beside the viewer to read the code. The panel lists the start-up code and every Python cell with its code, what it reads, and the saved card: a DataFrame's table preview or a plot's picture (PNG, JPEG or GIF, up to 8 MB each and 32 MB in all). It lists at most 200 cells and 20,000 characters of each script. It is for reading only, copying from it follows `allowCopy`, and it stays out of print output when `allowPrint` is false. `pythonNotice={false}` hides the panel with the line. A streamed document has no Python panel. Large workbooks opened by the worker do not report `python` yet.

### VBA source and execution policy

**Inspecting VBA source.** Choose **Macros** beside the local viewer to read a module as plain text. The reader loads on demand and labels likely automatic procedures. It withholds locked projects and projects whose protection state cannot be verified. Copying follows `allowCopy`. Hiding the notice also hides the panel. A streamed document, a detached model without its local package handle, or an ambiguous multi-project file has no source panel. Compiled code, form layouts and signature verification are outside this viewer. The panel accepts an unused zero flag at the end of a compressed chunk, including before the next chunk. Execution checks still reject projects with this padding.

In Excel, Word and PowerPoint files with readable source, use **Find in modules** to search the project. Enter moves forward and Shift+Enter moves backward, wrapping across modules. The panel shows the module name and line and highlights one match. Search treats punctuation literally, ignores ASCII letter case and preserves other characters. It never runs the code.

### Experimental Excel macro execution

Macros never run automatically. They run only when the host opts in and the person confirms one action inside a sandbox. The source viewer works independently. Execution is off by default, including for signed files. A signature is reported but never verified or trusted.

To enable the experiment in a trusted deployment, copy the standalone asset exported at `officeview/macro-worker` to **`/officeview-vba.js`** on the viewer's own HTTPS origin. Serve it unchanged as JavaScript with no redirects or credentials. Verify that **both HEAD and GET** return status 200 and this exact response header, including on a cache hit.

```http
Content-Security-Policy: default-src 'none'; connect-src 'none'; script-src 'none'; worker-src 'none'
```

The host is responsible for the actual GET response and the integrity of the asset. A HEAD preflight alone cannot attest to either. Keep the option off unless the deployment and browser pass the isolation tests. Permit the page to request this same-origin worker and its HEAD check. No blob or main-thread fallback is provided.

```tsx
<OfficeFile data={file} interactiveSheets allowMacroExecution />
```

Use the same props with `OfficeDoc` and a locally parsed workbook. The warning stays visible in enabled mode even with `macroNotice={false}`. Each action creates a fresh, short-lived worker. Opening a document, selecting a cell, recalculating, following a link and viewing source cannot start one.

- Choose **Choose a macro** and select a public standard-module Sub without parameters, or click a supported bound shape or button. You can click any visible part of a bound shape, even across frozen panes or after resizing rows and columns. Check the workbook, sheet and procedure, then choose **Run once**.
- For a direct whole-cell custom formula such as `Tax(A1)`, select its cell and choose the matching Function from the procedure list. Review its arguments and saved value, then choose **Calculate this cell once**. Only that cell receives a result. In both direct calls and formula chains, numeric literals in the worksheet formula keep the first 15 significant digits. Numbers read from cells retain their stored precision. Later runs can read the result even when the original formula had no saved value or showed an error. No automatic recalculation follows.
- For a numeric output that depends on a custom formula, select the output, choose **Choose a macro**, then **Review formula chain**. Check the worksheet, cells, functions and limits before choosing **Calculate chain once**. If C2 is `A2*B2`, D2 is `AddFee(C2)` and E2 is `SUM(C2:D2)`, confirming E2 updates C2, D2 and E2 together. A failure keeps the previous view. Nothing else recalculates.
- After a Sub edits an input, select a dependent numeric formula and choose **Review dependent formula**. Review the edited inputs and all formula cells to update, then choose **Recalculate once**. For example, after a Sub writes 254 to C2, a saved result of −99 for `D2=C2*2` stays visible until you confirm. The result then becomes 508. This action sends no VBA source. Use **Review formula chain** for formulas that call custom functions.
- To update several formulas together, enter addresses such as `C2:D2, F2` in **Dependent formulas on this sheet** and choose **Review batch**. Without a filter, each output must depend on at least one edited input. Check the outputs and their shared prerequisites, then choose **Recalculate once**. If any calculation fails, all previous values stay in place. See [batch limits and examples](validation/vba-native/2026-12-28/V16.md).
- With a procedure filter active, select a visible formula such as `=SUBTOTAL(109,Orders[Posted])` or a formula that uses its result. Choose **Review filtered formula** or **Review batch**, check the visible row count and outputs, then choose **Recalculate once**. Every requested output must depend on a subtotal over complete data columns on the filtered sheet. The outputs can be on a [separate dashboard](validation/vba-native/2026-12-29/V22.md). For example, select `=SUBTOTAL(109,Data!B2:B4)` on the dashboard and verify the source and destination sheets before confirming. When that column contains [line-item formulas](validation/vba-native/2026-12-29/V24.md), the review identifies visible inputs to recalculate before taking the subtotal. Those results and the dashboard update together. This sends no VBA source. **Clear filter** restores the earlier formula results and keeps procedure edits. See [filtered formula limits](validation/vba-native/2026-12-28/V20.md).
- Changes are private to the current view. Applying or resetting results preserves the sheet, selection, zoom and scroll position, including at the edges of a small viewer. Other formulas and charts may be stale. **Reset to saved values**, closing the view or revoking opt-in discards changes. Printing is disabled while changes are visible. The original file is unchanged.

The initial subset accepts a single unlocked project in a resident, interactive XLSM or XLTM. It supports typed scalar locals and parameters, direct calls, block conditionals and loops, a few math and string functions, informational MsgBox, Worksheets, ActiveSheet, Range and Cells. Range addresses and worksheet selectors must be literals. Only visible, unrotated top-level DrawingML shapes and pictures or absolute-position VML buttons with simple local bindings are candidates. Ambiguous binding attributes are excluded. Protected or hidden sheets, hidden rows or columns, merges, pivots, time formats, copy restrictions, cached-only, paged and streamed workbooks are excluded. Limits include 10,000 input cells, 1,000 writes, 100,000 steps and two seconds per run. Unsupported operations stop the run without publishing partial changes.

**Cleaning text.** To turn `sku_07:Paid` in A2 into `SKU-07/paid` in B2, split the label into fields, normalize each field and join them again.

```vb
Sub CleanLabels()
    Dim fields() As String
    If InStr(Range("A2").Value2, ":") > 0 Then
        fields = Split(Range("A2").Value2, ":", 2)
        fields(0) = UCase(Replace(fields(0), "_", "-"))
        fields(1) = LCase(fields(1))
        Range("B2").Value2 = Join(fields, "/")
    End If
End Sub
```

Case conversion accepts ASCII. Searches are case-sensitive. `Split` requires a nonempty input and a dynamic String array. `Join` accepts a one-dimensional String array. See [string functions and limits](validation/vba-native/2026-12-28/V11.md).

**Sorting and filtering rows.** Include every column of a record in the sort rectangle. Specify one to three keys, their sort directions and an explicit header choice. This example sorts orders by region and then amount, selects paid or pending orders in the East region and adds one to each visible quantity.

```vb
Sub AdjustOrders()
    Dim cell As Range
    Range("A1:D20").Sort Key1:=Range("A2"), Order1:=xlAscending, Key2:=Range("B2"), Order2:=xlDescending, Header:=xlYes
    Range("A1:D20").AutoFilter Field:=1, Criteria1:="East"
    Range("A1:D20").AutoFilter Field:=3, Criteria1:="Paid", Operator:=xlOr, Criteria2:="Pending"
    For Each cell In Range("D2:D20").SpecialCells(xlCellTypeVisible)
        cell.Value2 = cell.Value2 + 1
    Next cell
End Sub
```

Sort and ordinary AutoFilter rectangles can span up to 4,096 cells. AutoFilter also accepts the exact rectangle of a verified table with up to 1,000 data rows and 8,192 cells including its header. Sort plain, editable data with numeric or short ASCII keys. Equal keys preserve row order and blanks come last. You can sort again using saved text that moved in a previous sort, including in a later confirmed run. Text entered by a macro remains ineligible as a sort key.

A filter hides entire rows and keeps the header. Repeat a field to replace its criterion. While filtered, use a single data column for the visible loop. If there are no visible cells, the run stops and discards pending changes.

Use [numeric or blank criteria](validation/vba-native/2026-12-29/V21.md) to select unpaid orders from 100 up to, but excluding, 500. Here column B is blank when payment is pending. Use `"<>"` instead to select nonblank entries.

```vb
Sub Unpaid()
    Range("A1:B6").AutoFilter 1, ">=100", Operator:=xlAnd, Criteria2:="<500"
    Range("A1:B6").AutoFilter 2, "="
End Sub
```

Use `ActiveSheet.ShowAllData` in the procedure to restore ordinary range access. After a run, choose **Clear filter** to keep your edits or **Reset to saved values** to discard them. See [supported layouts and limits](validation/vba-native/2026-12-28/V14.md).

**Visible subtotals.** A procedure can calculate across one or more complete data columns while its filter is active. Clear the filter before writing to the same sheet. For example, with a header on row 1 and status in column A, this procedure sums amounts in the visible rows.

```vb
Sub TotalKept()
    Dim total As Double
    Range("A1:B9").AutoFilter 1, "Keep"
    total = WorksheetFunction.Subtotal(109, Range("B2:B9"))
    ActiveSheet.ShowAllData
    Range("D2").Value2 = total
End Sub
```

Use 1 for average, 2 for numeric count, 3 for nonblank count, 4 for maximum, 5 for minimum or 9 for sum. For example, [`SUBTOTAL(103,Data!B2:B20)`](validation/vba-native/2026-12-29/V25.md) counts visible codes including saved text, zero and False. Blank and filtered-out cells contribute nothing. The corresponding 101–109 codes follow the same visibility rules. See [supported inputs and limits](validation/vba-native/2026-12-28/V19.md).

**Combine filtered ranges.** To include shipping in an unpaid orders dashboard, review `=SUBTOTAL(109,Orders[Total],Orders[Shipping])`. For adjacent columns, `=SUBTOTAL(109,Data!D2:E5)` gives the same result. Each occurrence counts, so including Shipping twice also adds its values twice. The review lists each distinct combination of ranges in argument order.

Use up to 29 references per call, each covering at most 1,024 cells. Every reference must span all data rows of the same filter and stay within its columns. In a procedure, use plain data such as `WorksheetFunction.Subtotal(109, Range("D2:D5"), Range("F2:F5"))`. For calculated line items, use the separate worksheet review. See [multi-range behavior and limits](validation/vba-native/2026-12-29/V29.md).

**Variable-sized batches.** A confirmed Excel procedure can measure an import, skip its header and loop over the populated rows. This example assumes a column of numeric receipts with a header at A1 and a blank column before the result.

```vb
Sub PostBatch()
    Dim n As Long
    Dim cell As Range
    Dim total As Currency
    n = Range("A1").CurrentRegion.Rows.Count - 1
    If n > 0 Then
        For Each cell In Range("A1").Offset(1, 0).Resize(n, 1)
            total = total + CCur(cell.Value2)
        Next cell
    End If
    Range("C2").Value2 = total
End Sub
```

`Offset(rows, columns)` moves a rectangle and `Resize(rows, columns)` changes its size from the top left. Both arguments must be Longs. Sizes must be positive. Use `.Count`, `.Rows.Count` or `.Columns.Count` to measure a result. Every step must stay inside the worksheet.

`ActiveSheet.UsedRange` spans the recorded cells and view edits, including cleared cells. An empty sheet returns A1. This can differ from desktop Excel's historical formatting extent. `CurrentRegion` starts at one occupied cell and grows to blank boundaries, including diagonal neighbors. Regions and iterations are limited to 4,096 cells. Ambiguous blank text and unavailable values stop region discovery. Reset discards all edits.

**Find a record and the last used row.** This button procedure marks a matching order in column B. The order codes in A2:A5 and the search key in C2 are printable ASCII text. If no order matches, the earlier edit to E2 is discarded too.

```vb
Sub DispatchOrder()
    Range("E2").Value = Cells(Rows.Count, 1).End(xlUp).Row
    With Range("A2:A5").Find(Range("C2").Value2, Range("A5"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)
        .Offset(0, 1).Value = "Sent"
    End With
End Sub
```

`End` starts at one cell and takes `xlUp`, `xlDown`, `xlToLeft` or `xlToRight`. Use `.Row` and `.Column` for one-based coordinates. `Find` searches 2–4,096 cells, starting after a specified cell and wrapping once. Supply all nine arguments as above. You can switch to `xlByColumns`, `xlPrevious` and case-sensitive matching. The last two flags must be false. Use a nonempty whole-cell key of up to 255 printable ASCII characters. Wildcards, escape characters, formatted numeric searches and implicit search settings are unsupported. The first match wins. A miss stops the run unless you assign the result directly to a Range variable with `Set`.

**Handle a missing order.** A local Range starts as `Nothing`. Save a search result and test it before using the cell. This version records a missing order in E2 instead of stopping.

```vb
Sub CheckOrder()
    Dim codes As Range
    Dim hit As Range
    Set codes = Range("A2:A5")
    Set hit = codes.Find(Range("C2").Value2, Range("A5"), xlValues, xlWhole, xlByRows, xlNext, False, False, False)
    If hit Is Nothing Then
        Range("E2").Value2 = "Missing"
    Else
        hit.Offset(0, 1).Value2 = "Sent"
    End If
    Set hit = Nothing
End Sub
```

`Set other = hit` copies the reference. Both variables see later edits to those cells. Clearing or reassigning one variable leaves the other intact. Test `Is Nothing` or `Not … Is Nothing` as the entire condition of an `If` or `ElseIf`. Using an unset Range stops the run even under `On Error Resume Next`. Keep a separate variable for each loop cursor. See [Range locals](validation/vba-native/2026-12-28/V15.md).

Search plain text only. A visited number, Boolean, non-ASCII string or potentially hidden or decorated text stops the search. The check uses parsed cell formats, including built-in accounting formats. It cannot account for conditional display formats, inherited row or column styles on new cells or discarded oversized format codes. Procedures reserve `Rows`, `Columns`, `Application`, `WorksheetFunction` and the ten `xl` constants used for navigation and search.

**Summarizing a range.** A confirmed procedure can write `Range("B2").Value2 = WorksheetFunction.Average(Range("A2:A5"))`. A reviewed formula chain can pass `AVERAGE(A2:A5)`, `MIN(A2:A5)`, `MAX(A2:A5)` and `COUNT(A2:A5)` to a local function. The review lists the statistics and input ranges.

For example, a range containing 0, a blank, the label `pending` and 10 has two numbers. Its average is 5, minimum is 0 and maximum is 10. Saved text (including numeric strings), blanks and Booleans are skipped. With no numbers, MIN, MAX and COUNT return zero. AVERAGE cancels the entire run.

- Pass 1–30 ranges, each up to 1,024 cells. Shapes can differ. Repeated cells count each time. Scalar arguments and expressions in place of ranges are unsupported.
- Date-formatted cells, unavailable values and errors stop the calculation, even for COUNT. Text entered by a Sub also stops it because Excel may convert the entry. This includes an empty string. Use `ClearContents` for a blank, or reset to the saved state.
- All four worksheet methods return `Double`. Assigning a result to an Integer or Long rounds it to a whole number. Deploy the viewer and worker together for protocol v7.

**Rounding an invoice.** To round an amount in A2 to the number of places in B2, a confirmed procedure can use `Range("C2").Value2 = WorksheetFunction.Round(Range("A2").Value2, Range("B2").Value2)`. A reviewed formula chain can use `=ROUND(A2,B2)` in C2 and pass the result to a local VBA function. The review lists the cells and rounding rules.

| Worksheet function | Rule | 12.345 at 2 places | −12.341 at 2 places |
| --- | --- | ---: | ---: |
| `ROUND` | Nearest, ties away from zero | 12.35 | −12.34 |
| `ROUNDUP` | Away from zero | 12.35 | −12.35 |
| `ROUNDDOWN` | Toward zero | 12.34 | −12.34 |

Use two numeric arguments. The number of places must be an integer from −15 to 15. Negative places round to the left of the decimal point. Worksheet functions return a Double. For example, `WorksheetFunction.Round(2.5, 0)` returns 3, while VBA `Round(2.5@, 0)` rounds the Currency tie to even and returns 2. The three worksheet functions first round the amount to 15 significant digits. For example, `ROUNDUP(0.1+0.2,1)` returns 0.3, `ROUNDDOWN(4.35*100,0)` returns 435 and `ROUND(4.35*100,-1)` returns 440.

In reviewed formula chains, a final ungrouped addition or subtraction can cancel a tiny floating-point remainder. For example, `(0.1+0.2)-0.3` returns zero. Parentheses around the entire subtraction preserve the remainder. Calculated cells retain full binary64 precision for later references and for view-only results. A cell displaying 0.3 can hold 0.30000000000000004. See the [Excel comparison](validation/vba-native/2026-12-27/V3.md) for examples and limits.

Ordinary workbook recalculation also keeps intermediate binary64 values. The public formula result and displayed cell model retain 15 significant digits. Both calculation paths shorten typed decimal constants to 15 significant digits, apply worksheet rounding rules and compare numeric criteria at 15 digits. Exact lookups still compare the underlying numbers. For example, when A1 contains `0.1+0.2`, `COUNTIF(A1,0.3)` counts one match while `MATCH(0.3,A1:A1,0)` finds none. See the [Excel controls](validation/vba-native/2026-12-27/V4.md).

Run `bun run test:excel:precision` to compare the ordinary formula evaluator with 8,027 recorded numeric results from Excel for Mac and replay 24 earlier controls. The default check runs offline. The [precision report](validation/vba-native/2026-12-27/V5.md) describes the separate opt-in Excel capture and its limits.

**Weighted averages.** With prices in A2:A5 and quantities in B2:B5, this button calculates the order total and the average price per unit. A zero quantity contributes nothing. If quantities sum to zero, the division cancels both writes.

```vb
Sub PostAverages()
    Range("C2").Value2 = WorksheetFunction.SumProduct(Range("A2:A5"), Range("B2:B5"))
    Range("D2").Value2 = Range("C2").Value2 / WorksheetFunction.Sum(Range("B2:B5"))
End Sub
```

For a reviewed formula chain, use `=SUMPRODUCT(A2:A5,B2:B5)` in C2 and `=C2/SUM(B2:B5)` in D2. Select an output that calls a local VBA function, for example `=Settle(C2,D2)` in E2. Review the input ranges and calculation cells before confirming. The built-in `SUMPRODUCT` takes precedence over a VBA function with that name.

- Procedures accept 2–30 ranges for `SumProduct` and one for `Sum`. Both return `Double`. Formula chains accept 1–30 ranges for `SUMPRODUCT`.
- Use equally shaped rectangles of up to 1,024 numeric cells each. Blank, text, Boolean, error and date-formatted cells in a product range cancel the calculation, even at zero weight. Array expressions and implicit conversions are unsupported.
- The chain's 2,048 operations include packing each input range. A simple `=MyFunction(SUMPRODUCT(A1:A1022,B1:B1022))` uses the entire budget. Summing the weights and dividing takes additional operations.

**Conditional calculations.** A confirmed procedure can use `WorksheetFunction.SumIf`, `CountIf`, `SumIfs` and `CountIfs`. In this example column A holds regions, B amounts, C payment status and D2 the selected region. The button totals positive paid amounts for that region.

```vb
Sub PostPaid()
    Range("G2").Value2 = WorksheetFunction.SumIfs(Range("B2:B5"), Range("A2:A5"), Range("D2").Value2, Range("C2:C5"), "Paid", Range("B2:B5"), ">0")
End Sub
```

A reviewed formula chain can use `SUMIFS(B2:B5,A2:A5,D2,C2:C5,"Paid",B2:B5,">0")` alongside a local VBA function. The review lists the functions, input ranges and cells supplying text criteria. All conditions must match at the same position.

The same two workflows support `AVERAGEIF`, `AVERAGEIFS`, `MINIFS` and `MAXIFS`. For example, `AVERAGEIF(A2:A5,D2,B2:B5)` gives the average amount in the selected region. To find the smallest paid amount there, a button can use this procedure.

```vb
Sub MinimumPaid()
    Range("G2").Value2 = WorksheetFunction.MinIfs(Range("B2:B5"), Range("A2:A5"), Range("D2").Value2, Range("C2:C5"), "Paid")
End Sub
```

A matching zero counts toward an average. If no rows match, an average fails. A procedure can handle that worksheet failure as error 1004. Sums, counts, minimums and maximums return zero for an empty match. Formula calls to these eight functions use the built-ins even if a workbook has a VBA function with the same name.

Use up to eight conditions with equally shaped ranges of up to 1,024 cells each. Values to sum, average or compare for a minimum or maximum must be numeric. Each criteria range must contain either all numbers or all plain text. Numeric comparisons support `=`, `<>`, `<`, `>`, `<=` and `>=`. A criterion like `"007"` means the number 7. For identifier lookups that preserve leading zeros, use exact `MATCH` or `VLOOKUP`. Text equality and inequality ignore ASCII case and preserve spaces. Use 1–255 printable ASCII characters without `*`, `?` or `~`. Blanks, errors, dates, Booleans, mixed ranges and ambiguous criteria such as `"1/2"` stop the calculation. Deploy the viewer and worker together.

**Exact lookups by number or text.** A reviewed formula chain can use `MATCH(C2,A2:A5,0)` to get a one-based position and `VLOOKUP(C2,A2:B5,2,FALSE)` to get the price alongside the first matching key. The review lists the lookup functions, ranges and cells supplying text keys. The chain must contain a local VBA function. A confirmed procedure can use the same operations through `WorksheetFunction`, optionally prefixed by `Application.`.

```vb
Sub LookupPrice()
    Dim pos As Long
    pos = WorksheetFunction.Match(Range("C2").Value2, Range("A2:A5"), 0)
    Range("D2").Value = pos
    Range("E2").Value2 = WorksheetFunction.VLookup(Range("C2").Value2, Range("A2:B5"), 2, False)
End Sub
```

- For product codes, store the search key and every entry in the lookup vector or first column as text. `sku-1` matches `SKU-1`. Spaces and leading zeros matter, so `007` and `7` are distinct. Use 1–255 printable ASCII characters without `*`, `?` or `~`. Formula chains accept a quoted key or a reference to a plain text cell. They cannot use a formula's cached text. The view preserves text written to General cells, which can differ from Excel's automatic conversions.
- For numeric keys, use an entirely numeric range. For either key type, every additional column must be numeric, including unused columns. The entire range is checked even after a hit. Blanks, dates, errors, mixed key types and approximate matches are unsupported. A missing key fails the lookup unless `XLOOKUP` has a numeric fallback.
- For `MATCH`, use an explicit zero for the match mode. For `VLOOKUP`, use `FALSE` or zero for the final argument. The return column must be a positive integer literal and the result must be numeric. Whole procedure results in the signed 32-bit range use `Long`, so you can pass a position to `Offset`. Other results use `Double`. Integer arithmetic can overflow.
- Each range has a 1,024-cell limit. Formula chains share their 32 calls between lookups, rounding, range statistics, SUMPRODUCT, conditional calculations and VBA functions. Long strings can exhaust the work budget sooner. Deploy the viewer and worker together.

**Selecting a price and discount.** Suppose column C holds product codes, B holds prices and A holds discounts. D2 contains the requested code. A reviewed formula chain can use `INDEX(B2:B5,MATCH(D2,C2:C5,0))` to find the price and `XLOOKUP(D2,C2:C4,A2:A4,0)` to look left for a discount. Only the first three products qualify for discounts. A missing discount returns zero. A missing product cancels the calculation. A button can do the same work.

```vb
Sub LookupPrice()
    Range("E2").Value2 = WorksheetFunction.Index(Range("B2:B5"), WorksheetFunction.Match(Range("D2").Value2, Range("C2:C5"), 0))
    Range("F2").Value2 = WorksheetFunction.XLookup(Range("D2").Value2, Range("C2:C4"), Range("A2:A4"), 0, 0, 1)
End Sub
```

- `INDEX(range, row, column)` selects one numeric value from a numeric rectangle. Positions start at one and must be whole numbers within the rectangle. You can omit the column for a single-column range.
- `XLOOKUP(key, keys, results)` searches a single row or column from the start. The first exact match wins. Results must be numeric and have the same shape as the keys. You can append a numeric literal for a missing key, then mode `0` and search direction `1` in order. The review shows the fallback for each call. Other errors still cancel the calculation.
- Both vectors count toward the 2,048-operation limit in a reviewed chain. A simple two-vector lookup feeding one VBA function fits up to 1,021 pairs. Extra formulas or calls leave room for fewer pairs.

**Excel tables.** To copy order amounts into a second column, use the saved column names. The following procedure works with a fixed table called `Orders` on the `Data` sheet.

```vb
Sub PostOrders()
    With Worksheets("Data")
        .ListObjects("Orders").ListColumns("Posted").DataBodyRange.Value2 = .ListObjects("Orders").ListColumns("Amount").DataBodyRange.Value2
    End With
End Sub
```

Use a literal table name on `ActiveSheet` or `Worksheets(...)`. Read `ListRows.Count`, `ListColumns.Count`, `HeaderRowRange`, `Range` or `DataBodyRange`. For a single column, use `ListColumns("Amount")` or `ListColumns(1)` before `Range` or `DataBodyRange`. Admitted headers stay read-only even through a cell address. Edits immediately below or to the right make the affected table unavailable for further lookups until reset. The viewer keeps the table size fixed. On a simple sheet with a single verified table, [sort or filter the table and edit its visible rows](validation/vba-native/2026-12-28/V17.md).

In **Review formula chain**, check the table column and its resolved cells before confirming. Both `SUM(Orders[Amount])` and a function such as `NetDeposits(Orders[Amount],B2)` can use a single data column. Row selectors, totals, escaped headers and multi-column references are unsupported.

Use one header row and at least one data row. The workbook limit is 64 tables and 512 columns in total. Table names follow the fixed-name spelling rules below. Column headers must match saved text exactly and use 1–64 printable ASCII characters without leading or trailing spaces, brackets, apostrophes, `#` or `@`. An unsupported or ambiguous table withholds table access throughout the workbook. This includes unsupported calculated column definitions, saved active filters, sort metadata, totals, insert rows and query tables. Deploy the viewer and worker together. Older workers reject procedure requests containing table metadata.

**Calculated table columns.** Suppose the Orders table has a Total column defined by `=[@Price]*[@Quantity]`. Run a procedure that filters Status to Unpaid. On the dashboard, select `=SUBTOTAL(109,Orders[Total])`, choose **Review filtered formula**, check the calculation and visible rows, then choose **Recalculate once**. The current prices and quantities determine the revenue. The visible products and dashboard results update together. **Clear filter** restores the earlier formula values and keeps the procedure's edits. **Reset to saved values** drops the edits too.

For invoices, calculated columns can depend on each other within the same row. Review these definitions in order.

| Orders field | Formula |
| --- | --- |
| Gross | `=[@Price]*[@Quantity]` |
| Net | `=ROUND([@Gross]*(1-[@Discount]),2)` |
| Tax | `=ROUND([@Net]*[@TaxRate],2)` |

Reviewing `=SUBTOTAL(109,Orders[Tax])` recalculates Gross and Net before Tax, even if their saved amounts are stale. Each visible formula runs once per batch. Every body formula must match its column declaration, including hidden rows. Cycles and references outside the table are refused. A procedure cannot read the cached amounts or write to the formula cells. Filter by a plain column such as Status. See [invoice formulas and limits](validation/vba-native/2026-12-30/V31.md) and the [single-product example](validation/vba-native/2026-12-29/V27.md).

**All rows without a filter.** After a confirmed procedure edits a price or other numeric input in one verified table, enter at least two dashboard outputs such as `A1:F1`. Choose **Review all rows**, check the table, row count, edits and output addresses, then choose **Recalculate once**. Each output must depend on a SUBTOTAL of calculated fields and on a changed table input. Paid and unpaid orders both contribute. An active filter must be cleared first. Reset restores the saved inputs and formulas. See the [unfiltered Excel comparison](validation/vba-native/2026-12-31/V40.md).

For larger filtered invoices, enter the dashboard outputs, for example `A1:F1`, then select **Review batch**. Both review actions can recalculate up to 3,000 calculated cells, including shared prerequisites. That fits Gross, Net and Tax for 1,000 orders. Table arithmetic has its own budget of 16,384 operations and 2,000 ROUND calls.

Dashboard formulas have 2,048 operations plus up to 6,144 extra references to calculated table results inside SUBTOTAL. Repeated references count each time. When every range in a SUBTOTAL uses verified calculated fields, the batch can omit hidden rows from the calculation request. The review still shows the full ranges. For example, when 250 of 1,000 orders are visible, a two-column Net and Tax subtotal sends 500 cells out of 2,000. The batch review shows both counts. A two-column SUBTOTAL over verified calculated fields can include up to 2,000 visible cells across 1,000 rows. For example, `SUBTOTAL(109,Data!G2:H1001)` includes every Net and Tax amount when no rows are hidden. Other ranges keep the 1,024-cell limit. Single-formula reviews, mixed fields and selections with no visible rows count the full rectangle toward that limit. See the [invoice comparisons](validation/vba-native/2026-12-30/V37.md).

**Fixed named ranges.** A confirmed procedure can use `Range("Deposits")` to read or update a named rectangle. A reviewed chain can total it with `SUM(Deposits)` and use a named single cell in `Fee(B2,FeeRate)`. The VBA function receives the numeric value. The name must refer to an absolute address such as `Data!$A$2:$A$4` on the selected worksheet or the worksheet specified by the procedure.

Defined names at workbook or worksheet scope must be unique across the workbook, ignoring case. Use up to 64 ASCII letters, digits or underscores, starting with a letter or underscore. Cell-like names, hidden names, table collisions, relative addresses, computed definitions and external references are unsupported. More than 256 definitions, including print areas, disables named ranges for these actions. Deploy the viewer and worker together. Older workers reject procedure requests containing names.

A formula chain follows A1 references within the workbook through their formulas and uses current view values for numeric inputs. It supports decimal literals, parentheses, unary minus, `+`, `-`, `*`, `/`, `SUM` of cell references and rectangles, and calls to unambiguous local functions with numeric results. Worksheet calls require explicit `ByVal` parameters. The worker checks every reachable helper for purity and denies workbook access.

**Cross-sheet calculations.** A formula such as `=LineTotal('Order Lines'!A2:A3)` can use a read-only range on another visible sheet. Each line can in turn use a price from `Data!A2`. Unqualified references inside a formula use that formula’s own sheet. Review the sheet-qualified outputs, numeric inputs from other sheets and range arguments before confirming. Reset restores saved values on all sheets together.

Use single quotes for sheet names containing spaces or resembling addresses, and double any embedded apostrophe, as in `'Buyer''s Costs'!B2`. Qualify a rectangle only once. Use unqualified fixed names on the sheet where they are defined. External workbooks and references spanning a series of sheets are unsupported. If any sheet identity is unverified or a name contains invisible control characters or non-ASCII spaces, cross-sheet calculations are unavailable for that workbook.

A chain allows up to 128 formula cells, 2,048 operations after range expansion, 32 worksheet calls and 64 arguments per call. Formula text is limited to 8,192 characters per cell and 65,536 in total, with a combined nesting depth of 32. All calls share one worker and budget. Cycles, missing or nonnumeric inputs, volatile formulas, precision as displayed and external references are unsupported. A chain refuses a final Currency call in any cell if rounding it to 15 significant digits would lose precision. The direct one-cell action retains its existing numeric precision.

**Read-only range arguments.** For a formula such as `=NetDeposits(A2:A4,B2)`, select the formula cell and choose **Review formula chain**. Check the input rectangle and formula cells, then choose **Calculate chain once**. Even a single cell passed as a Range needs this review. This example subtracts the fee once from the sum of the deposits.

```vb
Function NetDeposits(ByVal items As Range, ByVal fee As Currency) As Currency
    Dim cell As Range
    Dim total As Currency
    For Each cell In items
        total = total + CCur(cell.Value2)
    Next cell
    NetDeposits = total - fee
End Function
```

Use a single-sheet A1 rectangle, fixed name or table column with up to 1,024 numeric cells. Each cell counts toward the chain’s 2,048 operations. Blank, text, Boolean and date-formatted inputs are unsupported in these rectangles. The function receives a snapshot in row order and can read `.Count`, `.Rows.Count`, `.Columns.Count` and `.Cells(row, column).Value2` using one-based Long indices. A single cell also supports `.Value` and `.Value2`. Both properties read the raw number, including in currency-formatted cells. Use `CCur(cell.Value2)` to round an amount to four decimal places. Whole numbers within the signed 32-bit range are Longs, so Long arithmetic can overflow. Other values are Doubles.

The range cannot be modified, passed to another procedure or used to access the rest of the workbook. Deploy the viewer and worker together.

**Handling a failed calculation.** A procedure can recover from selected runtime errors. This example stores the error number if the division fails. No sheet write happens until the procedure handles the failure or computes the result.

```vb
Sub UnitPrice()
    Dim price As Double
    On Error GoTo Failed
    price = Range("A2").Value2 / Range("B2").Value2
    Range("C2").Value2 = price
    Exit Sub
Failed:
    Range("C2").Value2 = Err.Number
End Sub
```

Use `On Error Resume Next` for an assignment or call, then check `Err.Number` immediately. `Err.Clear` clears the error and `On Error GoTo 0` disables the local handler. A handler can use `Resume`, `Resume Next` or `Resume label`. Labels must stand alone outside nested blocks. The names `Err` and `Resume` are reserved.

The [recovery rules](validation/vba-native/2026-12-28/V12.md) cover overflow (6), array access (9), division by zero (11) and selected worksheet failures (1004). Recovery keeps earlier completed edits within the current run. A failed run discards all its edits and messages. Protection, limits and unsupported operations always stop execution.

**Integer arithmetic and conversions.** You can declare local variables, array elements, parameters and function results `As Integer` (−32768 to 32767). Small whole-number literals, Integer variables and `CInt` results retain their 16-bit limit through unary signs, `Abs`, `Int`, `Fix`, addition, subtraction and multiplication. Each intermediate result must fit. For example, [Microsoft’s overflow example](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/overflow-error-6) fails at `2000 * 365` even when assigned to a Long. Use `CLng(2000) * 365` to compute 730000. The `&` Long suffix remains unsupported.

Use [`CInt` or `CLng`](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions) for numeric inputs. Both round to the nearest whole number, with ties to even, then check the signed 16-bit or 32-bit range. For example, `CInt(2.5)` gives 2, `CLng(3.5@)` gives 4 and `CInt(32767.5)` overflows. Assignments, function results and `ByVal` parameters follow the same rule, including arguments from worksheet cells. Text, Boolean, Date and Empty do not convert to integers. `ByRef` requires the exact declared type.

For explicit conversions in both procedures and formula functions, these [VBA functions](https://learn.microsoft.com/en-us/office/vba/language/concepts/getting-started/type-conversion-functions) accept a limited set of inputs. Their names are reserved.

| Function | Accepted inputs | Example |
| --- | --- | --- |
| `CDbl` | Numeric values and Booleans. True becomes −1. Currency must round-trip through Double. | `CDbl(2000000000) * 3` gives 6000000000. |
| `CBool` | Booleans and numeric values. Only zero is false. | `CBool(-0.0001@)` gives True. |
| `CStr` | Strings, Empty, Booleans and whole numbers within Long bounds. Empty becomes an empty string. | `"INV-" & CStr(12)` gives `INV-12`. |

Dates, parsing strings as numbers or Booleans, and formatting fractional values as text are unsupported. An omitted Optional argument must still be checked with `IsMissing`.

Use whole-number operands for loop bounds, steps, array subscripts and cell indices. These positions reject Double and Currency inputs. An Integer loop counter can overflow on the final `Next` after 32767. Use Long for large loops.

Block `Select Case` evaluates its selector once. It accepts Integer, Long, Double, Currency, Date, Boolean or binary text comparisons. Each `Case` can list literals separated by commas. Numeric tests also accept signed values, inclusive ranges such as `10 To 19`, and comparisons such as `Is >= 20`. The first match wins. A final `Case Else` is optional. Without a match or fallback, execution continues after `End Select`. Each block requires at least one ordinary clause. Date tests accept single dates, comparisons and inclusive date ranges. Mixed text, Boolean, date and numeric tests, computed test expressions and implicit conversions are unsupported. Long values can widen to Double or Currency. Every branch is checked for prohibited operations, including branches the selector skips.

For invoice dates, use whole Gregorian days from year 0100 through 9999. This direct worksheet function clips the due date to the last day of a shorter month. For example, an invoice dated January 31, 2024 is due February 29.

```vb
Function DueDate(ByVal issued As Date) As Date
    DueDate = DateAdd("m", 1, issued)
End Function
```

Use literals such as `#1/31/2024#` (month/day/four-digit year) or `DateSerial(year, month, day)` with Long arguments. Month and day can roll into another year. Use `Year`, `Month`, `Day` and `Weekday` (Sunday is 1). Add or subtract Long days, or subtract two dates for elapsed days as a `Double`. For a `Long` result, use `DateDiff("d", startDay, endDay)`. `DateAdd` shifts a date by a Long count. `DateDiff` counts crossed boundaries. Both accept days (`d` or `y`), months (`m`), quarters (`q`) and years (`yyyy`). Times, clock access, two-digit years and text conversion are unsupported. The worker reserves the date function names and `Date`, `Time`, `Now` and `Timer`. Use other names for variables and procedures.

The macro view accepts built-in date formats 14–17 and simple year, month and day patterns such as `yyyy-mm-dd`. A time format, an unsupported date pattern or a date as the default cell format disables actions across the workbook. The macro check also requires the workbook XML part to fit within 1 MiB.

On a supported date-formatted cell, `.Value` reads a numeric value as a Date and `.Value2` returns the raw Excel serial. Declare a worksheet function parameter as `ByVal issued As Date` to receive a date. Variant and numeric parameters receive the serial. Date inputs and results use the workbook's 1900 or 1904 date system. Existing cell formats stay in place. A General cell shows the serial. The 1900 system excludes serial 60 (the fictitious February 29) and starts at 1. The 1904 system starts at 0. Inside VBA, numeric `CDate` uses whole days from December 30, 1899 regardless of the workbook. Deploy the viewer and worker together. Mismatched protocol versions cancel the action.

In a procedure, `.Value` reads numeric cells with recognized currency formats as four-place Currency amounts. Use [`.Value2`](https://learn.microsoft.com/en-us/office/vba/api/excel.range.value2) to keep the underlying number. This applies to scalar reads, arrays and direct range copies. The [format rules and limits](validation/vba-native/2026-12-28/V10.md) cover selected built-in and custom formats. Formula function arguments still use raw worksheet numbers.

For invoice buttons and fee functions, use `As Currency` for locals, parameters and results. The worker stores signed 64-bit amounts with four decimal places. Use literals such as `19.95@` for exact decimal input. For example, `Round(CCur(Range("A2").Value) * 0.075@, 2)` calculates tax from a numeric worksheet cell. Numeric assignment and `CCur` round the binary input to four places. Multiplication rounds the product to four places. VBA `Round` accepts zero to four places and defaults to zero. Each rounds ties to even.

Currency supports signs, `Abs`, addition, subtraction, multiplication and comparisons with Currency or Long. Convert worksheet numbers explicitly before arithmetic. Every Case literal must be compatible with the selector, even after an earlier match. Mixed Double arithmetic, division and conversion from text are unsupported. Currency can be assigned to Double if the value round-trips to four decimal places. Overflow or loss of a ten-thousandth when exporting a result to a worksheet number cancels all changes from that run.

Use `As Variant` for a local, a parameter or a function result that can hold different scalar types. A Variant starts as `Empty`. Use `IsEmpty(value)` to check it or assign `Empty` to reset it. An Empty worksheet function result is refused. Assigning Empty to a cell clears it in the view.

Local helpers and direct worksheet functions can omit trailing arguments. For example, `Function Fee(ByVal amount As Currency, Optional ByVal rate As Variant) As Currency` can use `IsMissing(rate)` to distinguish an omitted rate from an explicit zero. Check for omission before reading the parameter. A literal default such as `Optional ByVal count As Long = 2` supplies a value when omitted. All optional parameters except Variant require defaults. Named arguments, argument gaps, implicit types, Optional ByRef, ParamArray, array parameters, objects and Null are unsupported. Public Sub entry points still take no arguments. Names such as `Empty`, `IsEmpty`, `IsMissing`, `CInt`, `CLng`, `CCur` and `Round` are reserved.

Local helpers can update a caller’s scalar variables through required `ByRef` parameters. For example, a payment button can use `Call ApplyCap(balance, paid, cap)` to update both `balance` and `paid`. In a helper declaration, `amount As Currency` defaults to `ByRef amount As Currency`. Use `ByVal` for a private copy. Passing a variable twice shares one value, and forwarding it to another helper preserves that link.

Use a bare local or parameter of the exact declared type for each reference. Use `Call` for a Sub with reference parameters. Cells, function results, expressions, parenthesized variables and missing arguments cannot be references. Worksheet function entry parameters must explicitly use `ByVal`. Those functions can call pure helpers with references to their own local variables.

To transform a rectangular batch, read multiple cells into a dynamic `Variant` array. Both dimensions start at 1. This button copies prices and calculates line totals in the adjacent columns.

```vb
Sub ScaleRows()
    Dim data() As Variant
    Dim r As Long
    data = Range("A2:B4").Value2
    For r = 1 To UBound(data, 1)
        data(r, 2) = data(r, 1) * data(r, 2)
    Next r
    Range("C2:D4").Value2 = data
End Sub
```

Use `.Value` for supported date cells or `.Value2` for their numeric serials. You can also declare `Dim data As Variant` in the example above. When a local Variant receives a range's `.Value` or `.Value2` and the procedure indexes it, checks its bounds or uses it as a `For Each` source, the worker treats it as a two-dimensional array throughout that procedure. This includes branches that never run. You can reload it from another rectangle. Use `Dim data() As Variant` if you only copy a rectangle through the variable or need `ReDim` or `Erase`. A single-cell read is a scalar and cannot replace an array.

Writes accept two-dimensional fixed or dynamic Variant arrays. Direct copies such as `Range("B2:C4").Value = Range("A2:B4").Value` read the original source cells before overwriting them, even where the rectangles overlap. Use `.Value2` on the source to copy raw numbers. A single value still fills the destination.

Array and rectangle writes require an exact shape match. OfficeView refuses truncation or padding. A transfer can read up to 4,096 cells within the array budget. All writes share the limit of 1,000 distinct cells per run. A protected cell, unsupported value or limit failure cancels the entire action. Dependent formulas can remain stale.

Use a local `Collection` when a procedure or direct worksheet function needs an ordered list of scalar values. This function removes a cancelled charge by key, then totals the remaining charges.

```vb
Function NetCharges(ByVal amount As Currency, ByVal fee As Currency) As Currency
    Dim charges As New Collection
    Dim entry As Variant
    charges.Add amount, "base"
    charges.Add 10@, "cancelled"
    Call charges.Add(fee, "service")
    charges.Remove "cancelled"
    For Each entry In charges
        NetCharges = NetCharges + entry
    Next entry
End Function
```

Read `charges.Count` without parentheses. Read an item with `charges.Item("base")` or `charges(1)`. Positions start at 1 and close up after removal. Keys are optional and unique, with ASCII letters, digits, underscores and hyphens. Start with a letter and use at most 64 characters. Lookup ignores ASCII case. Duplicate keys, missing keys and invalid positions cancel the action.

You can also declare `Dim charges As Collection` and initialize it with `Set charges = New Collection`. Repeating that assignment starts an empty list. `Set charges = Nothing` releases the items. With `As New`, the next use starts empty again. Otherwise you must initialize the collection again. `New` and `Nothing` are reserved.

A collection holds up to 1,024 items, with 4,096 live items across calls. Key searches scan the list and count toward the work budget, so keyed lists may reach the step limit sooner. Each read or iteration copies the value. You can change the loop variable, but cannot change its source during traversal. Use a bare local receiver. Object aliases, collection arguments and results, nested collections, indexed writes, named arguments and insertion before or after another item are unsupported.

Use fixed local arrays for batch calculations and pricing tables. For example, `Dim cash(-1 To 1, 1 To 2) As Currency` holds three rows and two columns. Loop from `LBound(cash)` to `UBound(cash)` for rows and from `LBound(cash, 2)` to `UBound(cash, 2)` for columns. Read or write one element with `cash(i, j)`. Each procedure call starts with fresh elements. For array and cell assignments, the worker computes the value before it evaluates the destination indices. Use separate statements if a helper also changes an index.

For a fixed array, specify both bounds as signed Long literals for each dimension. For a variable batch size, declare a dynamic array with empty parentheses. Supply explicit lower and upper Long expressions when allocating it. For example, this function adds a handling fee to a batch.

```vb
Function BatchTotal(ByVal count As Long) As Currency
    Dim costs() As Currency
    Dim i As Long
    If count > 0 Then
        ReDim costs(1 To count)
        For i = 1 To count
            costs(i) = 2.50@
        Next i
    End If
    ReDim Preserve costs(1 To count + 1)
    costs(count + 1) = 10@
    For i = 1 To UBound(costs)
        BatchTotal = BatchTotal + costs(i)
    Next i
    Erase costs
End Function
```

Plain `ReDim` resets the elements and can change between one and two dimensions. `ReDim Preserve` can allocate the array initially. After that, it can change only the final upper bound. Growing adds default values. Shrinking discards the removed elements. `Erase` releases a dynamic array or restores a fixed array’s default values without changing its bounds.

Fixed and dynamic arrays share a limit of 4,096 live elements per procedure call and 8,192 across active calls. Arrays can hold Integer, Long, Double, Currency, Date, String, Boolean or Variant values. Use Long indices and dimension numbers. A reversed bound cancels the action. A bad subscript or access before allocation can raise error 9. You can pass one element by value. Array arguments, references to elements, implicit declarations and type changes are unsupported.

Use `For Each` with a local `Variant` to visit an allocated array in a confirmed procedure or formula function. For two dimensions the first index advances fastest. The loop copies each element. You can change the copy. Writing, resizing or erasing the array during traversal is unsupported.

In a confirmed procedure, `With` evaluates its worksheet or range once. A leading dot refers to the innermost `With`. Declare a local `Range` to visit up to 4,096 cells in a rectangle, left to right and then down. Use the iterator only inside the loop. For example, this button procedure totals three numeric deposits and changes C2 in the current view.

```vb
Sub DepositTotal()
    Dim cell As Range
    Dim total As Currency
    With Worksheets("Data")
        For Each cell In .Range("A2:A4")
            total = total + CCur(cell.Value2)
        Next cell
        .Range("C2").Value2 = total
    End With
End Sub
```

To qualify a sheet in the workbook you opened, use `ThisWorkbook.Worksheets("Orders")` or a one-based literal index such as `ThisWorkbook.Worksheets(1)`. The qualifier uses the same local snapshot, permissions and write limits as `Worksheets`. It cannot select another workbook or expose file paths. Dynamic sheet selectors and `ActiveWorkbook` are unsupported. Procedure projects reserve the name `ThisWorkbook`.

```vb
Sub ReportTotal()
    ThisWorkbook.Worksheets("Report").Range("B1").Value2 = WorksheetFunction.Sum(ThisWorkbook.Worksheets("Orders").Range("A2:A11"))
End Sub
```

**Review the active cell and selection.** Select a rectangle on an unsorted, unfiltered sheet, then choose a procedure. Check the active cell and range shown above **Run once**. The active cell is the viewer's current focus, which can be at either end of the range. Changing the selection cancels the review or a running request.

```vb
Sub InspectCells()
    Range("C2").Value2 = ActiveCell.Value2
    Range("D2").Value2 = WorksheetFunction.Sum(Selection)
End Sub
```

For example, move from A2 to B2 with Shift+Right. If A2 contains 4 and B2 contains 6, check that the review shows B2 and A2:B2. The example writes 6 to C2 and 10 to D2. Both addresses are fixed for that run. Other explicit ranges in a procedure may still read or edit cells outside the selection.

`ActiveCell` and `Selection` require one rectangular selection of up to 4,096 cells in source order. Multiple areas and whole-row or whole-column gestures are unsupported. The worker refuses to use either name when the review shows no selection. Procedures reserve both names. A macro cannot move the cursor. Deploy the viewer and worker together because older workers reject requests carrying selection coordinates.

Supported receivers include `ActiveSheet`, literal `Worksheets` selectors, `Range`, `Cells` and the current range iterator. Use explicit members such as `.Value2`, `.ClearContents` and `.Rows.Count`. Unqualified `Range` and `Cells` still use the active sheet. Worksheet functions and their helpers cannot access worksheet objects.

OfficeView reads VBA source only. Desktop Office can behave differently. No OS or other application automation, external files or network, ActiveX, event handlers, Excel 4.0 macros or server execution. Word and PowerPoint support source inspection only. The Chrome checks in `bun run test:macros` use synthetic workbooks. Native Office parity has not been established.

The [V8 sandbox review](validation/vba-native/2026-12-28/V8.md) covers Chrome, including cancellation after worker startup, malformed replies and the worker response policy. Verify the separate worker asset and its headers in each deployment.

## Charts

Charts in Word, PowerPoint and Excel files are drawn by one chart engine, loaded lazily the first time a
document contains a chart (it is not part of the main bundle). The engine reads the chart part (classic
DrawingML `c:` charts and Office 2016+ ChartEx `cx:` charts), takes the data from the chart's saved values, the
worksheet (Excel) or the embedded workbook (Word, PowerPoint), and paints it on the page canvas. Dark mode never
changes chart pixels: a chart is part of the white paper.

### Drawn natively

Classic DrawingML families (the 3-D variants are drawn flat):

| Family | Office elements |
| --- | --- |
| `bar` | `barChart`, `bar3DChart` (column and bar; clustered, stacked, 100% stacked) |
| `line` | `lineChart`, `line3DChart` |
| `area` | `areaChart`, `area3DChart` |
| `pie` | `pieChart`, `pie3DChart` |
| `doughnut` | `doughnutChart` |
| `ofPie` | `ofPieChart` (pie of pie, bar of pie) |
| `scatter` | `scatterChart` |
| `bubble` | `bubbleChart` |
| `radar` | `radarChart` (marker, line and filled) |
| `contour` | `surfaceChart` (2-D contour and wireframe contour) |
| `stock` | `stockChart` (high-low-close, open-high-low-close, with or without volume) |

Office 2016+ ChartEx families:

| Family | Office layout |
| --- | --- |
| `waterfall` | `waterfall` |
| `funnel` | `funnel` |
| `treemap` | `treemap` |
| `sunburst` | `sunburst` |
| `histogram` | `clusteredColumn` with binning |
| `pareto` | `clusteredColumn` with a `paretoLine` series |
| `boxWhisker` | `boxWhisker` |

Chart elements: value, category, date and logarithmic axes (crossings, display units, reversed order, secondary
axes); number formats; data labels; markers, lines, fills and gradients; smoothed lines; trendlines (linear,
exponential, logarithmic, polynomial, power, moving average, with forecasts); error bars (fixed, percentage,
standard deviation, standard error, custom); titles with rich text, legends and multi-level category labels;
chart style and colour parts; and user shapes drawn over the chart.

### Shown another way

- `surface3DChart` (3-D surface): a placeholder card that names the chart and says why it is not drawn.
- Region map: always its fallback picture, or a card when the file has none.
- A chart inside `mc:AlternateContent` that the engine cannot draw when the document is read (an unsupported chart,
  unreadable data, a parse-time memory refusal) keeps the file's own fallback picture; a card is shown then only when
  no picture is available. A chart never becomes silent blank space.
- One limit: a chart drawn natively whose later drawing is refused for memory (a layout or paint refused while the
  page is painted) is shown as a card, even when the file had a fallback picture, because that picture was set aside
  when the chart was selected.

### Limits

| Item | Limit | When exceeded |
| --- | --- | --- |
| Series / points drawn | 64 per chart / 4,096 per series | The rest is not drawn; the chart is marked truncated (its accessible description says so) |
| Analytic inputs (trendlines, error-bar statistics, histogram, Pareto, box & whisker, treemap and sunburst) | 65,536 points per series | The trendline or error bar is dropped, or the chart refused; never computed from a prefix |
| Labels | 255 characters each; 4 MiB per chart | Cut or dropped, and diagnosed |
| Chart part | 8 MiB desktop / 4 MiB mobile | The fallback picture, else a card |
| Embedded workbook (Word, PowerPoint) | 8 MiB desktop / 4 MiB mobile inflated | The chart is refused: card |
| Chart memory per document | 64 MiB desktop / 32 MiB mobile | Later charts become cards |
| Drawing work | 262,144 path segments per chart | Later series are omitted, with a diagnostic |

External workbook links are never fetched: a chart that needs data from another workbook draws from its saved
values, or reads blank (Excel) or shows a card (Word, PowerPoint) when it has none.

Compatibility evidence, including which behaviours are still unverified against Office, is tracked in
[`docs/validation/chart-compat.md`](docs/validation/chart-compat.md).

## Sparklines

Excel sparklines (the `x14:sparklineGroups` extension that Excel 2010+, LibreOffice and XlsxWriter write) are drawn
inside their host cells: in the page viewer, in print and PNG/PDF export, in the interactive viewer, and in large
workbooks opened through the viewer worker, where the worker resolves the data and the sparklines appear once it
arrives. The painter is a lazy chunk, loaded only when a workbook has sparklines. A sparkline reads the same cell
values the grid shows, so it never disagrees with the numbers beside it.

### Drawn

- **Types:** line, column and win/loss.
- **Points:** markers (line), and high, low, first, last and negative points, each in its own colour. Every tied high
  or low point is coloured; low beats high, and both beat first and last.
- **Line and axis:** line weight; with "show axis" on, line and column draw the zero axis when the scale spans zero,
  and win/loss draws its middle divider.
- **Vertical scale:** individual, shared across the group, or custom, set for minimum and maximum separately. Values
  outside a custom range are clipped, not dropped.
- **Empty cells:** gap, zero, or connected. `#N/A` is bridged; text counts as 0 and TRUE as 1, as in Excel.
- **Hidden data:** rows and columns hidden by hand or by an autofilter are skipped, and the remaining points re-spaced,
  unless "show hidden data" is set.
- **Date axis:** one slot per day across the date range, points in date order, first and last being the earliest and
  latest dates. Timestamps share their day's slot, in time order. A date axis with no date range draws nothing, as in
  Excel.
- **Right-to-left:** the plot is mirrored; first and last keep data order, so first is drawn at the right.
- **Data shape:** row or column ranges, data on another sheet, and merged host cells (the plot spans the merge).
- **Colours:** RGB, theme with tint, and indexed. A missing series colour is black; any other missing colour leaves
  that element undrawn, as Excel does.

Hosts that call the low-level `renderSheet` directly must first `await preloadSparklines()`. Without it the sheet paints
without sparklines and a `sparkline-painter-unavailable` diagnostic is added to `sheet.diagnostics`. `getPaintables`,
and so `<OfficeDoc>`, loads the painter itself.

### Not drawn

Each case below leaves the cell empty with a `sparkline-*` diagnostic (on the sheet's `diagnostics`, except worker read
failures, which stay on the worker viewer's sparkline entry); a sparkline is never drawn from data it could not resolve:

- data in another workbook, a defined name, a missing sheet, a two-dimensional or multi-area range;
- a host that is not a single cell, or an unknown sparkline type;
- past the resource caps: groups beyond 1,024 per sheet and sparklines beyond 16,384 per group are dropped, and a
  sparkline over 16,384 points is not drawn; the sparkline that would pass 1,048,576 points per sheet is dropped,
  and a group-scaled group containing it is dropped whole (other members of an individual or custom group still draw);
- in the interactive viewer, a sparkline (or any member of a group-scaled group) whose data rows are hidden by the
  viewer's own filter (`sparkline-filter-hidden`);
- on a worker-backed workbook, a sheet whose sparkline data could not be read (`sparkline-data-unavailable`).

In the interactive viewer at coarse zoom, where a host cell is too small for detail, sparklines are skipped like other
cell detail. Creating,
editing or selecting sparklines, tooltips, and sparklines outside a worksheet are out of scope.

### Validation and limits

The reference suite was checked by pixel comparison against Excel for Mac 16.114: reference workbooks are captured from
Excel's on-screen rendering and compared with the viewer's, cell by cell. 51 of the 52 comparisons pass within an
anti-aliasing tolerance, including a workbook written by XlsxWriter, and the worker path renders pixel-identically to
the resident one. Still unverified, or known to differ:

- Host-cell text over a sparkline: unverified, because the static renderer's fallback font differs from Excel's.
- A `negative` colour on a line sparkline draws no marker; Excel's behaviour there was not captured.
- An `auto` colour (non-conforming in sparklines) is treated as missing: black for the series, undrawn otherwise.
  Excel's behaviour was not captured.
- The axis when the scale's minimum or maximum is exactly 0, and the axis on an all-positive column sparkline.
- On a date axis: identical timestamps, hidden first or last dates, and "show hidden data" with filtered date rows.
- Column-oriented data ranges and quoted sheet names are unit-tested only, with no Excel capture.
- A near-flat line on a shared group scale sits 0.3–0.9 px lower than Excel's, and on 2.25-point lines some vertices
  sit about 1 px lower.
- Whether Excel's plot insets scale with sheet zoom cannot be measured from its captures, and no LibreOffice-written
  workbook has been tested yet.

The measurements, cases and scope record are in
[`docs/validation/xlsx-sparklines.md`](docs/validation/xlsx-sparklines.md).

## Tables

Excel tables (ListObjects) and pivot tables are drawn in their table styles. Slicers and timelines are drawn too. All
of this appears in the page viewer, in print and PNG/PDF export, in the interactive viewer, and in large workbooks
opened through the viewer worker. The style engine and the pivot code are lazy chunks, loaded only when a workbook
has a styled table, a pivot, a slicer or a timeline.

- **Table styles:**
  - the 60 built-in styles (Light 1–21, Medium 1–28, Dark 1–11) and custom `tableStyles`;
  - the header and totals rows, the first and last column, and row and column stripes, per the table's flags.

  A cell's own fill, font and borders draw over the style, as Excel layers them. A filled table cell hides its
  gridlines, as in Excel.
- **Pivot tables** open as saved: their cells are the ones in the file. In the interactive viewer you can change them
  (see [Changing pivot tables](#changing-pivot-tables)); the pivot is then recomputed from the data saved with it. Drawn:
  - the 84 built-in pivot styles and custom styles, with the style flags and the pivot's `formats` overrides;
  - compact, outline and tabular forms, with the compact indent;
  - no gridlines inside the pivot.

  Buttons follow the view. The interactive viewer draws what Excel shows on screen: the ± buttons and the field and
  page-field dropdowns. Page mode and export draw what Excel prints: no dropdowns, and ± only when "print expand/collapse
  buttons" is set.

  A pivot whose saved layout cannot be read shows its saved cells with their own formatting, and adds a diagnostic.
- **Slicers and timelines** are drawn in their anchors, per slicer or timeline style:
  - slicers: item states (selected, unselected, no data), columns and the scroll position;
  - timelines: the level, the selected periods and the scrollbar.
- **Pivot charts** are drawn from the chart's saved data. Like Excel for Mac, the viewer draws no PivotChart field
  buttons.

Hosts that call the low-level `renderSheet` directly must first `await preloadTableStyles()`. Without it, table and
pivot cells paint with their stored formatting only, and a `table-style-engine-unavailable` diagnostic is added to
`sheet.diagnostics`. `getPaintables`, and so `<OfficeDoc>`, loads the styles itself.

### Changing pivot tables

In the interactive viewer (`interactiveSheets`), pivot tables, slicers and timelines respond to the mouse and the
keyboard. Nothing is written back to the file.

- **Buttons and menus.** The ± buttons expand and collapse an item, a whole field or everything. The field dropdowns
  choose items; set a label, value, date or top-10 filter; clear filters; and sort by label or by value. The
  report-filter (page) dropdown picks an item. **Reset to saved view** goes back to the file's layout.
- **Keyboard.** The grid stays one Tab stop. On a cell with a pivot control, Alt+↓ opens its menu, and Alt+→ / Alt+←
  expand or collapse its item. The cell's description names the control and its key.
- **Field list** (**Pivot fields** in the toolbar opens the PivotTable Fields panel). Add, remove and move fields between Filters, Columns, Rows and Values, by
  checkbox or drag and drop, with search and A–Z sort. It docks beside the grid on desktop and opens as a bottom sheet
  on touch and narrow screens.
- **Value field settings.** Pick the summary function (Sum, Count, Average, Max, Min, Product, Count Numbers, StdDev,
  StdDevp, Var, Varp), a "Show Values As" calculation, a number format preset and a custom name.
- **Grouping.** Group a date field by seconds up to years (including N-day groups and multi-level groups such as
  Years › Quarters › Months), group a number field by start, end and interval, regroup, and ungroup.
- **Slicers and timelines.** Click a slicer item to select it, or clear the slicer. Pick a timeline range or level, or
  clear it. The pivots they filter update.

The result is meant to be Excel's: linked pivot
charts redrawn, columns autofitted unless you resized them. Cell references into the pivot and `GETPIVOTDATA` formulas
recompute, and so do the charts on those cells. A formula that cannot be recomputed keeps its value, gets a corner mark,
and the sheet says it may be out of date. Large workbooks opened through the viewer worker change their pivots in the
worker, but do not recompute formulas; they say so instead. Print shows a changed pivot as saved.

Only pivots whose saved cells the viewer can reproduce exactly from the saved data become interactive. Others stay as
saved and say why. Captions such as "Sum of Sales" or "Column Labels" are written as Excel writes them in the
workbook's language: from Excel's measured Traditional Chinese captions, or otherwise from the captions the file
itself saved. A change that needs a caption the file never saved is refused: for example, moving the first field to
Columns in an English pivot that has no column field. A change Excel was not measured on is refused with a message rather than guessed: for example a
change that would cover a merged cell or a spill range, variance or standard deviation with subtotals, grouping on the
Filters area, a new custom number format, or a change over the memory limit. A change that would grow a pivot over
other cells shows one `#SPILL!` cell, as Excel 16.114 does. Sheet sort refuses on a range that touches a pivot, and
sheet filter on a range inside one. Not available yet: multi-select and modifier gestures on slicers, table slicers,
slicers that drive several pivots, and dragging or scrolling a timeline.

### Validation and limits

The reference suite was checked by pixel comparison against Excel for Mac 16.114 at 1 px per point. It covers every
built-in table and pivot style, the table flags, the pivot layouts and options, every slicer and timeline style, and
two window screenshots with the dropdowns. Each reference is captured from Excel's own rendering and compared with
the interactive viewer at 75 %. Cell text is masked, because Excel draws Calibri and the viewer its own font stack.
237 of the 239 comparisons pass within an anti-aliasing tolerance.

Pivot changes are checked against workbooks saved by Excel for Mac 16.114 after the same change: 57 expand, collapse,
filter, sort, page-field, chart, autofit, `GETPIVOTDATA` and refresh cases, and 46 field list, value settings and
grouping cases. All match Excel's saved layout. The recompute engine was checked on 126 Excel-saved cases; 120 match
cell for cell and the other 6 are refused with a named reason.

Still unverified, or known to differ:

- A workbook without a theme part: Excel draws its current default theme, and the viewer its fallback colours.
- Slicer and timeline header icons (multi-select, clear filter) are not drawn.
- Timeline period spacing and bar shading are approximate: Excel spaces periods by calendar length and shades the bar
  with a gradient. Timeline labels follow `locale`, as Excel's follow its UI language; without one they
  follow the workbook, in Traditional Chinese or else English.
- Double borders, such as some styles' grand-total line, blur at zooms below 100 %.
- PivotChart field buttons, as drawn by Excel for Windows, are not drawn.
- Gridlines under a plain cell fill outside tables and pivots still show; Excel hides them.

Measurements and the per-case results are in [`docs/validation/xlsx-pivots.md`](docs/validation/xlsx-pivots.md).

## Conditional formatting

Excel conditional formatting is drawn in the page viewer, in print and PNG/PDF export, in the interactive viewer and
in large workbooks opened through the viewer worker. It is view-only: nothing is written to the file. The code is a
lazy chunk, loaded only for workbooks that have rules.

### Drawn

- **Highlight rules** with their formats (fill, font, borders, number format): cell value comparisons, text that
  contains, begins or ends with a value, blanks and errors, dates occurring (today, last 7 days, this month, …),
  top/bottom N and N%, above/below average (with standard deviations), and duplicate or unique values.
- **"Use a formula" rules**, evaluated per cell by a bounded formula evaluator: relative and absolute references,
  references to other sheets, and the logical, information, text, math, aggregate, conditional-aggregate, date and
  `TODAY()` functions.
- **Colour scales** with two or three colours and min, max, number, percent, percentile or formula thresholds.
- **Data bars**: solid and gradient fills, borders, negative bars with the axis, left-to-right and right-to-left.
- **Icon sets**: the built-in families, custom icon lists, reversed order and every threshold type. The icons are
  original vector drawings, not Microsoft artwork.
- Rule priority and "Stop if true", and rules layered over table and pivot styles.

Screen readers hear the result: "Data bar, 40% of range", "Icon 2 of 3", or the cell's position in a colour scale.

### Withheld, and why

A rule is drawn only where it was checked against Excel's own rendering (Excel for Mac 16.114 and 16.115). Where
Excel's behaviour was not measured, or was measured and not yet explained, the cell keeps its base formatting and
is announced as "Conditional formatting unavailable". Nothing is guessed. Examples:

- colour scales over hidden rows, merged cells, whole columns or overlapping scales, and some formula-bounded colour
  scale cells at a rounding boundary;
- data bars with percent bounds, values beyond their bounds, or a single value;
- icon sets in the star, rating and flag families, and icons on rows whose font or height was not measured, including
  rows where another rule changes the font (Excel's "light red fill with dark red text" preset does);
- formula rules whose result is text or a range, and formula thresholds that are text, empty or an error;
- rules that read today's date, once the workbook has stayed open past local midnight: those cells are withheld
  until the document is reloaded.

Hosts that call the low-level `renderSheet` directly get no conditional formatting; `getPaintables`, and so
`<OfficeDoc>`, prepares it.

The cases, the measurements and the full list of what is drawn and withheld are in
[`docs/validation/xlsx-cf.md`](docs/validation/xlsx-cf.md).

## Selecting and copying

In page mode, drag across text to select it; double-click selects a word, triple-click a line, and
`Escape` clears. Copy with `Cmd/Ctrl+C`, or use the toolbar's **Copy selection**
button (in the "More" menu on touch and narrow panes), which is useful on touch, where
there is no keyboard shortcut. Selection and search
hit-testing both run off the same text index, so they work identically for Word,
Excel and PowerPoint. Copying uses the async Clipboard API and falls back to a hidden
textarea; if the browser blocks both, the button says so instead of pretending.

A selection may span pages: drag past the bottom of one page and it continues on the
next, with each page painting only its own part of the range.

## Not implemented

Text layout uses browser `measureText`, so line breaks can differ slightly from
Word's exact metrics; Word documents can opt in to
[HarfBuzz shaping](#text-shaping-harfbuzz) in fonts the host supplies. Floating images are positioned from
their anchor but do not yet reflow surrounding text around them (wrap modes are
parsed and preserved, not applied), and triple-click selects the visual line
rather than the source paragraph.

RTF support stops short of the format's long tail: vector metafiles
(`\emfblip`, `\wmetafile`), drawing shapes, fields, embedded objects and nested
tables are skipped rather than drawn. RTF is also the one supported format with
no real-file corpus yet — the coverage above rests on hand-written fixtures that
imitate Word's output shape, not on `.rtf` files pulled from a real corpus.

## Development

```bash
bun run dev     # browser demo at http://localhost:5173 (file picker + generated samples)
bun run test    # Vitest: jsdom + `canvas` for real 2D rendering, pixel-sampled assertions
bun run build   # type-check + lib build
```

### Website

The project site (`site/`) is a small multi-page Vite app that renders the
library from `src/`. Its sample documents are generated by
`scripts/build-site-samples.ts`, so the repo vendors no third-party files.

```bash
bun run site:dev        # http://localhost:5174/officeview/
bun run site:build      # site-dist/
bun run site:typecheck
```

`.github/workflows/pages.yml` builds it on pull requests that touch it and
deploys it to GitHub Pages on every push to `main`.

### Continuous integration

`.github/workflows/ci.yml` runs on every push and pull request, on Bun 1.4.5: the
typecheck (library and stream server), the build, the corpus report, the test
suite in shards, the stream server's tests (they need `ffmpeg`) and a slideshow
browser smoke test in Chromium. It fetches the corpus *before*
testing so the real-file regressions are enforced, and excludes the pixel-golden
suites from the CI run: those goldens are recorded on one machine and font
rasterization differs on a Linux runner. Run `bun scripts/golden-corpus.ts compare`
locally instead.

### Real-file corpus

Layout is checked against 30 real-world documents from Apache POI, python-docx and
python-pptx, fetched on demand rather than vendored:

```bash
bun scripts/fetch-corpus.ts    # download + verify (pinned to upstream commits)
bun scripts/corpus-report.ts   # every corpus file through the real pipeline
```

The corpus is where most renderer bugs have surfaced — SDT-wrapped table rows,
table-only documents, tables with no `tblGrid`, PPTX placeholder geometry, and
spreadsheets declaring thousands of columns.

### Golden images

Two golden suites guard rendering. Both write `actual` and red-mask `diff` PNGs to
`/tmp/officeview-diff/` on mismatch:

```bash
bun scripts/golden.ts record <file.docx> --name my-doc        # synthetic fixtures
bun scripts/golden.ts compare <file.docx> --name my-doc

bun scripts/golden-corpus.ts record                          # real corpus files
bun scripts/golden-corpus.ts compare
```

The slideshow corpus decks (`lo-*.pptx`) are covered by `tests/golden-appearance.test.ts` instead, with goldens in
`tests/goldens/appearance/` (run it with `OFFICEVIEW_STRICT_GOLDEN=1 bunx vitest run tests/golden-appearance.test.ts`;
delete a PNG to re-record it).

Goldens depend on the host's font rasterizer, so they are deterministic per machine.


## Scripts

| Script | Purpose |
| --- | --- |
| `bun run build` | Type-check + lib build to `dist/` (ESM) |
| `bun run dev` | Vite dev server with the browser demo |
| `bun run test` | Vitest suite (jsdom + `canvas` for real 2D rendering, pixel-sampled assertions) |
| `bun run scan:macros example.xlsm` | [Inspect local Office files](validation/vba-native/2026-12-31/V50.md) without running VBA. Reports source availability and static Excel binding diagnostics only. |
| `bun run test:macros:verify` | [Run the isolated worker and viewer checks together](validation/vba-native/2026-12-31/V41.md) and replay recorded Excel worksheet controls. Add [`--expanded`](validation/vba-native/2026-12-31/V47.md) for 300 synthetic workbooks across 50 button and 50 function workflows and [616 worksheet checks](validation/vba-native/2026-12-31/V48.md). Supply `--native owner-results.json` to check independent VBA results offline. |
| `bun run test:macros:native` | [Compare synthetic worker calculations with recorded Excel results](validation/vba-native/2026-12-27/REPORT.md). Fresh Excel capture requires `--excel`. |
| `bun run test:macros:business` | [Replay 514 Excel worksheet results for 198 viewer inputs](validation/vba-native/2026-12-28/V9.md). Use `--excel new.json` for a fresh macro-free capture. Native VBA validation remains separate. |
| `bun run test:macros:dashboard` | [Compare selected rows and dashboard results](validation/vba-native/2026-12-29/V23.md) with macro-free Excel AutoFilter controls. |
| `bun run test:macros:subtotals` | [Replay procedure subtotals](validation/vba-native/2026-12-28/V19.md) and [filtered formula results](validation/vba-native/2026-12-28/V20.md) against Excel worksheet controls. |
| `bun run test:macros:edges` | [Compare 37 worker cases with recorded Excel worksheet controls](validation/vba-native/2026-12-28/V18.md) for sorting, filtering, lookup, rounding and conversion. |
| `bun run test:macros:reference --manifest` | [V6 input manifest and offline comparison](validation/vba-native/2026-12-28/V6.md) for 198 button and function inputs. Missing native VBA evidence stays unverified. |
| `bun run test:macros:workflows plan.json` | [Compare independently registered business workflows](validation/vba-native/2026-12-31/V54.md) using offline observations. Missing results and refusals stay in the eligible count. |
| `bun run test:browser` | Playwright browser tests of the viewer |
| `bun run test:browser:stream` | Playwright tests of the stream viewer against the reference server |
| `bun run test:server` | The stream server's tests (`server/`) |
| `bun run typecheck:server` | Type-check the stream server |
| `bun run stream:demo` | Run the reference stream server in demo mode on the corpus |
| `bun run gates:core` | Check that `officeview/core` stays small and loads no parser or painter |
| `bun run site:dev` / `site:build` | The project website |
| `bun run lint` | `tsc --noEmit` |
| `bun scripts/golden.ts` | Record/compare golden renders of any office file |

## License

MIT
