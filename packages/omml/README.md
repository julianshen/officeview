# @officeview/omml

Office Math (OMML, the `m:oMath` / `m:oMathPara` markup in `.docx`, `.pptx` and `.xlsx` files) parsed, laid out with
the font's OpenType MATH table, and drawn onto any 2D canvas. It has no dependencies and needs no DOM or Node APIs or
type definitions, so it runs the same in browsers, Web Workers (with `OffscreenCanvas`), Node and Bun. The STIX Two
Math font ships with it as a separate entry point.

## Install

```sh
npm install @officeview/omml
```

ESM only; Node 18 or later.

## Quick start

`parse` the XML, `layout` the tree against a loaded math font, then `draw` each line.

```ts
import { draw, layout, loadFont, parse } from '@officeview/omml'
import { stixTwoMathUrl } from '@officeview/omml/stix-two-math'

// Browser or worker: fetch the bundled font.
const bytes = await (await fetch(stixTwoMathUrl().href)).arrayBuffer()
// Node: read it from disk instead.
//   import { readFile } from 'node:fs/promises'
//   const bytes = await readFile(new URL(stixTwoMathUrl().href))

const font = loadFont(bytes)
if ('refused' in font) throw new Error(`font: ${font.reason}: ${font.detail}`)

const tree = parse(xmlString) // an <m:oMath> or <m:oMathPara> element, as a string or a DOM-like node
if ('refused' in tree) throw new Error(`parse: ${tree.reason}: ${tree.detail}`)

const result = layout(tree, { font, fontSize: 32 }) // fontSize: the em size in your units (here canvas pixels)
if ('refused' in result) throw new Error(`layout: ${result.reason}: ${result.detail}`)

let baselineY = 0
for (const line of result.lines) {
  baselineY += line.ascent
  draw(ctx, line, line.x ?? 0, baselineY, { color: '#000' })
  baselineY += line.descent
}
```

`layout` returns `{ display, jc, lines }`: one `MathBox` per line (an `m:oMathPara` holds several equations, and a
display equation given a `width` may break across lines). Each box has `width`, `ascent` and `descent` in your units,
measured from the left end of its baseline with y pointing down. `ctx` is anything with the few path methods `draw`
uses (`MathCanvas`): a `CanvasRenderingContext2D`, an `OffscreenCanvasRenderingContext2D`, or node-canvas.

## API

| Export | What it does |
| --- | --- |
| `parse(input: string \| OmmlNodeLike)` | Reads an `m:oMath` or `m:oMathPara` (XML text, or a DOM-like node you already have) into a `MathTree`, or returns a `ParseRefusal`. |
| `layout(tree, options: LayoutOptions)` | Places every glyph and rule: `{ display, jc, lines: MathBox[] }`, or a `LayoutRefusal`. Options: `font`, `fontSize`, and optionally `display`, `settings`, `unitsPerPoint`, `width`, `parts`. |
| `draw(ctx: MathCanvas, box: MathBox, x, baselineY, { color? })` | Fills one laid-out line with plain path calls (no `Path2D`, no `fillText`). |
| `toLinearText(tree)` | The equation as linear text (for example `a/b`), for copy, search and accessibility. |
| `loadFont(bytes: Uint8Array \| ArrayBuffer)` | Reads an OpenType math font into a `MathFont`, or returns a `FontRefusal`. |
| `parseMathSettings(mathPr)` | Reads a document's `m:mathPr` node into `MathSettings` for `layout`'s `settings` option; missing or unreadable input gives `DEFAULT_MATH_SETTINGS`. |
| `OMML_LIMITS` | The hard limits `parse` enforces (nesting depth, node count, text length, matrix and equation-array sizes). |
| `LAYOUT_LIMITS` | The hard limits `layout` enforces (draw items, assembly parts, work units). |
| `stixTwoMathUrl()` (from `@officeview/omml/stix-two-math`) | The URL of the bundled STIX Two Math font file. |

The types (`MathTree`, `MathBox`, `MathLayout`, `LayoutOptions`, `MathCanvas`, the refusal types and more) are
exported from the main entry point.

## Refusals and limits

Bad input never throws. `parse`, `loadFont` and `layout` return a refusal object instead of a result:

```ts
{ refused: true, reason: string, detail: string }
```

Check for it with `'refused' in result`. `reason` is a short stable code (for example `xml-malformed`,
`no-math-table`, `missing-glyph` or `layout-too-large`) and `detail` a human-readable explanation. Input past a limit
in `OMML_LIMITS` or `LAYOUT_LIMITS` is refused the same way, so a hostile document costs bounded time and memory.
`parseMathSettings` falls back to the defaults rather than refusing, and `draw` skips a glyph whose outline the font
cannot give.

## Using another math font

`layout` works with an OpenType font that has a MATH table and name-keyed CFF outlines (Type 2 charstrings): load its
bytes with `loadFont` and pass the result as `font`. Anything else is refused with a reason:

- `outline-format`: TrueType (`glyf`) or CFF2 outlines, or a CFF charstring type other than 2;
- `cff-cid`: CID-keyed CFF (a `ROS`, `FDArray` or `FDSelect` in the Top DICT), common in CJK fonts;
- `font-collection`: a TrueType/OpenType collection (`.ttc`/`.otc`); load a single font from it instead;
- `no-math-table`: no `MATH` table;
- `missing-table`: no `CFF `, `head`, `hhea`, `hmtx`, `maxp` or `cmap` table;
- `font-too-large`: more than 32 MiB (33,554,432 bytes);
- `font-malformed`: anything that cannot be read (an unknown sfnt version, a table past the end of the file, bad
  metrics or CFF data).

The `GSUB` table is optional; when present, its `ssty` feature supplies script-size glyph variants. If you never
import `@officeview/omml/stix-two-math`, your bundle never references the bundled font file.

## Licence

The code is MIT (see `LICENSE`). The bundled STIX Two Math font (version 2.13 b171) is under the SIL Open Font
License 1.1; its licence text is in `fonts/OFL.txt` and its source and checksum in `fonts/PROVENANCE.json`.

## Size

| | Bytes |
| --- | --- |
| Package, unpacked (82 files) | 1,066,623 |
| STIX Two Math font | 838,652 |
| Everything else (code, types, docs) | 227,971 |
