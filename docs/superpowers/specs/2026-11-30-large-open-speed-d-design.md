# Faster large-sheet open, Part D (read the sheet XML once): design

Status: approved by the owner, 2026-11-30 ("Yes"; builder check done). The owner chose approach A. Follows Parts A, B and C (PRs #116, #117, #118, #119).

## Intent
After Part C, a protected (`visible-only`) open of the million-row fixture (`oneMillionSort`) takes 9.6 s on the host and 10.2 s through the pool in the Linux container. At CI speed (×2.3) that is about 22 s and 23.5 s against the unchanged 30 s open deadline. Part D widens that margin by removing the biggest remaining piece of repeated work. The sheet's XML is read twice:
1. The protection step (`projectPackage`, server/src/policy.ts) reads every XML part with its own reader, `readTree` (server/src/policy/tree.ts:58). For this sheet it removes nothing and ships the original bytes unchanged.
2. `parseXlsx` then reads the same bytes again through `pkg.xml()` → `parseXml` (src/core/xml.ts:297). This is the largest phase, about 4.8 s in the container: validate 0.8 s, parse 2.2 s and normalize 0.9 s on the macOS recon.

**Success (reported, not a merge gate):** about 2 s off the container `visible-only` open. Measure it as Parts B and C did.

## Approaches (the owner picked A)
- **A. Hand the strip's tree to the parser, converted (picked).** The parser gets the tree the strip already built, converted to its own format, instead of reading the bytes again. Estimated saving: about 3 s of checks and reading, minus roughly 1 s for the conversion, so about 2 s. The protection step is unchanged, so what a protected viewer can see cannot change. The risk is a parse difference, which tests can catch.
- **B. Let the strip skip building a tree for sheets it won't change** (a quick text scan). This saves more, about 3 s. It was rejected because it changes how the protection decision is made: a scan that misses a pattern leaks hidden content.
- **C. A streaming (SAX) reader for the parse.** Rejected as a larger rewrite, and it would still read the bytes twice.

## Goals
- **D1. A converter from the strip's tree to the parser's tree.** It takes a `Node` (tree.ts:2: ordered children, separate `#text`/`#cdata`/`#comment`/`?xml` nodes, raw prefixed names) and returns exactly what `parseXml` returns for the same text. That means the same `XmlNode` structure, plus the same entries in xml.ts's namespace WeakMaps (`namespaceMap`, `elementNamespaceMap`, `childNamespaceMap`, `namespaceChildrenMap`). It must handle every difference the recon found:
  - **Numeric references:** `&#65;` and `&#x42;` stay raw in the strip's tree, but parseXml decodes them, in text and in attribute values.
  - **Text:** mixed text is concatenated (`x<c/>y` gives `#text: "xy"`). CDATA merges into text. Comments and the `?xml` node are dropped.
  - **Text-only elements** become primitive strings.
  - **Names:** element and attribute prefixes are stripped and `xmlns*` attributes dropped. A same-name sibling collision after stripping is last-wins.
  - **Whitespace:** whitespace-only text is handled as parseXml handles it, including root-level text.
  - **BOM:** handled as parseXml handles it.
  - **Key order (my call, from the builder check):** the converted object's key insertion order must equal parseXml's, because downstream code iterates `Object.entries` and `elementChildren`. Fast-xml-parser groups same-name siblings at the position of their first occurrence. `toEqual` and `canonicalHash` both ignore key order, so the differential test needs an ordered-key walk.
  - **Raw text (my call):** parseXml picks its namespace-tracking mode from the raw string (the x14/excel URIs and `/\bRequires\s*=/`), including text inside comments and CDATA. The converter takes the decoded string the strip already holds, alongside the tree, and applies the same tests to it. If that string isn't available, it declines.

  **Decline, don't guess.** When the tree holds something the converter is not proven on, it returns nothing and the parser reads the bytes as today. Examples are a construct missing from the test inputs, or one the builder judges risky. A decline costs speed, never correctness.
- **D2. Seeding.** Scope (my call, from the builder check): xlsx only, and only parts that `parseXlsx` reads through `pkg.xml()`. Worksheets are the minimum. docx and pptx parts aren't seeded, and neither are parts read through `xmlOrdered()` (theme, drawings, VML, pivots): no one would consume those seeds. The projected package gets the converted tree for a part, so its first `xml(path)` returns that tree without reading the bytes.
  - Seed only parts the strip passed through byte-identical (`changed` false and the tree not replaced). The tree then describes exactly the bytes the package holds.
  - Parts the strip rewrote are read again as today.
  - Seeding is server-only. The `src/` API gains at most a narrow hook, unused in the browser.
  - The seed is consumed once. `dropCache()` (render.ts:298) and the later units and saved parses (render.ts:364-389) read the bytes as today.
- **D3. Memory.** The strip's tree for a seeded part must not stay alive alongside the converted tree any longer than the conversion needs. Today it can be collected once projection ends. Report peak and after-open heap, base against head. **There is no hard limit (owner, 2026-11-30):** converting once at the end of projection is acceptable even though both trees then exist briefly. The builder reports the numbers and the owner judges them in the PR.

## Non-goals
- Seeding parts the strip changed. Later, if wanted.
- Approach B, and any change to what the strip reads, decides or emits.
- A SAX reader, or lazy parsing of rows.
- The browser path, which doesn't run the strip.
- Removing the parser's own validation for unseeded parts.

## Anti-goals (failure even if it is faster)
- Any change in what `parseXlsx` returns on the server open, for any input: the same values, structure, diagnostics and namespace data.
- Any change in the projection's bytes, diagnostics or refusals, including which error a malformed or hostile file gets and at which step.
- Any change in the served tiles, text or answers.


## Proof (hard gates)
- **Converter differential test.** For every XML part of every corpus XLSX and server sheet fixture, `convert(readTree(text))` must deep-equal `parseXml(text)`, or the converter must decline. Equality includes the namespace WeakMap entries, compared by a walk. Add hand-built cases for every difference above, plus nested and odd namespaces, sparkline/x14 namespace URIs, `Requires=`, empty elements, attribute-only elements, and same-name collisions. Report the decline rate on the corpus. The big sheet must not decline.
- **Server-open parse oracle.** For every input, `parseXlsx` of the projected package under `visible-only` (and `full`, if the strip runs there) must give the same hash with seeding as without. Use the `canonicalHash` from `scripts/large-open-speed/capture-parse-oracle.ts`, with `cached` + `shareCellStyles` as the server parses. Capture the no-seeding side at the start, before any `src/` or `server/src` change.
- **Existing oracles still pass:** `parse-oracle`, `projection-oracle`, `projection-oracle-million`, and the full server and client suites.

## Measurement
Parts B and C's method: a phase table and whole `DocumentHost.open` and `Pool.open` timings, under `visible-only` and `full`, base against head, interleaved, on macOS and in the Linux container. Add peak and after-open heap. Record it in `docs/validation/large-open-speed-d.md`.

## Constraints
- Bun 1.4.5. No new dependencies; fast-xml-parser stays at its current version.
- Existing test files are append-only.
- Commit by path; never force-push or amend.
- No deadline, limit, budget or existing test changes.

## Left to the builder
- Where the converter lives. In src/core/xml.ts beside `normalize` it could share code and the WeakMaps; in server/src/policy it would sit next to the strip.
- The seeding hook's shape: a subclass in the style of `RangePackage`, or a narrow seeding method.
- Which rare constructs the converter declines.
- How the strip hands over its trees, provided the memory goal holds.
- The task split: about 4 tasks (oracle and differential harness, converter, seeding, measurement).
