# Faster large-sheet open, Part D (read the sheet XML once): implementation plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** On a protected xlsx open, a worksheet that the strip passed through unchanged is not parsed a second time. The parser receives the strip's tree, converted.

**Architecture:**
- The strip (`projectPackage`, server/src/policy.ts) already holds an ordered tree per part (`readTree`, server/src/policy/tree.ts).
- A converter in src/core/xml.ts rebuilds, from that tree, the object fast-xml-parser's non-ordered parse would return. It then runs it through the existing `normalize`, so key order and the namespace WeakMaps come from the same code as today.
- The projected package is seeded with the result, so `pkg.xml(path)` returns it without reading the bytes.
- Anything the converter isn't proven on, it declines, and the part is read as today.

**Tech stack:** Bun 1.4.5, TypeScript, fast-xml-parser 5.11.1, bun:test (server), vitest (client).

**Spec:** docs/superpowers/specs/2026-11-30-large-open-speed-d-design.md

## Global Constraints
- Bun 1.4.5. No new dependencies; fast-xml-parser stays at 5.11.1.
- Existing test files are append-only.
- Commit by path (`git commit -F msg -- <paths>`). Never force-push or amend.
- No deadline, limit, budget or existing test changes.
- Anti-goals: no change in what `parseXlsx` returns on the server open (values, structure, diagnostics, namespace data), and no change in the projection's bytes, diagnostics or refusals, including which error a malformed file gets and at which step.
- Memory: no hard limit (owner). Report peak and after-open heap.
- Seeding scope: xlsx only; untouched worksheet parts (`/^xl\/worksheets\/[^/]+\.xml$/`) and `xl/sharedStrings.xml`. Nothing else.

## Plan decisions (from the spec's "left to the builder")
- **The converter lives in src/core/xml.ts.** It reuses the private `normalize` and the WeakMaps. Its input type is structural (`OrderedXmlNode`), so src/ does not import server code.
- **Two steps.**
  1. `parserShapeFromOrdered` rebuilds the non-ordered parser's raw object. That raw object is the thing the differential test checks hardest.
  2. The existing `normalize`, with the same tracking decision `parseXml` makes.
- **Hints instead of the whole string.**
  - The strip computes `xmlTrackingHints(text)` when it reads a seedable part, so the decoded string need not be kept. This applies the spec's "same tests on the raw string".
  - `parseXml` uses the same function for its own decision, so the two cannot drift.
- **The `&amp;#` ambiguity.** The strip's reader leaves numeric references raw but decodes `&amp;`. In its tree, `&#65;` and `&amp;#65;` both read as `&#65;`, while the parser gives `A` and `&#65;`. So `hints.ambiguousNumeric` (the raw text contains `&amp;#`) makes the converter decline.
- **Other declines.** Comment or CDATA nodes inside the root element, unless the differential test proves the merge exact (the implementer's choice, recorded in the report).
- **The seeding hook is a public `OfficePackage.seedXml(path, node)`.** It fills the existing `xml:` cache entry only if that entry is empty. It is called only by server/src/policy.ts. `dropCache()` clears it like any cache entry.
- **`full` policy.** `project()` returns the input package unchanged under `full`, so there is nothing to seed. The server-open oracle covers `visible-only` only.

## Review Focus
1. A sheet whose strings hold numeric references (`&#10;` line breaks are common in inline and shared strings) must parse identically and should not decline. Task 2 test: `numeric references in text and attributes decode as parseXml does`.
2. A sheet containing `&amp;#` text must decline and parse as today. Task 2 test: `ambiguous &amp;# declines`. Task 3 test: `a sheet with &amp;# text is not seeded and parses as before`.
3. A sheet the strip changed (hidden rows removed) must not be seeded, because the seeded tree would describe the wrong bytes. Task 3 test: `a changed sheet is not seeded`.
4. After `dropCache()`, the lazy units parse must read the bytes again and not see a stale seed. Task 3 test: `dropCache drops the seed`.
5. Pretty-printed, whitespace-heavy sheets (hand-edited or produced by other tools) must match: same whitespace `#text` and same key positions. Task 2 test: `pretty-printed worksheet matches key for key`.

---

### Task 1: Server-open parse oracle (captured before any src or server/src change)

**Files:**
- Create: `scripts/large-open-speed/capture-server-parse-oracle.ts`
- Create: `server/test/fixtures/server-parse-oracle.json`
- Create: `server/test/server-parse-oracle.test.ts`

**Interfaces:**
- Consumes: `parseOracleInputs`, `hashDocument`, `canonicalHash` and `ParseOracleInput` from `scripts/large-open-speed/capture-parse-oracle.ts`; `projectPackage` from `server/src/policy.ts`; `parseXlsx` and `computeMetrics`.
- Produces:
  - `captureServerEntry(input: ParseOracleInput): Promise<ServerParseOracleEntry>`, where `ServerParseOracleEntry = { cached: string; metrics: string[]; refused?: string }`.
  - `SERVER_PARSE_ORACLE_PATH`.
  - A test later tasks re-run unchanged.

- [ ] **Step 1: Write the capture.** For each input:
  - `OfficePackage.load(bytes)`, then `projectPackage(pkg, 'xlsx', 'visible-only')`, then `parseXlsx(projected.pkg, { valuePolicy: 'cached', shareCellStyles: true })`, as `server/src/render.ts:279` does.
  - Record `hashDocument(doc)` and one `canonicalHash(computeMetrics(sheet))` per sheet.
  - A load, projection or parse throw is recorded as `refused`, with the message prefixed by the step (`zip load:`, `projection:`, `parse:`), so a change of step is visible.
  - Serialize sorted by id, as `serializeOracle` does.
- [ ] **Step 2: Run the capture at this commit** (no src or server/src change yet): `bun scripts/large-open-speed/capture-server-parse-oracle.ts`. Expected: one entry per input (55 today), `oneMillionSort` included.
- [ ] **Step 3: Write the test.** It checks that the ids equal the inputs, and that each `captureServerEntry(input)` `toEqual`s its frozen entry. Timeout: 180 s for `fixture:oneMillionSort`, 120 s otherwise.
- [ ] **Step 4: Run it.** `cd server && bun test test/server-parse-oracle.test.ts`. Expected: all pass.
- [ ] **Step 5: Show it can fail.** Temporarily edit one hash in the JSON, run the test and see that entry fail, then restore the hash. Record the result in the report.
- [ ] **Step 6: Commit** the three files.

### Task 2: The converter and its differential test

**Files:**
- Modify: `src/core/xml.ts`. Add the exports below. `parseXml` takes its tracking decision from `xmlTrackingHints` and `namespaceTrackingFor`, with no behaviour change.
- Create: `server/test/xml-from-ordered.test.ts`

**Interfaces:**
- Consumes: `readTree` and `Node` from `server/src/policy/tree.ts` (test only).
- Produces, from `src/core/xml.ts`:
  - `interface OrderedXmlNode { name: string; attrs: Record<string, string>; children: OrderedXmlNode[]; text?: string }`. This is structurally the strip's `Node`, including its `#document`, `#text`, `#cdata`, `#comment` and `?xml` names.
  - `interface XmlTrackingHints { sparklineUri: boolean; requires: boolean; ambiguousNumeric: boolean }`
  - `function xmlTrackingHints(text: string): XmlTrackingHints`. `sparklineUri` and `requires` are exactly `parseXml`'s current tests. `ambiguousNumeric` is `text.includes('&amp;#')`.
  - `function xmlNodeFromOrdered(root: OrderedXmlNode, hints: XmlTrackingHints): XmlNode | undefined`. `root` is a `#document` node. `undefined` means declined.
  - Internal: `parserShapeFromOrdered(root): Record<string, unknown> | undefined`, the object `parser.parse(text)` returns, rebuilt. It is exported for the test only as `__parserShapeFromOrdered`.

- [ ] **Step 1: Write the ordered comparison helper in the test file.** `sameOrdered(a, b, path): string | undefined` returns the first difference:
  - `Object.keys` order at every object;
  - array lengths;
  - primitive identity, including number versus string;
  - for every node of `a` and `b`, the four namespace lookups: `namespaceScope`, `elementNamespaceUri`, and the child-namespace data through `elementChildren`, or a read-only accessor added to xml.ts if one of the four maps has none.
- [ ] **Step 2: Write the hand-built cases.** Each asserts that `xmlNodeFromOrdered(readTree(s), xmlTrackingHints(s))` either `sameOrdered`s `parseXml(s)` or is `undefined` where the case is a declared decline. Cases:
  - `numeric references in text and attributes decode as parseXml does`: `&#10;`, `&#x42;`, `&#38;#65;`.
  - `ambiguous &amp;# declines`.
  - `pretty-printed worksheet matches key for key`.
  - Mixed text (`x<c/>y`).
  - A text-only element with attributes.
  - An empty element; an attribute-only element.
  - Repeated siblings separated by another element (`<a/><b/><a/>`).
  - Prefix collision (`<x:a/><y:a/>`).
  - `xmlns` on root and child.
  - A BOM.
  - A prolog plus trailing whitespace.
  - The sparkline x14 extLst worksheet (namespace `root` mode), a non-worksheet part with the x14 URI (`subtree`), and an `mc:AlternateContent` with `Requires=` (`choices`).
  - CDATA and a comment: either matched or declined, per the decline decision.
- [ ] **Step 3: Write the corpus differential.**
  - For every `.xml` part of every `parseOracleInputs()` input that loads (skip the bytes of `fixture:oneMillionSort` here), apply the same assertion.
  - Also assert that `__parserShapeFromOrdered(readTree(s))` `sameOrdered`s `parser`'s raw output for the same text, through a test-only export of the raw parse (`__parseRaw`).
  - Print the decline count and rate.
- [ ] **Step 4: Write `the million-row sheet does not decline`.** Take `oneMillionSort()`'s `xl/worksheets/sheet1.xml`: the result is defined and `sameOrdered`s `parseXml`. Timeout 180 s.
- [ ] **Step 5: Run.** `cd server && bun test test/xml-from-ordered.test.ts`. Expected: FAIL, because `xmlNodeFromOrdered` is not exported.
- [ ] **Step 6: Implement** `xmlTrackingHints`, `namespaceTrackingFor(rootKey: string, hints: XmlTrackingHints): NamespaceTracking` (moved out of `parseXml`), `parserShapeFromOrdered` and `xmlNodeFromOrdered`.
  - Root element selection and `Unexpected XML root shape` follow `parseXml`.
  - Numeric decoding must match fast-xml-parser 5.11.1's entity decoder with `htmlEntities: {}`: the same digit limits and the same single pass. Read `node_modules/fast-xml-parser/src/xmlparser/OrderedObjParser.js` and its entity decoder; don't guess.
- [ ] **Step 7: Run** the test file. Expected: PASS, with the decline rate printed. Then run `bun test test/parse-oracle.test.ts test/server-parse-oracle.test.ts` (parseXml's refactor must not move any hash). Expected: PASS.
- [ ] **Step 8: Commit** both files.

### Task 3: Seeding the projected package

**Files:**
- Modify: `src/core/zip.ts`. Add `seedXml(path: string, node: XmlNode): void`, which sets `xml:${path}` only when absent. Its doc comment says the caller guarantees the node is exactly what `parseXml` would give for the part's bytes.
- Modify: `server/src/policy.ts` (`project()`).
- Create: `server/test/policy-xml-seed.test.ts`

**Interfaces:**
- Consumes: `xmlTrackingHints` and `xmlNodeFromOrdered` from Task 2.
- Produces: the `projectPackage` result, whose `pkg` has seeded worksheets. No signature change.

- [ ] **Step 1: Write the tests.** Use small hand-built xlsx packages, built the way the existing policy tests build theirs. Watch `text()` calls with `spyOn(projected.pkg, 'text')`.
  - `an untouched worksheet is seeded`: `xml('xl/worksheets/sheet1.xml')` makes 0 `text` calls for that path, and `sameOrdered`s `parseXml(await pkg.text(path))` (Task 2's helper; move it to a shared test util if needed).
  - `a changed sheet is not seeded`: the sheet has a hidden row the strip removes, so `xml()` reads the text.
  - `a sheet with &amp;# text is not seeded and parses as before`.
  - `dropCache drops the seed`: after `dropCache()`, `xml()` reads the text.
  - `docx and pptx are not seeded`.
  - `sharedStrings is seeded when untouched and not when purged`.
- [ ] **Step 2: Run.** `cd server && bun test test/policy-xml-seed.test.ts`. Expected: FAIL.
- [ ] **Step 3: Implement it in `project()`.**
  - For xlsx, while reading parts, compute `xmlTrackingHints(text)` for seedable paths and keep the hints (not the text) by path.
  - After the archive is loaded (`out`), for each seedable path with `!changed.has(path) && parts.get(path) === read.get(path)`, call `xmlNodeFromOrdered(tree, hints)`, and when it returns a node, call `out.seedXml(path, node)`.
  - Seed nothing if `project()` throws.
  - Projected bytes, diagnostics and refusals must not change.
- [ ] **Step 4: Run** the new tests, then `bun test test/server-parse-oracle.test.ts test/projection-oracle.test.ts test/projection-oracle-million.test.ts test/parse-oracle.test.ts`. Expected: all pass.
- [ ] **Step 5: Run the full suites,** one at a time: server `bun test` (in `server/`), then root `bunx vitest run`. Report failures by name, with base comparison for any you claim pre-exist.
- [ ] **Step 6: Commit.**

### Task 4: Measurement and write-up

**Files:**
- Create: `docs/validation/large-open-speed-d.md`

- [ ] **Step 1: Measure.**
  - Part C's method (`docs/validation/large-open-speed-c.md`): a phase table, plus whole `DocumentHost.open` and `Pool.open`, under `visible-only` and `full`. Base is Task 1's head commit, against this head. Interleave the runs, on macOS and in the Linux container, with 16 pairs in the container.
  - Add peak heap during the open (sampled) and heap after the open.
- [ ] **Step 2: Write the doc.**
  - State the result against the ~2 s goal plainly, met or not.
  - Give the decline rate from Task 2.
  - Give the heap numbers.
  - Note that nothing changed in the projection's output: Task 1 and the projection oracles pass.
- [ ] **Step 3: Commit.**
