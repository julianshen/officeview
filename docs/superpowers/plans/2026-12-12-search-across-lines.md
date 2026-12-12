# Search Across Line and Page Breaks Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Find (Ctrl/Cmd+F) finds phrases that a Word/ODT/RTF document wraps onto the next line or the next page, and copy across a wrap gives the paragraph's text.

**Architecture:** Word's own line breaker (`layoutParagraph` in `src/docx/layout.ts`) gives every painted segment a `LogicalTextRange` into one `LogicalTextSource` per paragraph; `paintLines` records those segments through `RECORD_TEXT` (only present in the search recording context, so real paint is unchanged). The existing source-scoped search in `findMatches` (`src/core/search.ts`) then matches across lines; it is changed to group a source's pieces across pages and to order matches in reading order.

**Tech Stack:** TypeScript, vitest, node-canvas, React (`src/components/OfficeDoc.tsx`).

**Spec:** `docs/superpowers/specs/2026-12-12-search-across-lines-design.md`

## Global Constraints
- Nothing painted changes: on a context without `RECORD_TEXT` (real canvas, stream recorder) every `fillText` call keeps its exact text and arguments. All Word fixture tests (`tests/docx-word-*-fixture.test.ts`) and goldens pass unchanged.
- Existing test files are append-only. If an existing test's expectation changes, stop and report it to the owner with the before/after; never edit the expectation yourself.
- Never change limits, timeouts or baselines; never skip tests.
- Source text per paragraph: text without U+00AD; tab `\t`; manual line break `\n`; inline equation = its drawn text (`wordDrawnEquationText`); inline picture = U+FFFC; manual page break = nothing; field results = their laid-out text.
- `SearchMatch` keeps `pageIndex`, `lineIndex`, `start`, `end`, `rects` for its first piece; new optional `pages?: Array<{ pageIndex: number; rects: HighlightRect[] }>` only when pieces sit on more than one page (lists every page, first included).
- Match order: by page, then by first rect's `y`, then `x`, in every format.
- Copy never puts U+FFFC on the clipboard.
- Commit by path: `git commit -F <msgfile> -- <paths>`; never `commit -a`, bare `git stash`, amend or force-push. Temp files only in `/private/tmp/claude-501/-Users-julianshen-prj-officeview/dc98f3a9-cd56-475c-b13a-365a9ed0478e/scratchpad`.
- Commit trailers: `Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>` and `Claude-Session: https://claude.ai/code/session_01B5aP5T5pG9oGcVPzuNpnmG`.
- Checks: `~/.claude/trust-kit/hooks/stop-gate.sh --all`, `npx tsc --noEmit`. Math tests need `OMML_CHROMIUM=/Users/julianshen/Library/Caches/ms-playwright/chromium_headless_shell-1255/chrome-headless-shell-mac-arm64/chrome-headless-shell`.

## Review Focus
1. Repeated table header rows (`w:tblHeader`) on several pages: a phrase in the header row is one match **per page**, never one match spanning pages (test in Task 3).
2. List paragraphs: the marker stays searchable alone, a wrapped phrase in the item is found, and the marker is not inside the phrase's highlight (test in Task 2).
3. Justified paragraphs: stretched spaces still map to one source character each, so a phrase across a justified wrap is found and its highlight covers the stretched spaces (test in Task 2).
4. A run of several spaces at a wrap: dropped spaces leave gaps in offsets without shifting later pieces (test in Task 2).
5. Headers and footers on every page: each page's header phrase is its own match, in reading order before body matches (test in Task 3).

---

### Task 1: `findMatches` across pages, in reading order

**Files:**
- Modify: `src/core/search.ts` (`SearchMatch`, `findMatches`)
- Test: `tests/search-across-pages.test.ts` (new)

**Interfaces:**
- Produces: `SearchMatch.pages?: Array<{ pageIndex: number; rects: HighlightRect[] }>`; `findMatches` groups each `LogicalTextSource`'s pieces over all pages and returns matches sorted by `(pageIndex, rects[0].y, rects[0].x)`.

- [ ] **Step 1: Write the failing tests.** Build a `TextIndex` by hand (two pages; spans with `logical: { source, start, end, line }`, where `source = { text: 'alpha beta gamma' }`; page 0 has span `'alpha beta'` [0,10), page 1 has span `'gamma'` [11,16)).
  - `'finds a phrase whose source continues on the next page'`: `findMatches(index, 'beta gamma')` has length 1; `m.pageIndex === 0`; `m.pages!.map(p => p.pageIndex)` equals `[0, 1]`; each `pages[i].rects.length >= 1`; `m.rects` equals `m.pages![0].rects`.
  - `'a match on one page has no pages field'`: `findMatches(index, 'alpha')[0].pages` is `undefined`.
  - `'matches on a page come in reading order'`: page with a source-scoped span at y=500 (`'foot note'`) painted **before** a source-less span at y=100 (`'note'`); `findMatches(index, 'note').map(m => Math.round(m.rects[0].y))` is ascending.
- [ ] **Step 2: Run** `npx vitest run tests/search-across-pages.test.ts` — Expected: FAIL (one match per page / `pages` undefined / order wrong).
- [ ] **Step 3: Implement** in `findMatches`: first pass collects `{ span, pageIndex, lineIndex, offset }` per source across all pages; search each source's text once; for a match, split covered ranges by page, rects per page via `rectsForRange`; first page's values fill the existing fields; add `pages` when more than one page. Line-level (source-less) matching unchanged. Sort the final array as stated. Update the `SearchMatch` doc comment.
- [ ] **Step 4: Run** the new test and `npx vitest run tests/search.test.ts tests/pptx-logical-text.test.ts tests/officeview-search.test.tsx` — Expected: PASS. Any changed existing expectation (e.g. PowerPoint step order): stop and report.
- [ ] **Step 5: Commit** `src/core/search.ts tests/search-across-pages.test.ts` — "feat(search): match a paragraph across pages, in reading order".

### Task 2: Word paragraphs record source ranges

**Files:**
- Modify: `src/docx/layout.ts` (`Token`, `tokenize`, `layoutParagraph`, `paintLines`)
- Test: `tests/docx-search-across-lines.test.ts` (new)

**Interfaces:**
- Consumes: Task 1's `findMatches`.
- Produces: `Segment.softHyphen?: true`; `Token.sourceStart: number` (offset of the token's first source character); `layoutParagraph` option `source?: { source: LogicalTextSource; start: number }` (when absent it creates its own source from its tokens, starting at 0) and return field `sourceEnd: number`; exported helper `paragraphSourceText(tokens: Token[]): string` (not exported from the package index). Every text, space, tab and math `Segment` gets `logical: { source, start, end, run?, line }` with `line` = the paragraph's visual line counter.

Test document helper: copy the `load(body)` pattern from `tests/docx-omml-inline.test.ts:37`; index via `buildTextIndex(pages.map(page => ({ spec: { widthPx: page.widthPx, heightPx: page.heightPx }, paint: c => renderPages([page], c) })))`. Use Times New Roman 12 pt runs and a narrow page/indent so wraps land where the test asserts (assert the wrap happened: the two words' segments are on different `LineBox`es).

- [ ] **Step 1: Write the failing tests** (each names what it pins):
  - `'a phrase across a wrap is found once with rects on both lines'`: `findMatches(index, 'w010 w011')` length 1, `rects` with two distinct `y` values.
  - `'row pieces beside a centred float'`: reuse `floatWrapDocx([FLOAT_CASES.find(c => c.name === 'square-middle')!])` from `tests/fixtures/word-float-wrap/docs.ts`; a phrase whose two words lie in the left and right pieces of one row (pick from laid-out lines) is found once.
  - `'soft hyphen: the whole word is found and the painted hyphen is not in the source'`: a word `hyphen­ation` broken at the line end; `findMatches(index, 'hyphenation')` length 1; `textForRange` over the paragraph contains `hyphenation` and no `-`.
  - `'tab and manual line break are boundaries'`: `a\tb` and `a<w:br/>b` give 0 matches for `'a b'`; `'a'` and `'b'` still found.
  - `'right-to-left paragraph wrap'`: `w:bidi` paragraph with Hebrew words wrapping; a two-word phrase across the wrap in logical order is found.
  - `'superscript highlight sits where it is painted'`: the match rect for a superscript run's text has `y` above the normal-text rect's `y` on the same line by > 2 px.
  - `'equation text is found once and a phrase can run into it'`: inline `m:oMath` (copy markup from `tests/docx-omml-inline.test.ts`); `findMatches(index, 'πr^2')` length 1; `findMatches(index, 'Area πr^2')` length 1.
  - `'hyperlink text joins phrases'`: `see <w:hyperlink>…the guide</w:hyperlink> here` wrapped between `the` and `guide`: `'the guide here'` found.
  - `'table cell, header and footnote wrap'`: one wrapped phrase in each found.
  - `'justified wrap'` (Review Focus 3), `'several spaces at a wrap'` (Review Focus 4), `'list item wrap'` (Review Focus 2): phrase found; for the list, `findMatches(index, '1.')` still finds the marker and the phrase's rects don't include the marker's x.
  - `'paint is unchanged on a plain context'`: with a logging context (pattern at `tests/docx-omml-inline.test.ts:57`), every non-math segment of every line produces exactly one `fillText(seg.text, …)`, count equal to the number of such segments.
- [ ] **Step 2: Run** `npx vitest run tests/docx-search-across-lines.test.ts` — Expected: wrap/row/soft-hyphen/RTL/hyperlink/cell/justified/spaces/list tests FAIL (0 matches); boundary and paint tests may already pass (note which).
- [ ] **Step 3: Implement.**
  - `tokenize`: set `sourceStart` running over the paragraph's source characters per the Global Constraints (text without U+00AD, `\t`, `\n`, math drawn text, U+FFFC for an inline picture; `breakBefore` tokens count `\n`; page-break chunks count nothing).
  - `layoutParagraph`: compute a source character offset for each word (raw index minus soft hyphens before it) and pass it to `pushWord`/`pushSeg`; the hyphenated prefix covers `[start, start + prefix.length)` and the painted `-` is not in the range (`end` excludes it — record its width but its range ends at the prefix); spaces and tabs get their one-character range; math gets its drawn-text range.
  - `paintLines`: ordinary segment with `record && seg.logical` → `record(seg.text, segX, baseline + vertDy, seg.widthPx, seg.logical)`, else `fillText` exactly as today. The math branch already passes `seg.logical`.
  - The segment for a hyphenated prefix (text `prefix-`) gets `softHyphen: true` and `logical` covering only `prefix`. When recording, `paintLines` records it as two pieces: `record(prefix, segX, y, w - h, seg.logical)` and `record('-', segX + w - h, y, h)` with no `logical` (source-less), where `h = ctx.measureText('-').width` in the segment's font and `w = seg.widthPx`. On a plain context it stays one `fillText('prefix-', …)`.
- [ ] **Step 4: Run** the new test, then `npx vitest run tests/docx- tests/odt tests/rtf tests/search tests/selection tests/officeview-` — Expected: PASS, every Word fixture unchanged. A changed existing expectation: stop and report.
- [ ] **Step 5: Commit** `src/docx/layout.ts tests/docx-search-across-lines.test.ts` — "feat(docx): record paragraph source ranges so search crosses wraps".

### Task 3: One source across page-break parts and pages

**Files:**
- Modify: `src/docx/layout.ts` (body block loop using `splitAtPageBreaks`)
- Test: append to `tests/docx-search-across-lines.test.ts`

**Interfaces:**
- Consumes: Task 2's `layoutParagraph` `source` option and `sourceEnd`; Task 1's `SearchMatch.pages`.

- [ ] **Step 1: Write the failing tests:**
  - `'a phrase across a manual page break inside a paragraph'`: `w010 w011` with `<w:br w:type="page"/>` between them: one match, `pages` = `[0, 1]`.
  - `'a paragraph that runs onto the next page'`: long paragraph filling page 1; the phrase across the page boundary: one match, `pages` = `[0, 1]`, `pageIndex` 0.
  - `'repeated table header row is one match per page'` (Review Focus 1): 3-page table with a `w:tblHeader` row `HeaderPhrase one`; `findMatches(index, 'HeaderPhrase one')` length 3, none with `pages`.
  - `'header text on every page, before the body'` (Review Focus 5): header `Head word`, body containing `word`; per page, the header's match comes before body matches; no match has `pages`.
  - `'ODT wrapped phrase'` and `'RTF wrapped phrase'`: minimal documents (build like the existing `tests/odt-*`/`tests/rtf-*` tests do) with a wrapped phrase found once.
- [ ] **Step 2: Run** — Expected: manual-page-break test FAIL (parts have separate sources); others may pass already (note which).
- [ ] **Step 3: Implement:** before laying out the parts of one body paragraph, build one source from all parts' tokens (`paragraphSourceText`) and pass `{ source, start }` to each part's `layoutParagraph`, continuing from the previous part's `sourceEnd`. Tokenize each part with the same display width `layoutParagraph` uses.
- [ ] **Step 4: Run** the test file and `npx vitest run tests/docx-` — Expected: PASS.
- [ ] **Step 5: Commit** `src/docx/layout.ts tests/docx-search-across-lines.test.ts` — "feat(docx): a paragraph split by a page break is one search source".

### Task 4: Highlight on every page; copy without U+FFFC

**Files:**
- Modify: `src/components/OfficeDoc.tsx` (`overlayFor`), `src/core/selection.ts` (`textForRange`)
- Test: append to `tests/officeview-search.test.tsx` and `tests/docx-search-across-lines.test.ts`

**Interfaces:**
- Consumes: `SearchMatch.pages` (Task 1).

- [ ] **Step 1: Write the failing tests:**
  - `officeview-search`: `'a match across pages highlights both pages'` — with a two-page Word document whose phrase crosses the page boundary, after searching, the overlay for page 1 (second page) contains the match's page-1 rects, and when it is the active match, page 1's active outline is drawn too (assert via the overlay data the test file already inspects).
  - `docx-search-across-lines`: `'copy across a wrap joins with a space'` — `textForRange` over a selection from `w010` to `w011` across a wrap equals `'w010 w011'`; `'copy across an inline picture has no U+FFFC'`; `'copy across an equation keeps its text inline'` equals `'Area πr^2 m'`.
- [ ] **Step 2: Run** — Expected: overlay and U+FFFC tests FAIL.
- [ ] **Step 3: Implement:** `overlayFor(pageIndex)` takes each match's rects for that page from `m.pages?.find(p => p.pageIndex === pageIndex)?.rects ?? (m.pageIndex === pageIndex ? m.rects : [])`, same for the active match. `textForRange` removes U+FFFC from the returned text.
- [ ] **Step 4: Run** both test files and `npx vitest run tests/officeview- tests/selection` — Expected: PASS.
- [ ] **Step 5: Commit** `src/components/OfficeDoc.tsx src/core/selection.ts tests/officeview-search.test.tsx tests/docx-search-across-lines.test.ts` — "feat(viewer): highlight page-spanning matches; copy drops object placeholders".

### Task 5: Performance, full suite, runtime check

**Files:**
- Create: `scripts/search-across-lines/bench.ts` (measurement only; not wired into tests)

- [ ] **Step 1:** Write `bench.ts`: load the largest `.docx` under `src/testdata/` (by size), lay it out, time `buildTextIndex` + one `findMatches(index, 'the')`, best of 5, print ms. Run on `origin/main` (temporary worktree in the scratchpad) and on this branch. Record both numbers for the PR; beyond run-to-run noise is a finding for the owner, not something to tune.
- [ ] **Step 2:** `npx tsc --noEmit`, `~/.claude/trust-kit/hooks/stop-gate.sh --all`, full `npx vitest run` (log to scratchpad). Expected: only the known `slideshow-screens` drag-hint failure, which also fails on main.
- [ ] **Step 3:** Runtime: demo in headless Chromium with the float fixture document and a wrapped-paragraph document; search a phrase across a wrap and one across a page; screenshot the highlights; 0 console errors.
- [ ] **Step 4: Commit** `scripts/search-across-lines/bench.ts` — "chore(search): benchmark for the text index".
