# Interface languages, stage 0: setup. Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `locale` and `messages` work on `<OfficeDoc>`, `<OfficeFile>` and `useOfficeFile` in nine locales for every string in the main file, and every later stage has the loader, checks and glossary it needs.

**Architecture:** `say(source, area)` looks a message up in the host's `messages`, then the loaded language, then the English module passed in. It has no React in it, so painting, the worker and the server can use it. A small React layer holds the source in context and loads one language file on demand. The three on-demand views wait for the text at their own root, so their code and the language file load in parallel.

**Tech Stack:** TypeScript, React ≥ 18, Vite library build, Bun 1.4.5, vitest with jsdom. No new dependency.

**Spec:** `docs/superpowers/specs/2026-12-28-i18n-design.md`

**Scope:** stage 0 only. Stages 1 to 6 are outlined at the end; each gets its own plan when it starts, because each begins with a list of messages the owner can change.

## Global Constraints

- **No visible change without `locale` or `messages`:** same text, same DOM attributes, same loading order. Existing tests change only where this plan names them.
- **Main file:** `dist/index.js` stays at or below **42,800 B** by `bun scripts/eager-budget.ts`. A trial of this exact design measured **42,715 B**. If the real change does not fit, stop and ask the owner.
- **All growth of `dist/index.js` happens in this stage.** Later stages may not add to it.
- **`say.ts`, `fmt.ts` and `en/core.ts` stay imported by `src/render/paint.ts`.** That places them in the up-front file the page shares with the worker. Without that import they move into `index.js`, which then measures 43,147 B. This is why Task 2 changes painting first.
- **React-free:** `say.ts`, `fmt.ts`, `types.ts`, `en/*`, `locales/*` and `load.ts` never import React. `src/render/paint.ts` reaches the first three, and the worker and server use it.
- **`lang`** goes on interface elements only: never on the theme root, never above a `<canvas>`.
- `Error.message`, console text and diagnostics callbacks stay in English, unchanged.
- In English, a reader sees exactly today's message, with no general line added.
- A sentence is always one message. Never join translated pieces.
- No comment explains away a shortcut; fix the cause.
- Commit messages end with the attribution line of whoever writes the commit, as elsewhere in this repository.
- Commit by path: `git commit -F <msgfile> -- <paths>`. Never `-a`, amend or force-push. Push only when the owner says so.

## Review Focus

1. **`messages={{…}}` written inline**, so it is a new object on every render: no reload, no render loop, and the override shows from the first paint. (Task 5)
2. **Translated load notices arriving after the document:** the viewer is not remounted, so scroll and selection survive. (Task 6)
3. **A stalled language file while a file fails to open:** the error still appears, in English, after 3 seconds. (Task 6)
4. **`locale` changed while a file is still opening:** its error uses the newest language. (Task 6)
5. **Two quick language changes, with the first file arriving last:** the last choice wins. (Task 5)

## Messages in this stage, for the owner to check

| Key | English (today's text) | Tier |
|---|---|---|
| `core.viewer` | Document viewer | |
| `core.page` | page 816x1056 | |
| `core.sheetLoading` | Loading spreadsheet viewer… | |
| `core.sheetFailed` | Spreadsheet viewer could not load. Reload to retry. | 1 |
| `core.macros` | This file contains macros. They are not run. | 1 |
| `core.showFailed` | Slideshow could not load. Reload to retry. | 1 |
| `core.tooLarge` | Sheet "Data" is too large for a static image. | 1 |
| `core.tooLargeWhy` | This sheet is too large to export as one image. | 1 |
| `core.tooLargeFix` | Choose a range or print selected pages. | 1 |
| `errors.notOffice` | the zip reader's text, e.g. "Can't find end of central directory…" | 1 |
| `errors.damaged` | "word/document.xml missing — not a valid docx?", "XML validation failed: …" | 1 |
| `errors.unknownFile` | Unrecognized office file: no word/xl/ppt content detected | 1 |
| `errors.openDocument` | Unsupported OpenDocument type 'spreadsheet' — only word-processing (.odt) documents render for now | 1 |
| `errors.notOpened` | This file was not opened: … | 1 |
| `errors.download` | HTTP 404 Not Found while downloading the document | 1 |
| `errors.compatibility` | Large file — opened in compatibility mode | 1 |
| `errors.maybeDamaged` | This file may be damaged; some content may be wrong | 1 |
| `errors.open` | the general line; in English only the detail | 2 |

An old `.doc`, a password-protected file, a PDF and random bytes all give the zip reader's text today, so
`errors.notOffice` says that the file is not an Office file, is password protected, or is damaged.

## Before you start

Work on a new branch from `origin/main` in its own worktree, with this plan and the spec merged or copied in. Run
`bun install --frozen-lockfile`, then `bun scripts/fetch-corpus.ts`: without the sample files, tests such as
`tests/stream/local-unchanged.test.tsx` fail for that reason alone. Line numbers below are from `7b6896c5`.

## Files

| File | Responsibility |
|---|---|
| `src/i18n/types.ts` | Types only |
| `src/i18n/fmt.ts`, `say.ts` | `Intl` wrapper; lookup |
| `src/i18n/en/core.ts` | English for the main file |
| `src/i18n/en/errors.ts` | English for errors and load notices (on demand) |
| `src/i18n/react.ts` | Context, `useTextSource`, `requestText` (main file) |
| `src/i18n/useText.ts` | `useText(area)` for on-demand views |
| `src/i18n/resolve.ts`, `load.ts`, `mainErrors.ts` | Tag mapping, loading, wording errors (on demand) |
| `src/i18n/locales/<tag>.ts` | Eight tables (on demand) |
| `src/components/MacroPanel.tsx` | The macro source panel, moved out of `OfficeDoc.tsx` |

---

### Task 1: Run both bundle checks in CI, before any change

**Files:** Modify `.github/workflows/ci.yml` (the "Build the library" step, about line 124)

- [ ] **Step 1:** Set `env: { OV_MODULE_MAP: '1' }` on that step only. After it add the steps "Main bundle size" (`bun scripts/eager-budget.ts`) and "Main bundle contents" (`bun scripts/check-eager.ts`). The limit stays 42,300.
- [ ] **Step 2:** Confirm that no release workflow sets `OV_MODULE_MAP`: `grep -rn OV_MODULE_MAP .github`. Expected: only `ci.yml`. The flag writes `dist/.module-map.json` (281 KB), which must not be published.
- [ ] **Step 3:** Run `OV_MODULE_MAP=1 bun run build && bun scripts/eager-budget.ts && bun scripts/check-eager.ts`. Expected: `42292`, then `eager graph ok`.
- [ ] **Step 4:** Commit: `ci: check the main bundle's size and contents`. With the owner's go-ahead, send this task as its own small pull request, since CI's number decides whether the margin below is real.

The compressed size depends on the compressor: Node gives 41,942 for the same file. Read the number CI prints on the
first push. If it is above 42,292, tell the owner before relying on the 85 B left under 42,800.

### Task 2: Messages, lookup and formatting, used first by painting

**Files:** Create `src/i18n/types.ts`, `fmt.ts`, `say.ts`, `en/core.ts`, `en/errors.ts`. Modify `src/render/paint.ts:165-210,237,539`. Test `tests/i18n-say.test.ts`.

**Interfaces, produced:**

```ts
// types.ts
export interface Fmt {
  num(n: number, o?: Intl.NumberFormatOptions): string
  percent(n: number): string                                   // 0.72 → "72%"
  plural(n: number, forms: { one?: string; other: string }): string
  list(items: readonly string[]): string
  time(d: Date): string                                        // hours and minutes
}
export type Message = string | ((args: never, f: Fmt) => string)
export type Area = Record<string, Message>
/** A translation may use the formatter even where the English does not. */
type Loose<A> = { [K in keyof A]: A[K] extends (args: infer P, ...rest: never[]) => string ? (args: P, f: Fmt) => string : string }
export type ViewerMessages = Loose<typeof core> & Loose<typeof errors>          // later stages add areas here
export type Args<M> = M extends (args: infer A, f: Fmt) => string ? (unknown extends A ? [] : [A]) : []
export type T<A> = <K extends keyof A & string>(key: K, ...args: Args<A[K]>) => string
export interface TextRef { id: string; args?: Record<string, unknown> }
export interface TextSource { tag?: string; table: Partial<ViewerMessages>; over?: Partial<ViewerMessages>; f: Fmt }

// fmt.ts
export function fmt(locale: string): Fmt
// say.ts
export const EN: TextSource                                    // { table: {}, f: fmt('en-US') }, no tag
export function say<A extends Area>(s: TextSource | undefined, area: A): T<A>   // undefined = still loading → ''
// paint.ts
interface PaintOptions { text?: () => TextSource | undefined }   // read at each paint; absent = English, undefined = blank
export function sheetPaintable(sheet, assets, watermark?, text?: PaintOptions['text']): Paintable
```

`core` and `errors` hold the keys and English in the table above. `core.macros` is the exported constant `MACRO_NOTICE`,
which stays public. Arguments: `core.page {w, h}`, `core.tooLarge {name}`, `errors.openDocument {kind}`,
`errors.notOpened {detail}`, `errors.download {status}`, `errors.open {detail}`, `errors.notOffice {raw}` and
`errors.damaged {raw}`. The last three return their argument in English. An argument named `raw` is today's English
sentence, which other languages leave out.

- [ ] **Step 1: Write the failing test**

```ts
const area = { 'a.x': 'Hello', 'a.n': ({ n }: { n: number }, f: Fmt) => f.plural(n, { one: `${n} page`, other: `${n} pages` }) }
const src = (over?: object, table: object = {}, tag = 'de') => ({ tag, table, over, f: fmt(tag) }) as TextSource
it('uses the host text, then the language, then English', () => {
  expect(say(src({ 'a.x': 'Host' }, { 'a.x': 'Hallo' }), area)('a.x')).toBe('Host')
  expect(say(src(undefined, { 'a.x': 'Hallo' }), area)('a.x')).toBe('Hallo')
  expect(say(src(), area)('a.x')).toBe('Hello')
})
it('is blank while the text loads', () => { expect(say(undefined, area)('a.n', { n: 2 })).toBe('') })
it('runs English and host functions with the formatter', () => {
  expect(say(EN, area)('a.n', { n: 1 })).toBe('1 page')
  expect(say(src({ 'a.n': ({ n }: { n: number }, f: Fmt) => f.num(n) }), area)('a.n', { n: 1234 })).toBe('1.234')
})
it('formats for the language', () => {
  expect(fmt('de').percent(0.72)).toBe('72\u00a0%')
  expect(fmt('ja').plural(1, { other: '1 件' })).toBe('1 件')
  expect(fmt('en-US').list(['a', 'b', 'c'])).toBe('a, b, and c')
})
it('nothing here imports React', () => {
  for (const f of ['say', 'fmt', 'en/core', 'en/errors']) expect(readFileSync(`src/i18n/${f}.ts`, 'utf8')).not.toMatch(/from ['"]react/)
})
// A sheet over the export limits, painted on a context that records fillText:
'paints the refusal in English without text'      // today's three lines exactly; this is the server's path
'paints the refusal from text(), read each time'  // undefined → three blanks; then a source with a table → that table's lines
```

- [ ] **Step 2:** `bunx vitest run tests/i18n-say.test.ts`. Expected: FAIL, modules missing.
- [ ] **Step 3:** Implement. `Intl.ListFormat` is not in the project's ES2020 `lib`; give it a local type in `fmt.ts` rather than changing `tsconfig.json`.
- [ ] **Step 4:** The test, `bunx tsc --noEmit`, `bun run typecheck:server` and `cd server && bun test sheet-open` (it covers the refusal page) pass. Build and run both bundle checks. Expected: about 42,287, still under today's 42,300.
- [ ] **Step 5:** Commit: `feat(i18n): message lookup, formatting and the painted notice`.

### Task 3: Glossary, tag mapping and the eight tables

**Files:** Create `docs/i18n/glossary.md`, `src/i18n/resolve.ts`, `src/i18n/locales/{en-GB,zh-CN,zh-TW,zh-HK,ja,ko,de,es}.ts`. Test `tests/i18n-tables.test.ts`.

**Interfaces, produced:** `resolveLocale(tag: string): Locale | undefined` (`undefined` = not supported);
`type Locale = 'en-US' | 'en-GB' | 'zh-CN' | 'zh-TW' | 'zh-HK' | 'ja' | 'ko' | 'de' | 'es'`; each table is the file's
default export. Six are typed `ViewerMessages`; `en-GB` and `zh-HK` are `Partial<ViewerMessages>`.

- [ ] **Step 1: Write the glossary first.** One row per term, with columns for `zh-CN`, `zh-TW`, `zh-HK` (only where it differs), `ja`, `ko`, `de`, `es`, in the words Microsoft Office uses. Terms:
  - *General:* document, page, file, toolbar, menu, dialog, find, match, match case, copy, print, zoom, fit width, reset, close, cancel, apply, appearance, theme, accent color, macro, module, watermark, equation, comment
  - *Sheets:* workbook, spreadsheet, sheet, cell, row, column, range, selection, formula, saved value, sort, ascending, descending, filter, conditional formatting, color scale, data bar, icon set, chart, sparkline, table, freeze panes, hyperlink
  - *Pivots:* PivotTable, field, field list, row area, value area, group, ungroup, subtotal, grand total, refresh, slicer, timeline
  - *Slideshow:* slide, slideshow, Presenter View, speaker notes, audience, pointer, next, previous, end show

  Head it with the tone rules: German "Sie"; Spanish neutral with "usted"; Japanese です・ます; Korean 합니다체.
- [ ] **Step 2: Write the failing tests**

```ts
it.each([
  ['en', 'en-US'], ['en-PH', 'en-US'], ['en-GB', 'en-GB'], ['en-AU', 'en-GB'], ['en-NZ', 'en-GB'], ['en-IE', 'en-GB'],
  ['en-IN', 'en-GB'], ['en-ZA', 'en-GB'], ['en-CA', 'en-GB'], ['zh', 'zh-CN'], ['zh-Hans', 'zh-CN'], ['zh-Hans-HK', 'zh-CN'],
  ['zh-SG', 'zh-CN'], ['zh-Hant', 'zh-TW'], ['zh-Hant-TW', 'zh-TW'], ['zh-MO', 'zh-HK'], ['zh-Hant-HK', 'zh-HK'],
  ['zh-Hant-MO', 'zh-HK'], ['ja-JP', 'ja'], ['ko-KR', 'ko'], ['de-AT', 'de'], ['es-419', 'es'],
  ['ZH-tw', 'zh-TW'], ['zh_TW', 'zh-TW'], ['fr', undefined], ['nonsense', undefined],
])('%s is %s', (tag, want) => { expect(resolveLocale(tag)).toBe(want) })

// One sample per message with arguments; the mapped type makes a missing one a type error. Values stay under 1,000,
// so no separator hides them. FnKeys = the keys of ViewerMessages whose value is a function.
const SAMPLES: { [K in FnKeys]: Parameters<ViewerMessages[K]>[0] } = {
  'core.page': { w: 816, h: 999 }, 'core.tooLarge': { name: 'Data' }, 'errors.open': { detail: 'DETAIL' },
  'errors.notOffice': { raw: 'RAW' }, 'errors.damaged': { raw: 'RAW' }, 'errors.openDocument': { kind: 'spreadsheet' },
  'errors.notOpened': { detail: 'DETAIL' }, 'errors.download': { status: 'HTTP 404' },
}
// For every table and every function in it: it returns text holding each argument except `raw`, which must be absent.
// For every string and result: not empty, no leading or trailing space, no "undefined", no "[object".
// zh-HK and en-GB hold no entry equal to the table they fall back to.
```

- [ ] **Step 3:** `bunx vitest run tests/i18n-tables.test.ts`. Expected: FAIL, modules missing.
- [ ] **Step 4:** Write `resolve.ts` and the tables, using the glossary's terms. `en-GB` is `{}` in this stage. German for `errors.open` is `Diese Datei konnte nicht geöffnet werden. (${detail})`; the other languages follow that shape, with full-width brackets in Chinese and Japanese.
- [ ] **Step 5:** Delete one key from `de.ts` and run `bunx tsc --noEmit`. Expected: an error naming the key. Restore it.
- [ ] **Step 6:** Tests and type check pass. Commit: `feat(i18n): glossary, tag mapping and the first strings in eight tables`.

### Task 4: Load a language and word errors in it

**Files:** Create `src/i18n/load.ts`, `mainErrors.ts`. Modify `src/components/loadOfficeSource.ts:109-115`, `src/components/largeSource.ts:30-33,86,89`. Test `tests/i18n-load.test.ts`.

**Interfaces, produced:**

```ts
// load.ts
export interface Loaded extends TextSource {
  error(e: unknown, over?: Partial<ViewerMessages>): string
  notices(doc: AnyDoc, over?: Partial<ViewerMessages>): string[]
}
/** No locale gives English without a tag. An unsupported tag gives `en-US` and one console warning per tag. */
export function load(locale?: string): Promise<Loaded>
// mainErrors.ts
export function mainErrorText(message: string): TextRef | undefined
// loadOfficeSource.ts
export interface LoadNotice { feature: string; message: string; text?: TextRef }
export function documentNotices(doc: AnyDoc, word?: (d: LoadNotice) => string): string[]      // default: d.message
```

`zh-HK` merges `zh-TW` under its own entries. `error` looks at the error's `text: TextRef` first, then
`mainErrorText(message)`, then falls back to `errors.open`. `notices` uses `d.text`, and the plain message without one.

Errors raised inside the main file are recognised by their wording, not by an id on the error: ids there would cost
76 B and leave 9 B under the limit. The patterns, in order:

| Pattern | Id | Argument |
|---|---|---|
| `/central directory\|^End of data reached\|^Corrupted zip/` | `errors.notOffice` | `raw` = the message |
| `/ missing — not a valid \|^XML validation failed/` | `errors.damaged` | `raw` = the message |
| `/^Unrecognized office file: /` | `errors.unknownFile` | |
| `/^Unsupported OpenDocument type '(.*)' — /` | `errors.openDocument` | `kind` |
| `/^This file was not opened: (.*)$/s` | `errors.notOpened` | `detail` |
| `/^(HTTP .*) while downloading the document$/` | `errors.download` | `status` |

- [ ] **Step 1: Write the failing tests.** Each case makes `loadOfficeFile` really fail, so changing an English message breaks the test instead of silently losing the translation.

```ts
// Local helpers: zip(files) builds one with JSZip; half(b) is its first half; cfbHeader(n) is n zero bytes after
// d0 cf 11 e0 a1 b1 1a e1; contentTypesOnly(type) is a zip holding only [Content_Types].xml, naming that main part;
// oversizedContentTypes() is a zip whose [Content_Types].xml inflates past 4 MiB. DAMAGED is the notice's English text;
// `de` is the default export of locales/de.ts.
const cases = { // name → [source, id]
  'random bytes': [new Uint8Array([1, 2, 3, 4, 5]), 'errors.notOffice'],
  'the same as a Blob': [new Blob([new Uint8Array([1, 2, 3, 4, 5])]), 'errors.notOffice'],
  'the same as a download': [new Response(new Uint8Array([1, 2, 3, 4, 5])), 'errors.notOffice'],
  'empty file': [new Uint8Array(), 'errors.notOffice'],
  'half a docx': [half(await buildDocx([{ runs: [{ text: 'x' }] }])), 'errors.notOffice'],
  'password or old .doc': [cfbHeader(1024), 'errors.notOffice'],
  'docx without its main part': [contentTypesOnly('wordprocessingml.document'), 'errors.damaged'],
  'broken XML': [zip({ '[Content_Types].xml': '<Types' }), 'errors.damaged'],
  'a zip that is not Office': [zip({ 'a.txt': 'a' }), 'errors.unknownFile'],
  'an .ods': [zip({ mimetype: 'application/vnd.oasis.opendocument.spreadsheet', 'content.xml': '<a/>' }), 'errors.openDocument'],
  'content types over the size cap': [oversizedContentTypes(), 'errors.notOpened'],
  'HTTP 404': [new Response('', { status: 404, statusText: 'Not Found' }), 'errors.download'],
}
// for each: e = the rejection of loadOfficeFile(source)
expect(mainErrorText(e.message)?.id).toBe(id)
expect((await load('en-US')).error(e)).toBe(e.message)
expect((await load('de')).error(e)).not.toContain('Diese Datei konnte nicht geöffnet werden. (')

it('words an unknown error with a general line and the English detail', async () => {
  expect((await load('de')).error(new Error('odd'))).toBe('Diese Datei konnte nicht geöffnet werden. (odd)')
  expect((await load('en-US')).error(new Error('odd'))).toBe('odd')
})
it('prefers the id an error carries', async () => {
  const e = Object.assign(new Error('x'), { text: { id: 'errors.download', args: { status: 'HTTP 500' } } })
  expect((await load('de')).error(e)).toContain('HTTP 500')
})
it('zh-HK falls back to zh-TW', async () => { expect((await load('zh-HK')).table['core.macros']).toBe((await load('zh-TW')).table['core.macros']) })
it('warns once for an unsupported tag and gives en-US', async () => {
  const warn = vi.spyOn(console, 'warn').mockImplementation(() => {})
  expect((await load('fr')).tag).toBe('en-US'); await load('fr')
  expect(warn).toHaveBeenCalledTimes(1)
})
it('words a load notice in German and leaves documentNotices in English', async () => {
  const doc = { diagnostics: [{ feature: 'possibly-damaged', message: DAMAGED, text: { id: 'errors.maybeDamaged' } }] } as unknown as AnyDoc
  expect((await load('de')).notices(doc)).toEqual([de['errors.maybeDamaged']])
  expect(documentNotices(doc)).toEqual([DAMAGED])     // 'This file may be damaged; some content may be wrong'
})
```

- [ ] **Step 2:** `bunx vitest run tests/i18n-load.test.ts`. Expected: FAIL.
- [ ] **Step 3:** Implement. `addDiagnostic` in `largeSource.ts` gains an optional `text?: TextRef`; pass `errors.compatibility` and `errors.maybeDamaged`. The saved-values and AlternateContent notices keep English until stage 2, which translates the same text in the sheet status line.
- [ ] **Step 4:** Tests and type check pass. Commit: `feat(i18n): load a language and word file errors in it`.

### Task 5: `locale` and `messages` on `<OfficeDoc>`

**Files:** Create `src/i18n/react.ts`, `src/i18n/useText.ts`, `src/components/MacroPanel.tsx`. Modify `src/components/OfficeDoc.tsx`, `paged/PagedChrome.tsx:36,112`, `xlsx/InteractiveSheetDoc.tsx:429-446,3011,3677,3934`, `remote/RemoteDocView.tsx:96,205,228`, `src/index.ts`, `scripts/eager-budget.ts`, `tests/helpers/eager-graph.ts`, `tests/ui-eager-graph.test.ts`, `tests/macro-source.test.tsx:64,72`. Test `tests/i18n-office-doc.test.tsx`.

**Interfaces, produced:**

```ts
// react.ts (main file)
export const TextContext: Context<TextSource | undefined>                       // default EN; undefined = still loading
export const textLoader: { load(): Promise<typeof import('./load')> }           // tests stall or fail it, like showLoader
export function requestText(locale: string | undefined, done: (x?: Loaded) => void): void
export function useTextSource(locale?: string, over?: Partial<ViewerMessages>): TextSource | undefined
export function warnChunk(e: unknown): void                                     // moved here from OfficeDoc.tsx
// useText.ts (on-demand views only; the main file uses say())
export function useText<A extends Area>(area: A): T<A>                          // same function until the source changes
```

`requestText` calls `done()` with nothing after 3,000 ms or on failure (one `warnChunk`), and `done(loaded)` when the
file arrives, even after the 3 seconds. `useTextSource`:

```ts
const [s, set] = useState<TextSource | undefined>(locale ? undefined : EN)
useEffect(() => {
  let live = true
  if (locale) requestText(locale, (x) => { if (live) set((now) => x ?? now ?? EN) })
  else set(EN)
  return () => { live = false }
}, [locale])
return useMemo(() => s && over ? { ...s, over } : s, [s, over])
```

`x ?? now ?? EN` keeps the text on screen when a *change* of language stalls or fails, and shows English only when
there is nothing yet. `over` is read at lookup and never triggers a load.

**What changes in the components**

- `OfficeDocProps` gains `locale?: string` and `messages?: Partial<ViewerMessages>`, each with a doc comment marking it experimental. `src/index.ts` exports the type `ViewerMessages`.
- `OfficeDoc` calls `useTextSource`, wraps its result in `TextContext.Provider`, and returns one tree with fixed positions (notice, macro panel, view), so nothing remounts when text arrives. `locale` and `messages` are not passed further down.
- `PagedChrome`, `InteractiveSheetDoc` and `RemoteDocView` each become a thin default export that returns its new `placeholder` prop (`null` for the remote view) while `useContext(TextContext)` is `undefined`, and today's component otherwise. `OfficeDoc` passes the same element as the `Suspense` fallback and as `placeholder`. The code and the language file then load in parallel.
- `data-ov-locale={text?.tag}` goes on all four theme roots: the page viewer, `SheetStatus`, the sheet viewer (`:3934`) and the remote page viewer (`:205`). Presenter View's two are stage 4.
- `SheetStatus` takes a `core.*` key instead of text. The second "Loading spreadsheet viewer…" (`InteractiveSheetDoc.tsx:438`) uses `core.sheetLoading`. The three other uses of `MACRO_NOTICE` (`InteractiveSheetDoc.tsx:3011` and `:3677`, `RemoteDocView.tsx:228`) use `core.macros`.
- `lang={text?.tag}` goes on the macro notice and the sheet status.
- The page canvas label uses `core.page`. The macro panel moves unchanged to `MacroPanel.tsx`, loaded on demand inside its own `Suspense` with nothing as fallback.

- [ ] **Step 1: Write the failing tests** in `tests/i18n-office-doc.test.tsx`

```ts
'shows the placeholder, then German, never English'
  // a MutationObserver collects the region's aria-label: exactly ['', 'Dokumentansicht']; data-ov-locale is 'de'; the toolbar appears
'starts the toolbar code and the language file together'
  // with textLoader stalled, the PagedChrome module has been requested (vi.mock factory called)
'an inline messages object overrides at first paint and never reloads'        // Review Focus 1
  // region is 'Mine' straight after render(); after 5 rerenders with a fresh literal, textLoader.load was not called
'the last of two quick language changes wins'                                  // Review Focus 5
  // ja then de; resolve de first, ja second → 'Dokumentansicht'
'keeps the current language while the next one loads, and if it never does'
  // ja shown, then de with a stalled loader: after 3.5 s (fake timers) still Japanese, same canvas element
'removing locale returns to English and removes data-ov-locale'
'a stalled first file shows English after 3 s, and applies the late file'
'a failed file shows English, warns once, and the viewer works'                // the find box accepts text
'two viewers show two languages'
'renders the placeholder on the server when locale is set'                     // renderToString: placeholder, no 'Document viewer'
'shows a blank sheet status, then the sheet'                                   // interactiveSheets, locale 'de'
'adds no attribute without locale'                                             // no data-ov-locale and no lang anywhere in the container
```

- [ ] **Step 2:** Run it. Expected: FAIL. `locale` is unknown and nothing is translated.
- [ ] **Step 3:** Implement. In `tests/macro-source.test.tsx` lines 64 and 72, `getByRole('button', { name: 'Macros' })` becomes `await ui.findByRole(…)`, since the button now loads on demand.
- [ ] **Step 4:** Add `/src\/i18n\/(?!(?:say|fmt|react|en\/core)\.ts(?:$|\?))/` to `EAGER_FORBIDDEN`. In `ui-eager-graph.test.ts` pin that `load.ts`, `useText.ts`, `en/errors.ts` and `locales/de.ts` are forbidden, and the four named files are not.
- [ ] **Step 5:** Set `EAGER_BUDGET = 42800`. Replace the comment's paragraph on the current size with what this stage added, why it cannot load on demand, and that `say.ts`, `fmt.ts` and `en/core.ts` count here if `paint.ts` stops importing them. Correct "Node-zlib": the script runs under Bun, whose result differs.
- [ ] **Step 6:** Run `bunx tsc --noEmit`, the new test, `tests/macro-*.test.tsx`, `tests/ui-*.test.ts*`, `tests/paged-toolbar.test.tsx` and `tests/sheet-chunk-load-failure.test.tsx`; then the build and both bundle checks. Expected: all pass, at or below 42,800.
- [ ] **Step 7:** Commit: `feat(i18n): locale and messages on OfficeDoc`.

### Task 6: `<OfficeFile>` and `useOfficeFile`

**Files:** Modify `src/components/OfficeFile.tsx:28-34,83-95,116,160-176,262-276,320-343`. Test `tests/i18n-office-file.test.tsx`.

**Interfaces, consumed:** `requestText`, `textLoader` (Task 5); `Loaded.error`, `Loaded.notices` (Task 4).
**Produced:** `useOfficeFile` options gain `locale?` and `messages?`. The `error` and `ready` states gain `lang?: string`, the language `message` or `notices` is written in.

- With neither option set, state changes happen exactly when they do today.
- With either set, an error stays `loading` until `requestText` answers; the first answer shows it, and a late file replaces the English. The document becomes `ready` at once and its notices follow in a second state.
- Options are read when the file settles, through the existing `streamRef`, so the newest `locale` is used and a change never reopens the file.
- `<OfficeFile>` returns one tree, `<>{notice}{viewer}</>`, with or without notices. Today it returns the viewer alone when there are none, so a notice arriving later would remount it.
- `lang={state.lang}` goes on the error and on the notice line.
- The interactive sheet viewer lists load notices itself (`InteractiveSheetDoc.tsx:3011`). Apart from the macro notice (Task 5), those stay English until stage 2.

- [ ] **Step 1: Write the failing tests**

```ts
'shows a file error in German, with lang, and passes it to error={…}'
'an error stays loading until its text is ready'                               // loader held: no alert; released: German alert
'a stalled language file still shows the error, in English, after 3 s'         // Review Focus 3; no lang attribute
'an error uses the locale set while the file was opening'                      // Review Focus 4: ja → de before the rejection
'notices arrive after the document without remounting the viewer'              // Review Focus 2
  // a spreadsheet with a possibly-damaged diagnostic, loader held: canvas present, no notice; release: German notice, the same canvas element
'changing locale does not reopen the file'                                     // the source's stream is read once
'messages without locale overrides an error'                                   // messages={{ 'errors.unknownFile': 'Nope' }}
'without locale or messages the language code is never requested'              // textLoader.load not called, error and ready paths
```

- [ ] **Step 2:** Run it. Expected: FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run the new test, `tests/office-file-stream.test.tsx`, `tests/officefile-handle.test.tsx` and `tests/macro-notice*.test.tsx`, then the build and both bundle checks. Expected: pass, at or below 42,800.
- [ ] **Step 5:** Commit: `feat(i18n): file errors and load notices in the reader's language`.

### Task 7: Hand the text to painting and to the slideshow

**Files:** Modify `src/components/OfficeDoc.tsx` (`PageCanvas`, `present`, both `getPaintables` calls), `src/components/present.ts:167`. Test `tests/i18n-paint.test.tsx`.

**Interfaces, consumed:** `PaintOptions.text` (Task 2).
**Produced:** `PresentRequest.text?: TextSource`, which `startPresent` already hands on with the rest of the request. Stage 4 reads it.

- `OfficeDoc` passes a function over a ref, so a language change never lays the document out again.
- `PageCanvas` repaints when `useContext(TextContext)?.table` changes. It must not depend on the whole source: that is new on every render with inline `messages`.
- "Slideshow could not load. Reload to retry." on screen comes from `core.showFailed`; the error's own message stays English.

- [ ] **Step 1: Write the failing tests**

```ts
'repaints the refusal when the language arrives'        // blank, then German; getPaintables called once
'inline messages do not repaint pages'                  // 5 rerenders with a fresh literal: the paint count is unchanged
'a show that cannot load says so in German'             // showLoader rejects; the notice is German, the rejection's message is English
'the show receives the text it started with'            // showLoader's runShow mock gets text.tag 'de'
```

- [ ] **Step 2:** Run it. Expected: FAIL.
- [ ] **Step 3:** Implement.
- [ ] **Step 4:** Run the new test, `tests/slideshow-present.test.tsx` and `tests/paged-present-button.test.tsx`, then the build and both bundle checks. Expected: pass, about 42,715.
- [ ] **Step 5:** Commit: `feat(i18n): pages and slideshows take the interface text`.

### Task 8: Interface fonts, and documents that never change

**Files:** Modify `src/styles/officeview.css` (after the `:where([data-ov-theme-root])` token block). Test `tests/i18n-lang.test.tsx`.

| `data-ov-locale` | `--ov-font-family` |
|---|---|
| `zh-CN` | `"Noto Sans SC", Roboto, system-ui, sans-serif` |
| `zh-TW` | `"Noto Sans TC", Roboto, system-ui, sans-serif` |
| `zh-HK` | `"Noto Sans HK", "Noto Sans TC", Roboto, system-ui, sans-serif` |
| `ja` | `"Noto Sans JP", Roboto, system-ui, sans-serif` |
| `ko` | `"Noto Sans KR", Roboto, system-ui, sans-serif` |

Selectors are written `:where([data-ov-theme-root][data-ov-locale=ja])`: zero specificity, so a host's rule still wins,
and the start that `tests/setup/styles.ts` keeps for jsdom tests.

- [ ] **Step 1: Write the failing tests**

```ts
'each CJK locale sets its font list, and de, es and en-GB do not'
'a host rule on [data-ov-theme-root] still wins'
'no canvas has a different nearest lang with a locale'
  // docx, pptx, xlsx pages and the interactive sheet, each with and without locale="ja":
  // [...canvases].map(c => c.closest('[lang]')?.getAttribute('lang') ?? null) is equal
```

- [ ] **Step 2:** Run it. Expected: the first test fails. The third passes already and guards every later stage.
- [ ] **Step 3:** Implement, then run it with `tests/ui-theme-foundation.test.tsx`. Expected: PASS.
- [ ] **Step 4:** Commit: `feat(i18n): interface fonts per language`.

### Task 9: A test that finds untranslated text

**Files:** Create `tests/helpers/interface-literals.ts`, `tests/i18n-literals.test.ts`.

**Interfaces, produced:** `interfaceLiterals(file: string, source: string): { line: number; text: string }[]` and
`WAITING: readonly string[]`, the files not yet translated. Each later stage removes its files from `WAITING`.

It reads every `.ts` and `.tsx` file under `src/components`, `src/slideshow/player`, `src/slideshow/presenter` and
`packages/assistant/src/ui` with the TypeScript parser, and reports:

- JSX text with two or more letters in a row
- a string in `aria-label`, `title`, `placeholder`, `label`, `alt`, `aria-description`, `aria-valuetext` or `aria-roledescription`
- a string or template that reads as a sentence: a capitalised first word or three words, and no CSS or class syntax
- a use of `MACRO_NOTICE`, `LARGE_EXPORT_MESSAGE` or `COARSE_NOTICE`, which are English sentences behind a name

It skips imports, arguments of `console.*`, the message of a `new …Error(…)`, and strings compared with `.key`.

- [ ] **Step 1: Write the failing tests**

```ts
'finds each kind'        // one small source per bullet above, one finding each
'skips each exemption'   // one small source per exemption, no finding
'files outside WAITING have none'          // the failure message lists file:line and text
'every file in WAITING still has one'      // so the list can only shrink
```

- [ ] **Step 2:** Run it. Expected: FAIL.
- [ ] **Step 3:** Implement, and fill `WAITING` from what it reports. `OfficeDoc.tsx`, `OfficeFile.tsx` and `present.ts` must **not** be in it: this stage finished them.
- [ ] **Step 4:** Run it. Expected: PASS, in under 10 seconds.
- [ ] **Step 5:** Commit: `test(i18n): find interface text that is not translated`.

### Task 10: Everything together, evidence and the pull request

- [ ] **Step 1:** Under `## [Unreleased]`, `### Added` in `CHANGELOG.md`, say that `locale` and `messages` are experimental, name the nine locales, and say plainly that only file errors, load notices and loading text are translated so far. The README section waits for stage 6.
- [ ] **Step 2:** Run the full suite in three shards at once (`bunx vitest run --exclude 'tests/golden*.test.ts' --shard=N/3`), then `bun run test:server`, `bunx tsc --noEmit` and the server, scripts, omml and assistant type checks. Expected: all pass. The only existing test changed is `macro-source.test.tsx`, plus the additions to `ui-eager-graph.test.ts`.
- [ ] **Step 3:** Run the golden images on this Mac: `bunx vitest run tests/golden`. Expected: no image differs. CI skips them, so report this result in the pull request.
- [ ] **Step 4:** Use the `runtime-verify` skill in a real browser, in German, Japanese and Traditional Chinese: a `.docm` with its macro notice; a PDF renamed to `.docx`; a workbook opening in the interactive viewer; a language switch on a scrolled page. Check the scroll position stays and the console is clean.
- [ ] **Step 5:** Compare a built page of Japanese text with and without `locale="ja"` in Chrome. Expected: the page canvases are pixel-identical.
- [ ] **Step 6:** With the owner's go-ahead, open the pull request with the `evidence-pr` skill. Include the bundle numbers (local and CI), the message table above, and that all seven translated languages are drafts no native speaker has reviewed.

---

## Stages 1 to 6, outlined

Each plan starts with that stage's message table and tiers, for the owner to check before translation. Each stage adds
its area to `ViewerMessages`, fills all tables, takes its files off `WAITING`, adds nothing to `dist/index.js`, and
ends with Task 10's steps.

| Stage | Notes the plan must carry |
|---|---|
| 1. Pages | A script that writes the reviewers' side-by-side sheet for each language (key, English, translation, where it appears); later stages rerun it. American spelling in find and copy notices. `text` ids on `largeSource.ts` errors and stream session errors. `MacroPanel` and `MacroSource`. `printDocument.ts` and `streamText.ts` take text as an argument. Adds the 40%-longer test language and the browser run at 375 px and desktop widths, which every later stage reuses. |
| 2. Sheets | The largest (512 strings); split its plan if the message table shows two natural halves. American spelling in sheet notices. `cf/describe.ts` returns facts. `sheetTiles.ts`, `workerViewport.ts`, `renderViewport.ts`, and `sheetAssets.ts:383` for the painted refusal. Worker errors carry `text`, and the reply-size accounting counts it. Saved-values and AlternateContent notices. |
| 3. Pivots | After stage 2, since both edit `InteractiveSheetDoc.tsx`. Its message table is the longest: refusals and slicer announcements are made outside the interface folders. |
| 4. Slideshow | Reads `PresentRequest.text`. Presenter View's own React root, popup title and theme roots (`window.ts:75`, `PresenterView.tsx:359`). Menus and notices built without React, local and streamed. `lang` on labels only. |
| 5. Assistant | Its own tables, props and release. The build check allows exactly its language files. Follows `data-ov-locale` on the viewer it is attached to. |
| 6. Release | README section with a status per language, review fixes received by then, and the experimental label removed. |
