# Chinese, Japanese and Korean fonts on the streaming server: Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** With Noto CJK installed, the streaming server draws each file's Chinese, Japanese and Korean text in the right regional shapes and in serif or sans as the file asks.

**Architecture:** A new table (`cjk-fonts.ts`) turns a font name into a language and a style. The context view that already rewrites font names (`pinFonts`) also adds the Noto family and sets the canvas language. Each file's default is read once at open (`cjk-document.ts`) and is in force, through `AsyncLocalStorage`, for every layout and paint of that file. (Checked on Bun 1.4.5: four interleaved scopes kept their value across zip reads, timers and message ports, 228 of 228 checks.)

**Tech Stack:** TypeScript, Bun 1.4.5 (`bun test`), `@napi-rs/canvas` 1.2.1, GitHub Actions. No new npm dependency. CI installs the Debian package `fonts-noto-cjk`.

**Spec:** `docs/superpowers/specs/2026-12-29-server-cjk-fonts-design.md`, approved 2026-12-29 with its optional section 4.

## Decisions for the owner

The design left these open, or reading the code changed them. Approving the plan accepts them.

| # | Question | Proposal | Why |
|---|---|---|---|
| 1 | A PowerPoint run marked `en-US` that holds Chinese text. **Changes the design** | Only a Chinese, Japanese or Korean run language decides the region. Any other falls through to the font's name, then `LANG` | The design says the run's language wins, "unchanged". English says nothing about a region, so the font's name is the better evidence |
| 2 | Where the Noto name goes in the font list. **May change the design** | Last, so Latin letters keep today's font. If the server's own `sans-serif` already is Noto Sans CJK, before the generic family instead | On macOS, last place draws Chinese in serif and leaves Latin letters identical. Linux is not tested. A slim server with only Noto installed probably takes the second path; there, Latin letters set in a serif Asian font change from Noto Sans to Noto Serif. The design said they should not change. Task 0 settles it |
| 3 | Visible marks (watermarks) | Drawn exactly as today, outside the file's language | Mark detection compares shapes |
| 4 | Language in recorded drawing commands | Not recorded by this feature | After Task 5, commands never carry Chinese, Japanese or Korean text, so recorded streams stay byte-identical |

## Global Constraints

- Server only: no change under `src/`. The browser viewer and its reference pictures do not move.
- Language order, first match: PowerPoint run language (when Chinese, Japanese or Korean); named font; the file's default Asian font; server `LANG`; the file's own language settings; otherwise the value the painter set.
- The five languages are `zh-CN`, `zh-TW`, `zh-HK`, `ja-JP`, `ko-KR`. The two families are `Noto Sans CJK JP` and `Noto Serif CJK JP` (Skia lists only the JP names; the canvas language picks the region).
- The file's own font stays first in the list.
- Without Noto CJK installed, Linux pictures are identical to today's.
- `show=pack-only/1` becomes `show=pack-only/2`.
- Existing server reference pictures and command streams do not change for files without Asian text.
- Noto CJK is not shipped in the package or in `fontpack/`.
- Commit by path; never `-a`. Push or open a pull request only when the owner says so. Ask before downloading a container image or font package.

## Review Focus

1. **A file listing the same font twice through nested views** (the slideshow wraps an already pinned canvas): the Noto name appears once and the language is the same. Task 2.
2. **A canvas resized or restored between two texts:** the language never leaks from the earlier text. Task 2.
3. **Two files of different regions open in one worker, with interleaved work:** each keeps its own default. Task 4.
4. **A file with broken or missing styles, theme or settings:** it opens as today, with no default. Task 3.
5. **A sheet scrolled as tiles and the same sheet printed:** same region and style in both. Task 6.

## Files

| File | Change |
|---|---|
| `server/src/cjk-fonts.ts` | New: the font table, language names, the order of step 3, "does this text need a CJK font" |
| `server/src/cjk-document.ts` | New: a file's defaults, and the scope that carries them |
| `server/src/fonts.ts` | `pinFonts` adds the family and sets the language; `facesUsed` looks at the text |
| `server/src/backend.ts` | A pinned canvas forgets its language state when resized |
| `server/src/render.ts` | Reads the defaults at open, runs each job in scope, fingerprint |
| `server/src/mark/visible.ts` | Marks paint outside the scope |
| `server/test/cjk-*.test.ts`, `server/test/fixtures/cjk-files.ts` | New tests and small generated files |
| `.github/workflows/ci.yml` | New job `server-cjk` |
| `server/README.md`, `docs/validation/server-cjk-fonts.md` | Install line, `LANG`, measured results |

---

### Task 0: Settle the font order on Linux

No product code. Scripts stay in the scratch folder. *Ask the owner before downloading the container image and packages.*

- [ ] **Step 1: Probe** in a Linux container with the font pack registered, in three setups: `fonts-noto-cjk` only; with `fonts-dejavu-core` too; neither. For `"Missing", sans-serif` and `"Missing", "Liberation Sans"`, with the Noto Serif name last and before the generic, record: is `骨` serif; does `Ag 0123` keep its picture and width; does `Ag` in `sans-serif` equal `Ag` in Noto Sans CJK JP.
- [ ] **Step 2: Symbols.** In the same setups, draw and measure `English 12`, `✓`, `①`, `■`, `→`, `★` in Calibri and in `"Missing", sans-serif` under each of the five languages and `inherit`. (On macOS all are identical.) If any differs, the file and server defaults apply only while drawing or measuring text that `needsCjkFont`: `pinFonts` then also wraps `fillText`, `strokeText` and `measureText`.
- [ ] **Step 3: `LANG`.** Under `LANG=ja_JP.UTF-8` with `LC_ALL` or `LC_CTYPE` set to `zh_CN.UTF-8`, see which one `inherit` follows. `serverLanguage` reads the variables in that same order.
- [ ] **Step 4: Record** the results in `docs/validation/server-cjk-fonts.md`. Correct decision 2, the expected strings of Task 2 and the design to match. Commit by path. If neither place gives serif Chinese in the Noto-only setup, stop and ask the owner.

### Task 1: The font table and the language order

**Files:** Create `server/src/cjk-fonts.ts`; test `server/test/cjk-fonts.test.ts`.

**Interfaces, produces:**

```ts
export type CjkLanguage = 'zh-CN' | 'zh-TW' | 'zh-HK' | 'ja-JP' | 'ko-KR'
export interface CjkFont { language: CjkLanguage; style: 'serif' | 'sans' }
export interface CjkDefaults { font?: CjkLanguage; setting?: CjkLanguage }
export const CJK_TABLE_VERSION = 1
export const NOTO = { serif: 'Noto Serif CJK JP', sans: 'Noto Sans CJK JP' } as const
export function cjkFont(family: string | undefined): CjkFont | undefined
export function cjkLanguage(tag: string | undefined): CjkLanguage | undefined   // BCP 47 or POSIX
export function serverLanguage(env?: { LANG?: string }): CjkLanguage | undefined // default process.env, read per call
export function chooseLanguage(o: { requested: string; font?: CjkFont; file?: CjkDefaults; server?: CjkLanguage }): string
export function needsCjkFont(text: string): boolean
```

- [ ] **Step 1: Write the failing tests**

```ts
it.each([
  ['SimSun', 'zh-CN', 'serif'], ['宋体', 'zh-CN', 'serif'], ['新宋体', 'zh-CN', 'serif'], ['仿宋', 'zh-CN', 'serif'], ['楷体', 'zh-CN', 'serif'],
  ['Microsoft YaHei', 'zh-CN', 'sans'], ['微软雅黑', 'zh-CN', 'sans'], ['黑体', 'zh-CN', 'sans'], ['等线', 'zh-CN', 'sans'], ['PingFang SC', 'zh-CN', 'sans'],
  ['PMingLiU', 'zh-TW', 'serif'], ['新細明體', 'zh-TW', 'serif'], ['細明體', 'zh-TW', 'serif'], ['標楷體', 'zh-TW', 'serif'], ['微軟正黑體', 'zh-TW', 'sans'],
  ['MingLiU_HKSCS', 'zh-HK', 'serif'], ['細明體_HKSCS', 'zh-HK', 'serif'], ['PingFang HK', 'zh-HK', 'sans'],
  ['MS Mincho', 'ja-JP', 'serif'], ['ＭＳ 明朝', 'ja-JP', 'serif'], ['ＭＳ Ｐ明朝', 'ja-JP', 'serif'], ['游明朝', 'ja-JP', 'serif'],
  ['ＭＳ Ｐゴシック', 'ja-JP', 'sans'], ['MS UI Gothic', 'ja-JP', 'sans'], ['游ゴシック', 'ja-JP', 'sans'], ['メイリオ', 'ja-JP', 'sans'],
  ['Batang', 'ko-KR', 'serif'], ['바탕', 'ko-KR', 'serif'], ['바탕체', 'ko-KR', 'serif'], ['궁서', 'ko-KR', 'serif'], ['맑은 고딕', 'ko-KR', 'sans'], ['굴림', 'ko-KR', 'sans'], ['돋움', 'ko-KR', 'sans'],
  ['Noto Serif CJK TC', 'zh-TW', 'serif'], ['Source Han Sans K', 'ko-KR', 'sans'], ['@simsun', 'zh-CN', 'serif'],
])('%s', (name, language, style) => expect(cjkFont(name)).toEqual({ language, style }))
it('knows no other font', () => { for (const n of ['Calibri', 'Arial', 'sans-serif', '', undefined]) expect(cjkFont(n)).toBeUndefined() })
it('reads language names', () => {
  const of = (...t: string[]) => t.map(cjkLanguage)
  expect(of('zh', 'zh-Hans', 'zh_SG', 'zh-CN')).toEqual(['zh-CN', 'zh-CN', 'zh-CN', 'zh-CN'])
  expect(of('zh_TW.UTF-8', 'zh-Hant', 'zh-Hant-HK', 'zh-MO')).toEqual(['zh-TW', 'zh-TW', 'zh-HK', 'zh-HK'])
  expect(of('ja', 'ja_JP.eucJP', 'ko-KR')).toEqual(['ja-JP', 'ja-JP', 'ko-KR'])
  expect(of('en-US', 'C.UTF-8', 'inherit', '')).toEqual([undefined, undefined, undefined, undefined])
})
it('takes the first evidence in the design order', () => {
  const font = { language: 'ja-JP', style: 'serif' } as const, file = { font: 'zh-TW', setting: 'zh-CN' } as const, server = 'ko-KR' as const
  expect(chooseLanguage({ requested: 'zh-HK', font, file, server })).toBe('zh-HK')
  expect(chooseLanguage({ requested: 'en-US', font, file, server })).toBe('ja-JP')
  expect(chooseLanguage({ requested: 'inherit', file, server })).toBe('zh-TW')
  expect(chooseLanguage({ requested: 'inherit', file: { setting: 'zh-CN' }, server })).toBe('ko-KR')
  expect(chooseLanguage({ requested: 'inherit', file: { setting: 'zh-CN' } })).toBe('zh-CN')
  expect(chooseLanguage({ requested: 'en-US' })).toBe('en-US')
  expect(chooseLanguage({ requested: 'inherit' })).toBe('inherit')
})
it('finds text the font pack cannot draw', () => {
  for (const t of ['a直', 'かな', '한국', 'ㄅ', '。', 'Ａ', '𠀋']) expect(needsCjkFont(t)).toBe(true)
  for (const t of ['', 'Größe', '“quoted” – 1…', 'ไทย', 'עברית']) expect(needsCjkFont(t)).toBe(false)
})
```

- [ ] **Step 2:** `cd server && bun test ./test/cjk-fonts.test.ts`. Expected: FAIL, cannot find `../src/cjk-fonts`.
- [ ] **Step 3: Implement.** Compare names after NFKC, lower case and removing a leading `@`. List every family in the design's table with the native names tested above, plus `Songti SC/TC`, `Hiragino Mincho ProN/Pro`, `Hiragino Kaku Gothic ProN/Pro`, `Hiragino Sans`, and the Noto and Source Han names of all five regions. `needsCjkFont` asks `isEastAsianScript` from `src/docx/east-asian.ts` for each code point. A tag it cannot parse returns undefined.
- [ ] **Step 4:** Run step 2 again. Expected: PASS.
- [ ] **Step 5: Commit** both files: `feat(server): table of Chinese, Japanese and Korean fonts`.

### Task 2: Setting a font also sets the family and language

**Files:** Modify `server/src/fonts.ts` (`pinFontString`, `pinFonts`), `server/src/backend.ts` (`pinCanvas`). Create `server/src/cjk-document.ts` (scope only). Test: `server/test/cjk-pin.test.ts`.

**Interfaces**
- Consumes: Task 1.
- Produces:

```ts
// cjk-document.ts
export function inDocument<T>(defaults: CjkDefaults | undefined, fn: () => T): T   // AsyncLocalStorage.run
export function currentDefaults(): CjkDefaults | undefined
// fonts.ts: `language: false` rewrites names but leaves `lang` as the painter sets it (recorded contexts)
export function pinFonts<T extends object>(ctx: T, pack: Pack, o?: { packOnly?: boolean; language?: boolean }): T
export function resetPinned(view: object): void   // forget the requested language and the save stack
```

- [ ] **Step 1: Write the failing tests.** `ctxOf(pin)` returns `pinCanvas(createCanvas(50, 50), pack, pin).getContext('2d')`; `lang(x)` reads the native context's language through a second reference taken before pinning.

```ts
it('adds the Noto family last, once', () => {
  expect(pinFontString('12pt "SimSun", sans-serif', pack)).toBe('12pt "SimSun", sans-serif, "Noto Serif CJK JP"')
  expect(pinFontString('12pt "Meiryo"', pack)).toBe('12pt "Meiryo", "Noto Sans CJK JP"')
  const once = pinFontString('12pt "SimSun", Calibri', pack)
  expect(pinFontString(once, pack)).toBe(once)
  expect(pinFontString('12pt Calibri, SimSun', pack)).toBe('12pt "Carlito", SimSun')   // the first family decides
})
it('keeps the Noto family in a slideshow', () => {
  expect(pinFontString('12pt "PMingLiU", serif', pack, { packOnly: true })).toBe('12pt "Liberation Serif", "Noto Serif CJK JP"')
  expect(pinFontString('12pt "PMingLiU"', pack, { packOnly: true })).toBe('12pt "Liberation Sans", "Noto Serif CJK JP"')
})
it('sets the language of the named font, and drops it with the next font', () => {
  x.font = '12pt "MS Mincho"'; expect(lang(x)).toBe('ja-JP')
  x.font = '12pt Calibri'; expect(lang(x)).toBe('inherit')
})
it('a run language set after the font wins only when it is Chinese, Japanese or Korean', () => {
  x.font = '12pt "MS Mincho"'; x.lang = 'zh-TW'; expect(lang(x)).toBe('zh-TW')
  x.lang = 'en-US'; expect(lang(x)).toBe('ja-JP')
  x.font = '12pt Calibri'; expect(lang(x)).toBe('en-US')
})
it('save, restore, reset and resizing keep the two in step', () => {
  x.font = '12pt Calibri'; x.lang = 'ko-KR'; x.save(); x.lang = 'zh-CN'; x.restore()
  x.font = '13pt Calibri'; expect(lang(x)).toBe('ko-KR')
  x.reset(); x.font = '12pt Calibri'; expect(lang(x)).toBe('inherit')
  x.lang = 'ko-KR'; x.save(); canvas.width = 60; x.font = '12pt Calibri'; expect(lang(x)).toBe('inherit')
  x.restore(); x.font = '12pt Calibri'; expect(lang(x)).toBe('inherit')
})
it('uses the file default inside its scope only', () => {
  inDocument({ font: 'zh-TW' }, () => { x.font = '12pt Calibri'; expect(lang(x)).toBe('zh-TW') })
  x.font = '12pt Calibri'; expect(lang(x)).toBe('inherit')
})
it('a view over a pinned view gives the same result as one', () => {
  const nested = pinFonts(x, pack, { packOnly: true }); nested.font = '12pt "Batang"'
  expect(x.font.match(/Noto Serif CJK JP/g)).toHaveLength(1); expect(lang(x)).toBe('ko-KR')
})
it('a measuring context copied from a painting one resolves alike', () => {
  x.font = '12pt "MS Mincho"'; x.lang = 'en-US'
  y.font = x.font; y.lang = x.lang
  expect([y.font, lang(y)]).toEqual([x.font, lang(x)])
})
it('also in a slideshow, where the file’s font name is dropped from the string', () => {
  sx.font = '12pt "Batang"'; sy.font = sx.font; sy.lang = sx.lang   // two packOnly contexts
  expect([sy.font, lang(sy)]).toEqual([sx.font, 'ko-KR'])
})
it('language: false leaves the language alone', () => {
  const v = pinFonts(native, pack, { language: false }); v.font = '12pt "MS Mincho"'
  expect(native.lang).toBe('inherit')
})
```

Run the file with `LANG=en_US.UTF-8`, and add one case under a stubbed `process.env.LANG = 'ko_KR.UTF-8'` (restored afterwards): Calibri gives `ko-KR`.

- [ ] **Step 2:** `cd server && LANG=en_US.UTF-8 bun test ./test/cjk-pin.test.ts`. Expected: FAIL on the first assertion (no Noto family).
- [ ] **Step 3: Implement.** The view keeps the requested language and a stack of them: `save` pushes, `restore` pops when the stack is not empty, `reset` clears. Setting `font` or `lang` applies `chooseLanguage` and writes the native language only when it differs. Reading `lang` returns the language in force, not the requested one: `createLocalTextMeasurer` copies `font` and `lang` to a second context, and a slideshow's font string no longer names the file's font. `pinCanvas` puts `width` and `height` accessors on the canvas that write through to the native ones and then call `resetPinned`.
- [ ] **Step 4:** Run step 2, then `bun test ./test/fonts.test.ts ./test/show-build.test.ts`. Expected: PASS, with no expected value edited.
- [ ] **Step 5: Commit** by path: `feat(server): pick region and serif style with the font`.

### Task 3: A file's own defaults

**Files:** Modify `server/src/cjk-document.ts`. Create `server/test/fixtures/cjk-files.ts`; test `server/test/cjk-document.test.ts`.

**Interfaces**
- Consumes: `cjkFont`, `cjkLanguage`; `readTheme`, `styleContext`, `readRunProperties` from `src/docx/styles.ts`.
- Produces: `readCjkDefaults(pkg: OfficePackage, format: 'docx' | 'xlsx' | 'pptx'): Promise<CjkDefaults>`; fixtures

```ts
type Line = { font: string; text: string }
cjkDocx(o: { lines: Line[]; defaultFont?: string; themeFont?: string; themeLang?: string; defaultLang?: string }): Promise<Uint8Array>
cjkXlsx(o: { lines: Line[]; defaultFont?: string; charset?: number }): Promise<Uint8Array>
cjkPptx(o: { lines: Array<Line & { lang?: string }> }): Promise<Uint8Array>   // built on flyInDeck()
```

In `cjkDocx`, a line sets `w:eastAsia` to its font and `w:ascii`/`w:hAnsi` to Calibri.

- [ ] **Step 1: Write the failing tests**

```ts
it.each([
  ['document default', { defaultFont: 'MS Mincho' }, { font: 'ja-JP' }],
  ['theme', { themeFont: '新細明體' }, { font: 'zh-TW' }],
  ['default before theme', { defaultFont: '바탕', themeFont: '新細明體' }, { font: 'ko-KR' }],
  ['theme language before default language', { themeLang: 'ja-JP', defaultLang: 'zh-CN' }, { setting: 'ja-JP' }],
  ['default language', { defaultLang: 'zh-TW' }, { setting: 'zh-TW' }],
  ['font and setting both', { defaultFont: 'SimSun', themeLang: 'ja-JP' }, { font: 'zh-CN', setting: 'ja-JP' }],
  ['none', {}, {}],
])('Word: %s', async (_n, o, want) => expect(await defaultsOf(await cjkDocx({ lines: [], ...o }))).toEqual(want))
it.each([
  [{ defaultFont: '新細明體' }, { font: 'zh-TW' }], [{ defaultFont: 'Calibri', charset: 128 }, { setting: 'ja-JP' }],
  [{ defaultFont: 'Calibri', charset: 129 }, { setting: 'ko-KR' }], [{ defaultFont: 'Calibri', charset: 134 }, { setting: 'zh-CN' }],
  [{ defaultFont: 'Calibri', charset: 136 }, { setting: 'zh-TW' }], [{ defaultFont: 'Calibri', charset: 0 }, {}],
])('Excel: %o', async (o, want) => expect(await defaultsOf(await cjkXlsx({ lines: [], ...o }))).toEqual(want))
it('PowerPoint has none', async () => expect(await defaultsOf(await cjkPptx({ lines: [] }))).toEqual({}))
```

`defaultsOf` admits the bytes, projects them under **`visible-only`** and calls `readCjkDefaults`, so a part the policy removes shows up here. Also test: a file with no styles part, no settings part, and a `word/settings.xml` holding `<broken` each give `{}` and do not throw.

- [ ] **Step 2:** `cd server && bun test ./test/cjk-document.test.ts`. Expected: FAIL, `readCjkDefaults` is not exported.
- [ ] **Step 3: Implement.** Word: `w:rFonts` of the run defaults through `readRunProperties(...).runFonts?.eastAsia`; if that names no listed font, the theme's `minorEastAsia`. Settings: `w:themeFontLang/@w:eastAsia`, then `w:lang/@w:eastAsia` of the run defaults (`w:val` is the Latin language and is not read). Find theme and settings through the document's relationships, as `parseDocx` does. Excel: the first `font` of `xl/styles.xml`. Each part is read separately; a part that cannot be read counts as absent.
- [ ] **Step 4:** Run step 2. Expected: PASS.
- [ ] **Step 5: Commit** by path: `feat(server): read a file's default Asian font and language`.

### Task 4: Every layout and paint uses the file's defaults

**Files:** Modify `server/src/render.ts`, `server/src/mark/visible.ts`. Test: `server/test/cjk-host.test.ts`.

**Interfaces**
- Consumes: `inDocument`, `readCjkDefaults`, `serverLanguage`, `CJK_TABLE_VERSION`, the fixtures.
- Produces: `OpenDoc.cjk: CjkDefaults`; `private inDoc<T>(docKey: string, fn: () => T): T` on `DocumentHost` (runs `fn` unscoped for an unknown key, so refusals stay the same).

- [ ] **Step 1: Write the failing tests.** `spyBackend()` wraps `serverBackend()` and records `[text, native lang]` for each `fillText` and `measureText`. All run with `LANG=en_US.UTF-8`.

```ts
const calibri = [{ font: 'Calibri', text: '直接' }]
it('lays out and paints Word text in the default font’s language', …)       // cjkDocx({ lines: calibri, defaultFont: 'MS Mincho' }): every '直' call is ja-JP, measured and painted
it('does the same for Excel units, tiles, find and fit', …)                 // cjkXlsx({ lines: calibri, defaultFont: '新細明體' }): zh-TW in render, renderTile and sheetText
it('does the same for print and commands', …)                              // the calls printing makes, and projection 'commands'
it('PowerPoint: run language, then font; also in the show plan', …)          // lines: { font: 'MS Mincho', lang: 'zh-TW' } gives zh-TW; { font: 'MS Mincho', lang: 'en-US' } gives ja-JP; checked in render and showPlan
it('two files interleaved keep their own', async () => {                     // Japanese and Taiwanese files: Promise.all of open, then of 5 alternating renderTile calls
  …; expect(new Set(langsOf(japanese))).toEqual(new Set(['ja-JP'])); expect(new Set(langsOf(taiwan))).toEqual(new Set(['zh-TW']))
})
it('marks are painted outside the file’s language', …)                       // mark text calls have lang 'inherit', in render, renderTile, notes and showPlan
it('the fingerprint follows LANG only when it is Chinese, Japanese or Korean', () => {
  const at = (LANG: string) => withLang(LANG, () => layoutFingerprint('visible-only@1'))
  expect(at('ja_JP.UTF-8')).not.toBe(at('ko_KR.UTF-8')); expect(at('en_US.UTF-8')).toBe(at('C'))
})
it('a pool worker computes the same fingerprint as the main thread', …)       // open through the pool under LANG=ja_JP.UTF-8 and compare with layoutFingerprint()
it('recorded commands of an English file do not depend on its settings', …)   // cjkDocx English text, with and without themeLang 'zh-CN': equal ops bytes
```

Two more cases, because a silent loss here shows only as a wrong region or a moved line:

- *Interleaving* also covers two Word opens (they measure while building pages) and `sheetText`, not only tiles.
- *English files stay the same:* a page with `English 12 ✓ ① ■ → ★`, with and without `themeLang: 'zh-CN'` and with `defaultFont: 'SimSun'`, gives equal PNG bytes and equal measured widths.

- [ ] **Step 2:** `cd server && LANG=en_US.UTF-8 bun test ./test/cjk-host.test.ts`. Expected: FAIL, languages are `inherit`.
- [ ] **Step 3: Implement.**
  - In `open`, call `readCjkDefaults(projected.pkg, format)` after the parse and before both `dropCache` and `getPaintables`, then run the rest of the open in scope.
  - Wrap the bodies of the public jobs that lay out, measure or paint: `ensurePaintables`, `render`, `text`, `renderTile`, `sheetSnapshot`, `sheetText`, `sheetView`, `sheetViewPrep`, `sheetLayout`, `showPlan`, `showTrack`, `showMorph`, `showMorphReference`, `notes`.
  - In `recordCommands`, pin the recorder's context with `{ language: false }`; its backing canvas is pinned already and measures in the right language.
  - `paintMark` and `paintMarkRegion` run their bodies in `inDocument(undefined, …)`. When the mark text needs a CJK font, `LANG` decides, as today.
  - Fingerprint: append `cjk=${CJK_TABLE_VERSION};lang=${serverLanguage() ?? 'none'}` and change the marker to `show=pack-only/2`.
- [ ] **Step 4:** Run step 2, then `bun test ./test/render.test.ts ./test/render-determinism.test.ts ./test/sheet-tile.test.ts ./test/mark-golden.test.ts ./test/trace.test.ts ./test/omml.test.ts ./test/render-xml-seed.test.ts ./test/policy-xml-seed.test.ts ./test/policy-zip-reuse.test.ts ./test/sheet-open-lazy-parse.test.ts ./test/tiles-open-shared-styles.test.ts`. Expected: PASS, with no reference picture updated.
- [ ] **Step 5: Commit** by path: `feat(server): use each file's Asian font everywhere it is drawn`.

### Task 5: Relaxed sessions send an image when the pack cannot draw the text

**Files:** Modify `server/src/fonts.ts` (`facesUsed`). Test: `server/test/fonts.test.ts`, `server/test/cjk-host.test.ts`.

- [ ] **Step 1: Write the failing tests**

```ts
it('text the pack cannot draw is not pinned', () => {
  const use = (t: string) => facesUsed(record((c) => { c.font = '12pt Calibri'; c.fillText(t, 1, 20) }), pack)
  expect(use('直接')).toEqual({ faces: [], unpinned: ['12pt Calibri'] })
  expect(use('Größe')).toEqual({ faces: ['carlito-regular'], unpinned: [] })
})
```

In `cjk-host.test.ts`, with `projection: 'commands'`: a Word page with `直接` in Calibri returns `kind: 'raster'`, `fallback: 'face-missing'`; the same page with `Direct` returns `kind: 'commands'`.

- [ ] **Step 2:** Run both files. Expected: the new cases FAIL (`faces: ['carlito-regular']`; `kind: 'commands'`).
- [ ] **Step 3: Implement** in the `GLYPH_RUN` branch: a run whose text `needsCjkFont` adds its font to `unpinned`. Text that is only spaces or Latin is judged as today.
- [ ] **Step 4:** Run both files and `bun test ./test/render.test.ts ./test/ops.test.ts`. Expected: PASS.
- [ ] **Step 5: Commit** by path: `fix(server): send an image when the font pack cannot draw the text`.

### Task 6: Check real glyphs with Noto, here and in CI

**Files:** Create `server/test/cjk-glyphs.test.ts`. Modify `server/src/fonts.ts`, `.github/workflows/ci.yml`.

- [ ] **Step 1: Write the tests.** The file runs only with `OV_CJK_REQUIRED=1`, and then fails if the two Noto families are missing; otherwise it reports one skipped test. Setup splits `NotoSansCJK-Regular.ttc` and `NotoSerifCJK-Regular.ttc` into single fonts in a temporary folder and registers each under its own `REF…` name, so the references owe nothing to name matching or language (method: scratch `noto/proto/ref.ts`).
  - *Characters:* from `直骨令海角述逸化返曜次平今`, keep those whose five region pictures differ, pair by pair, across the kept set, in both styles. Assert that every pair of regions is told apart by at least one; pin the kept list in the test. If a pair is not covered, extend the candidates before going on.
  - *Glyphs, on a bare canvas:* laid-out text sits at fractional positions, so page pixels cannot be compared with a reference. Instead, collect the exact font string and language that each `fillText` of an Asian line carries, with Task 4's spy, for five languages × Word, Excel unit, Excel tile, PowerPoint and slideshow, each with a serif line, a sans line and a Calibri line under the file default (for PowerPoint, the run's language). Draw each kept character with each collected pair at (10, 80) and 80 px on a bare canvas; it equals its reference.
  - *Latin:* `Ag 0123` set in SimSun and in MS Mincho: widths and pictures as Task 0 recorded for the setup.
  - *English file:* Task 4's symbol page, again, with Noto installed.
  - *Bold:* bold SimSun text differs from regular, and is not blank.
- [ ] **Step 2: Run in Task 0's container**, with Noto alone and with DejaVu added. Expected: PASS, unless Task 0 chose the second path of decision 2; then the serif cases FAIL with Noto alone.
- [ ] **Step 3: Implement that path if Task 0 chose it.** Once per process, compare the picture of `Ag` in `sans-serif` with `Ag` in `Noto Sans CJK JP`. If equal, put the Noto family before the first generic family instead of last. Repeating `pinFontString` must still change nothing.
- [ ] **Step 4:** Run both setups again, each under `LANG=ja_JP.UTF-8` and `LANG=ko_KR.UTF-8`. Expected: PASS four times.
- [ ] **Step 5: Without Noto:** in a container with no CJK font, draw the 15 fixture pages with this branch and with `origin/main`. Expected: identical pictures.
- [ ] **Step 6: Add the CI job** `server-cjk`: the `server` job's checkout, system libraries, Bun and install steps, then `sudo apt-get install -y fonts-noto-cjk`, then one step per `LANG` value running `OV_CJK_REQUIRED=1 bun test ./test/cjk-glyphs.test.ts` in `server`. Timeout 10 minutes. It needs no corpus and no ffmpeg. The three `server` shards stay without Noto, so their pictures do not move.
- [ ] **Step 7: Commit** by path: `test(server): check regional glyphs against Noto`.

### Task 7: Documentation, whole-server check and full suites

**Files:** Modify `server/README.md`. Create `docs/validation/server-cjk-fonts.md`.

- [ ] **Step 1: README.** A section "Chinese, Japanese and Korean text": `apt-get install -y fonts-noto-cjk`; what happens without it (empty boxes); what decides the region, in order; that `LANG` serves text the file says nothing about and that changing it changes the layout fingerprint, so older marked pages re-render differently in `trace`. Correct the slideshow "Fonts" paragraph: Asian text is the exception to "never a host face".
- [ ] **Step 2: Whole server, by hand.** In a container with Noto, on arm64 and on x64 (emulated is enough), serve the fixtures and open them in a browser: Word, Excel with scrolling, PowerPoint with its slideshow and notes, and print, in a protected and a relaxed session. Save screenshots under `.claude/evidence/` and look at each one.
- [ ] **Step 3: Speed.** Time 50 tile renders of the 500 × 100 grid and one Word open, on this branch and on `origin/main`, three runs each. Expected: medians within 5 %. If not, find the cause before going on.
- [ ] **Step 4: Validation note.** Setups, results, the line shifts of Japanese and Korean Word pages, and what was not checked.
- [ ] **Step 5: Full checks,** in parallel parts: `bunx tsc --noEmit`; `bun run typecheck:server`; `bunx vitest run`; `bun scripts/server-test-shard.ts 1 2` and `2 2`. Expected: all pass. Report any failure by name, with the same test's result on `origin/main`.
- [ ] **Step 6: Commit** by path: `docs(server): installing and choosing Asian fonts`.

After Task 7: one fresh review of the whole branch and fix its important findings. When the owner says to push, the pull request goes through the evidence-pr skill.

## What this plan does not do

- Read `w:lang` per Word run (approach B). A Japanese file set wholly in Calibri still follows its default font or `LANG`.
- Ship or download Noto, or give KaiTi and similar fonts a style of their own.
- Compare line breaks with real Office.
- Cover other scripts the pack cannot draw, such as Thai, in relaxed sessions.
