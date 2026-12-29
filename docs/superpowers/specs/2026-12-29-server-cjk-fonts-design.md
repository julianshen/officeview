# Chinese, Japanese and Korean fonts on the streaming server: design

Status: waiting for the owner's approval. Measured on 2026-12-29 in Debian containers (arm64, `@napi-rs/canvas` 1.2.1,
`fonts-noto-cjk`). Code references are to `origin/main` at `147a85bd`. Every choice below is **proposed** by the author.

## Intent

With Noto CJK installed, the server draws Chinese, Japanese and Korean text instead of empty boxes. Two things are still
wrong, and this work fixes them:

1. **Regional shapes.** 直, 骨 and 令 are drawn differently in each region. Word and Excel pages follow the server's `LANG`,
   whatever the file says. One server cannot serve Taiwan and Japan correctly.
2. **Serif fonts.** Text in 新細明體, SimSun, MS Mincho or Batang is drawn in a sans style.

It also closes a gap found while measuring (see "Relaxed sessions").

**Not goals:** the browser viewer without a server; matching Office's exact letterforms; vertical text; shipping Noto CJK
inside our package (about 90 MB).

## What was measured

Each result was compared with reference glyphs cut from the Noto files themselves, not judged by eye.

- The canvas language (`ctx.lang`) picks the region. It wins over the region in a font's name: with `LANG=ja_JP`, asking for
  "Noto Serif CJK TC" gives Japanese shapes. Naming a regional font is therefore not enough.
- The font name picks serif or sans. A Noto name placed behind a missing font is used.
- Han, kana and Hangul have the same widths in every region. Some punctuation does not, so text must be measured with the
  same language it is painted in.
- A prototype that sets both, run with `LANG=ko_KR`, gave the right region and style for named fonts in Word, Excel,
  PowerPoint and a slideshow's first frame. Text in Calibri still needed a default for the whole file.

## Approaches

| | How | Trade-off |
|---|---|---|
| **A. Font name, then a file default (recommended)** | Where the server already rewrites font names (`pinFonts`), look the name up in a table that gives style and region. Text in other fonts uses the file's default language. | Small, server only. Misses a Calibri run whose language differs from the rest of its file. |
| B. Language on every run | Read `w:lang` for each Word run and carry it through layout and painting. | Most exact for Word, and helps the browser viewer. Touches the shared painter and its reference pictures, and does nothing for Excel, which stores no language per cell. |
| C. `LANG` only | No code; document the setting. | One region per server, and serif stays wrong. |

A can grow into B later: a run's own language would simply win over the file's default, as it does for PowerPoint today.

## Design

**1. A font table** in a new file, `server/src/cjk-fonts.ts`. It maps a family name to a style and a language. Matching
ignores case and a leading `@`, and accepts English and native names.

| Language | Serif | Sans |
|---|---|---|
| `zh-CN` | SimSun, NSimSun, FangSong, KaiTi, Songti SC | Microsoft YaHei, SimHei, DengXian, PingFang SC |
| `zh-TW` | PMingLiU, MingLiU, DFKai-SB, Songti TC | Microsoft JhengHei, PingFang TC |
| `zh-HK` | MingLiU_HKSCS, PMingLiU_HKSCS | PingFang HK |
| `ja-JP` | MS Mincho, MS PMincho, Yu Mincho, Hiragino Mincho | MS Gothic, MS PGothic, MS UI Gothic, Yu Gothic, Meiryo, Hiragino Kaku Gothic |
| `ko-KR` | Batang, BatangChe, Gungsuh | Malgun Gothic, Gulim, Dotum, Apple SD Gothic Neo |

Noto and Source Han families are listed too. Handwriting-like fonts (KaiTi, DFKai-SB, Gungsuh) count as serif, the nearer
of the two styles we have.

**2. Setting the font sets both.** When a listed font is set, `pinFonts` adds the matching Noto Sans or Noto Serif family
and sets the language. The file's own font stays first, so a server that has the real font still uses it. Latin letters and
digits keep the font they get today, so their widths do not move. Slideshows, which drop fonts outside the pack, keep the
added Noto name.

**3. Which language wins,** first match:

1. PowerPoint's own language on the run (unchanged).
2. The language of the named font.
3. The file's default:
   - Word: `w:themeFontLang` in the settings, then `w:lang` in the document defaults (the `w:eastAsia` value of each, used
     only when it is Chinese, Japanese or Korean).
   - Excel: the workbook's first font, by the table, then by its `charset` (134, 136, 128, 129).
4. The server's `LANG`, as today.

The file's default is found once, when the file is opened. Layout, pages, sheet tiles, print and slideshows all use it, for
measuring as well as painting.

**4. Relaxed sessions.** The streaming design says substituted fonts are never painted (§7.4, rule 4). Today a page with
Chinese text in Calibri is sent as drawing commands, because only the font's name is checked, and Carlito has no Chinese
characters. The reader's browser then picks its own font. The check will also look at the text: a page that draws Chinese,
Japanese or Korean characters in a pack font is sent as an image. Those pages get larger; pages without such text do not
change.

**5. Cache keys.** The layout fingerprint gains the table's version and the server's default language, so a changed
setting never serves an older picture.

**Without Noto CJK installed,** nothing gets worse: text is drawn as it is today.

## Checks

- Unit tests, no fonts needed: table lookups; the font string and language set for each case; the order in step 3; the
  Word and Excel defaults, including files with none.
- Glyph tests with Noto: the four languages in Word, Excel, PowerPoint and a slideshow, each under two unrelated `LANG`
  values, compared with the reference glyphs. They need the font in CI, so one server job installs `fonts-noto-cjk`.
- A relaxed session with Chinese text in Calibri sends an image; the same page in English still sends commands.
- Existing server reference pictures do not change.
- By hand, once: the whole server with a browser connected, on x64 as well as arm64.

## Documentation

`server/README.md` gets the install line, the `LANG` setting and what each controls.

## Known limits

- A Word run in a Latin font follows the file's default, even if its own language differs.
- An Excel file whose fonts are all Latin has no language to read, so it follows `LANG`.
- Only two styles exist. KaiTi, for example, appears as a serif font.
- Noto's letterforms are not Office's, and line breaks against real Office are not measured here.

## Left to the builder

Where the added name sits in the font list (within "Latin letters do not move"), how the file's default reaches each
canvas, and how the CI job is split.
