# Chinese, Japanese and Korean fonts on the streaming server: design

Status: approved by the owner on 2026-12-29, with the optional section 4. Measured on 2026-12-29 in Debian containers (arm64, `@napi-rs/canvas` 1.2.1,
`fonts-noto-cjk`). Code references are to `origin/main` at `147a85bd`. The plan is `docs/superpowers/plans/2026-12-29-server-cjk-fonts.md`.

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

The first three results compare single characters with reference glyphs cut from the Noto files themselves. The
characters used (直, 骨, 令) look the same in Japanese and Korean, so those two were never told apart.

- The canvas language (`ctx.lang`) picks the region. It wins over the region in a font's name: with `LANG=ja_JP`, asking for
  "Noto Serif CJK TC" gives Japanese shapes. Naming a regional font is therefore not enough.
- The font name picks serif or sans. A Noto name placed behind a missing font is used.
- Han, kana and Hangul have the same widths in every region. Some punctuation does not, so text must be measured with the
  same language it is painted in.
- A prototype that sets both drew Word, Excel, PowerPoint and a slideshow's first frame. Lines in named Asian fonts were
  identical, byte for byte, with `LANG` unset and set to Korean. That they show the right region was checked by eye only.
- Text in Calibri still followed `LANG`. Setting a default for the whole file by hand fixed it; reading that default from a
  file was not built.
- **Lines can move.** In Word pages the Japanese lines moved by up to 7 px and the Korean ones by up to 14 px, because the
  Noto fonts are taller than the font used today. Chinese lines did not move. Excel rows and slides kept their positions.
- **A Word file's language settings are weak evidence.** Of 11 sample files, 6 declare Chinese or Japanese there and none
  holds any such text. Four of them say `zh-CN` in files written in English, Spanish or German.
- On a server without Noto CJK, the prototype's 16 pictures were identical to today's.

## Approaches

| | How | Trade-off |
|---|---|---|
| **A. Font name, then a file default (recommended)** | Where the server already rewrites font names (`pinFonts`), look the name up in a table that gives style and region. Text in other fonts uses the file's default Asian font, then `LANG`. | Small, server only. Misses a Calibri run whose language differs from the rest of its file. |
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
and sets the language. The file's own font stays first, so a server that has the real font still uses it. Latin text set in
an Asian font (digits in SimSun, for example) should keep the font it gets today; this was not measured and needs a test.

Slideshows are a change of an earlier ruling. They use only fonts from our pack, so that a show never depends on what the
host has installed (streaming stage 3, piece 4, Task 14). Chinese, Japanese and Korean text already escapes that rule,
because the pack cannot draw it. The added Noto name makes the exception explicit, and the `show=pack-only/1` marker in
the cache key goes up to 2.

**3. Which language wins,** first match:

1. PowerPoint's own language on the run, when it is Chinese, Japanese or Korean. (Changed with the plan's approval: text
   marked `en-US` says nothing about a region.)
2. The language of the named font.
3. The Asian font the file uses by default: in Word, the East Asian font of the document defaults or the theme; in Excel,
   the workbook's first font. Looked up in the same table.
4. The server's `LANG` (or `LC_ALL`, which overrides it), when it is Chinese, Japanese or Korean.
5. The file's own language settings: in Word, `w:themeFontLang`, then `w:lang` in the document defaults; in Excel, the
   first font's `charset` (134, 136, 128, 129).

`LANG` comes before the file's settings because those are so often wrong, and an operator who sets `LANG` means it.

The result is found once, when the file is opened. Layout, pages, sheet tiles, print and slideshows all use it, for
measuring as well as painting.

**4. Relaxed sessions (optional; not part of the original request).** The streaming design says substituted fonts are
never painted (§7.4, rule 4). Today a page with Chinese text in Calibri is sent as drawing commands, because only the
font's name is checked, and Carlito has no Chinese characters. The reader's browser then picks its own font. The check
will also look at the text: a page that draws Chinese, Japanese or Korean characters in a pack font is sent as an image.
Those pages get larger; pages without such text do not change. This covers Chinese, Japanese and Korean only: other
scripts the pack cannot draw, such as Thai, keep the gap. It can be left out without affecting the rest.

**5. Cache keys.** The layout fingerprint gains the table's version and the server's default language, so a changed
setting never serves an older picture.

**Without Noto CJK installed,** text is drawn as it is today.

**Changed by the follow-ups (2026-12-30).** Text in a run marked with another language (not English) keeps that language,
and only its Asian text goes through the order above. Speaker notes use the language of most of their Asian characters.
In a relaxed session the viewer's mark does not decide: on a page sent as commands, the reader's browser draws Asian
characters in it with its own fonts, a substitution §7.4 rule 4 would not allow for page text. The fingerprint holds the
server's language whatever it is; English and none count as one.

## Checks

- Unit tests, no fonts needed: table lookups; the font string and language set for each case; the order in step 3; the
  Word and Excel defaults, including files with none and files whose settings contradict `LANG`.
- Glyph tests with Noto: the four languages in Word, Excel, PowerPoint and a slideshow, each under two unrelated `LANG`
  values, compared with the reference glyphs, using characters that tell all five regions apart (Hong Kong included).
  They need the font in CI, so one server job installs `fonts-noto-cjk`.
- A relaxed session with Chinese text in Calibri sends an image; the same page in English still sends commands.
- Latin text set wholly in SimSun and in MS Mincho, in Word and Excel: widths and line breaks before and after.
- Existing server reference pictures and recorded command streams do not change for files without Asian text.
- By hand, once: the whole server with a browser connected, on x64 as well as arm64.

## Documentation

`server/README.md` gets the install line, the `LANG` setting and what each controls.

## Known limits

- Files using Asian fonts can break lines and pages in different places than today. Which is closer to Word is not
  known.
- Asian text in a Latin font follows the file's default font or `LANG`, even if the run's own language differs. A Japanese
  file set wholly in Calibri gets Taiwan shapes on a server set to Taiwan.
- Only two styles exist. KaiTi, for example, appears as a serif font.
- Noto's letterforms are not Office's, and line breaks against real Office are not measured here.

## Left to the builder

Where the added name sits in the font list (within the Latin rule in step 2), how the file's default reaches each
canvas, and how the CI job is split.
