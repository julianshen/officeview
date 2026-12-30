# Chinese, Japanese and Korean fonts on the server: validation

Design: `docs/superpowers/specs/2026-12-29-server-cjk-fonts-design.md`.

## Font order and language (Task 0, 2026-12-29)

Debian containers (`oven/bun:1.4.5-slim`, arm64, `@napi-rs/canvas` 1.2.1, the font pack registered), in three setups: no
other font, `fonts-noto-cjk`, and `fonts-noto-cjk` with `fonts-dejavu-core`.

| Noto Serif's place, after a missing font | Chinese is serif | Latin letters unchanged |
|---|---|---|
| Last, after `sans-serif` or a pack font | yes, both Noto setups | yes, all setups |
| Before `sans-serif` or a pack font | yes, both Noto setups | no in both Noto setups |

- The generic `sans-serif` was not Noto Sans CJK in either Noto setup.
- `English 12 ✓ ① ■ → ★` and curly quotes, in Calibri and in a missing font, had the same picture and width under every
  language, in all setups.
- The canvas's `inherit` follows `LC_ALL`, then `LANG`. It ignored `LC_CTYPE` and `FC_LANG`.

## Real glyphs (Task 6, 2026-12-29)

`server/test/cjk-glyphs.test.ts` takes the font string and language that each job hands the canvas (Word page, Excel page,
Excel tile, slide, slideshow; five regions; a serif, a sans and a Calibri line) and compares 13 characters drawn with them
to the single-region Noto fonts.

- 28 of 28 pass on arm64 with Noto under `LANG` = `en_US`, `ja_JP`, `zh_TW` and `ko_KR`, with Noto and DejaVu under `ja_JP`
  and `ko_KR`, and on x64 (emulated) under `en_US`.
- Without the language choice 25 of them fail; without the added Noto family, 26.
- The references are drawn in English: under `inherit` every regional Noto font draws the shapes of the server's `LANG`.

## Against `main` (147a85bd)

First three pages of 72 corpus files and three made ones, arm64, `LANG=en_US.UTF-8`: 97 pages, and 7 files that both refuse.

- Without Noto: all pages identical.
- With Noto: only the three files with Chinese, Japanese and Korean text differ.
- Word pages of 40 lines each in MS Mincho, Meiryo, Batang, Malgun Gothic, SimSun and PMingLiU: same line spacing and page
  count. Batang lines are 5 % wider (serif letters), so Korean serif paragraphs can break elsewhere. The others keep their width.
- Speed, medians of three runs each, alternating: a tile 8.64 → 8.78 ms, opening a 1,500-line Word file 115.9 → 113.6 ms.

## After the branch review

- English text named in an Asian font alone (`"SimSun"`, as slides and text boxes do) is drawn in Liberation Serif when the
  font is missing. Noto came straight after the name and took those letters, 16 % wider; Liberation Serif now goes first.
- A relaxed page with Asian text in Calibri is sent as an image from a server with Noto, and as text, as before, from one
  without.

- On the fixed code the glyph tests were run again on arm64 only: Noto under `en_US`, Noto and DejaVu under `ja_JP`. The page
  comparison with `main` was repeated too, with the same result. The browser pictures below are from before the fixes.

## In a browser

The server in a container with Noto, arm64 and x64 (emulated), read in Chromium: Word, Excel with scrolling, PowerPoint, in
protected and relaxed sessions; slideshow, presenter view with notes, print. No page errors, and every character drawn, with
the style of its font. Speaker notes are plain text in one font, so their style and region do not follow the slide's fonts.
The presenter view was checked for its notes only: that test deck's slide is empty.

## Follow-ups (2026-12-30)

Checked by tests on macOS without Noto, and since with real glyphs (`cjk-glyphs.test.ts`, x64, CI's Noto package, `LANG` =
`en_US` and `ja_JP`): 49 of 49 pass, and 16 of the 21 new ones fail on the code before these changes. The other 5, a viewer's
name on a page and a tile, guard what already worked. Each test's server has another region than its file.

- The canvas always gets a named language, so settings such as `LANGUAGE` do not reach it. That `LANGUAGE` changed shapes
  before could not be reproduced on macOS.
- Text in another language (German, Serbian) keeps it; Asian text in the same run takes the region, measured and painted
  alike in pages and slideshows.
- Speaker notes use the language of most of their Asian characters.
- A viewer's mark no longer decides whether a relaxed page is sent as an image.

## Not checked

- Line breaks against real Office.
- A native x64 machine, before the CI job runs there.
- Hosts with a real SimSun, MS Mincho or similar font installed.
