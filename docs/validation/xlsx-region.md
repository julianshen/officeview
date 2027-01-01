# Regional settings for workbook contents

What `region` (src/xlsx/region.ts) is checked against, and what is not checked.

## Sources

| Source | What it is | Used for |
| --- | --- | --- |
| **Excel reading** | Excel 16.0 build 20430, 64-bit, for Windows, UI language 1028, Windows region Taiwan (`zh-TW`, no user overrides that differ from the defaults). A separate hidden instance through COM, 2027-01-01. No Windows or Excel setting was changed. | `zh-TW` |
| **Excel reading, other regions** | The same Excel and PC, 2027-01-01, with the Windows regional format switched in turn to `en-US`, `en-GB`, `zh-CN`, `zh-HK`, `ja-JP`, `ko-KR`, `de-DE` and `es-ES` (each region's defaults, no overrides), a fresh hidden instance per region, and the Taiwan settings restored and compared afterwards. Excel's own language stayed Traditional Chinese. | every other region |

Every region is an Excel reading. One thing is not the region's but the language Excel is installed in, which here
was Traditional Chinese in all nine readings: see "What follows Excel's language" below.

## Rules the Taiwan reading shows

1. **A built-in id is not its US code.** Excel reports both: the US code (`NumberFormat`) and the local one
   (`NumberFormatLocal`). The local one is what the cell shows.
2. **The short date (id 14) is Windows' short date**: `yyyy/M/d`. Id 22 is the short date and `hh:mm`.
3. **The hour of built-in times (ids 18 to 22) takes a leading zero when Windows' time format has one** (`tt hh:mm:ss`):
   `01:30 PM`, `00:05`. `AM/PM` stays English.
4. **Negative currency follows Windows' negative pattern.** Pattern 1 (`-$n`) turns `$#,##0_);($#,##0)` into
   `$#,##0;-$#,##0`, and the accounting formats from `_(…_)` into `_-…_-`. Ids 37 to 40 lose their parentheses too.
5. **The currency symbol is Excel's, not Windows'.** Windows says `NT$`; Excel shows `$` (`International(xlCurrencyCode)`
   is `$`).
6. **Untagged `mmm`, `mmmm`, `ddd`, `dddd` are English** under Taiwan. `aaa` and `aaaa` are the local weekday.
   A language tag uses that language: `[$-404]mmmm` is `一月`, `[$-407]dddd` is `Freitag`.
7. **`[$-F800]` is Windows' long date and `[$-F400]` its long time**, whatever code is saved beside the tag.
8. **A format saved in the file is shown as saved.** `m/d/yyyy` saved as a custom format stays month first; only the
   built-in id 14 follows the region. `TEXT(x,"m/d/yyyy")` likewise gives `1/1/2027`.
9. **`DATEVALUE` reads only year-first text.** A trailing four-digit year is `#VALUE!`.

## The Taiwan reading

Values: `46388.5625` (2027-01-01 13:30), `46023.003472222` (2026-01-01 00:05), `46349.999988` (2026-11-23 23:59:59),
`1234567.891`, `-1234567.891`, `0`, `0.5`, `-37.905`. A negative date fills the cell with `#`.

Built-in ids read from a file with no `<numFmts>`:

| Id | US code | Local code | 46388.5625 | 46023.00347 | -37.905 |
| --- | --- | --- | --- | --- | --- |
| 5 | `$#,##0_);($#,##0)` | `$#,##0;-$#,##0` | `$46,389` | `$46,023` | `-$38` |
| 7 | `$#,##0.00_);($#,##0.00)` | `$#,##0.00;-$#,##0.00` | `$46,388.56` | `$46,023.00` | `-$37.91` |
| 14 | `m/d/yyyy` | `yyyy/m/d` | `2027/1/1` | `2026/1/1` | `#` |
| 15 | `d-mmm-yy` | `d-mmm-yy` | `1-Jan-27` | `1-Jan-26` | `#` |
| 18 | `h:mm AM/PM` | `hh:mm AM/PM` | `01:30 PM` | `12:05 AM` | `#` |
| 19 | `h:mm:ss AM/PM` | `hh:mm:ss AM/PM` | `01:30:00 PM` | `12:05:00 AM` | `#` |
| 20 | `h:mm` | `hh:mm` | `13:30` | `00:05` | `#` |
| 21 | `h:mm:ss` | `hh:mm:ss` | `13:30:00` | `00:05:00` | `#` |
| 22 | `m/d/yyyy h:mm` | `yyyy/m/d hh:mm` | `2027/1/1 13:30` | `2026/1/1 00:05` | `#` |
| 27, 36, 50, 57 | `[$-404]m/d/e` | `[$-404]e/m/d` | `116/1/1` | `115/1/1` | `#` |
| 28, 58 | `[$-404]m"月"d"日"e"年"` | `[$-404]e"年"m"月"d"日"` | `116年1月1日` | `115年1月1日` | `#` |
| 30 | `m/d/yy` | `m/d/yy` | `1/1/27` | `1/1/26` | `#` |
| 31 | `m"月"d"日"yyyy"年"` | `yyyy"年"m"月"d"日"` | `2027年1月1日` | `2026年1月1日` | `#` |
| 37 | `#,##0_);(#,##0)` | `#,##0;-#,##0` | `46,389` | `46,023` | `-38` |
| 39 | `#,##0.00_);(#,##0.00)` | `#,##0.00;-#,##0.00` | `46,388.56` | `46,023.00` | `-37.91` |
| 41 | `_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)` | `_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-` | fill, `46,389 ` | fill, `46,023 ` | `-`, fill, `38 ` |
| 42 | `_($* #,##0_);…` | `_-$* #,##0_-;-$* #,##0_-;_-$* "-"_-;_-@_-` | ` $`, fill, `46,389 ` | ` $`, fill, `46,023 ` | `-$`, fill, `38 ` |
| 44 | `_($* #,##0.00_);…` | `_-$* #,##0.00_-;-$* #,##0.00_-;_-$* "-"??_-;_-@_-` | ` $`, fill, `46,388.56 ` | ` $`, fill, `46,023.00 ` | `-$`, fill, `37.91 ` |

Ids 6, 8, 38, 40 are 5, 7, 37, 39 with a red negative; 43 is 41 with two decimals. Ids 0 to 4, 9 to 13, 45 to 49 show
what they show under `en-US`. Serial 0 under ids 27 and 28 shows `1900/1/0` and `1900年1月0日`.

Formats set on a cell (US code, then what the cell shows for 46388.5625):

| Code | Shows |
| --- | --- |
| `mmm`, `mmmm`, `mmmmm` | `Jan`, `January`, `J` |
| `ddd`, `dddd` | `Fri`, `Friday` |
| `aaa`, `aaaa` | `週五`, `星期五` |
| `dd/mm/yyyy` | `01/01/2027` |
| `d mmmm yyyy`, `[$-409]d mmmm yyyy` | `1 January 2027` |
| `[$-404]d mmmm yyyy` | `1 一月 2027` |
| `[$-407]d. mmmm yyyy`, `[$-407]dddd` | `1. Januar 2027`, `Freitag` |
| `[$-F800]dddd, mmmm dd, yyyy` | `2027年1月1日` |
| `[$-F400]h:mm:ss AM/PM` | `下午 01:30:00` (00:05 is `上午 12:05:00`) |
| `#,##0 ;(#,##0)` on -37.905 | `(38)` |
| `[$€-407]#,##0.00` on -37.905 | `-€37.91` |

Formulas:

| Formula | Result |
| --- | --- |
| `DATEVALUE("2027/1/2")`, `DATEVALUE("2027-01-02")`, `DATEVALUE("27/1/2")` | 46389 |
| `DATEVALUE("1/2/27")` | 36949 (2001-02-27) |
| `DATEVALUE("1/2/2027")`, `("13/2/2027")`, `("2/13/2027")`, `("1-2-2027")`, `("2.1.2027")` | `#VALUE!` |
| `DATEVALUE("Jan 2, 2027")`, `("2 Jan 2027")`, `("2-Jan-27")`, `("2027年1月2日")` | 46389 |
| `DATEVALUE("January 2027")` | 46388 |
| `DATEVALUE("1月2日")`, `("民國116年1月2日")`, `("116/1/2")` | `#VALUE!` |
| `TIMEVALUE("1:30 PM")`, `("13:30")`, `("1:30 下午")` | 0.5625 |
| `TIMEVALUE("下午 1:30")` | `#VALUE!` |
| `TEXT(46388.5625,"m/d/yyyy")`, `(…,"yyyy/m/d")`, `(…,"mmmm")`, `(…,"dddd")`, `(…,"aaaa")` | `1/1/2027`, `2027/1/1`, `January`, `Friday`, `星期五` |
| `TEXT(-37.905,"$#,##0.00")`, `DOLLAR(-1234.567,2)` | `-$37.91`, `-$1,234.57` |
| `VALUE("1,234.5")`, `VALUE("$1,234.50")`, `VALUE("NT$1,234.50")` | 1234.5 |
| `VALUE("1.234,5")` | `#VALUE!` |

A macro's Currency write to a General cell leaves `$#,##0.00;-$#,##0.00` (read in the run behind validation V63),
which is id 7's local code.

## What OfficeView does with the reading

`tests/xlsx-region.test.ts` holds these rows. Differences that remain under `zh-TW`:

- **Fill and padding in accounting formats.** Excel spreads the symbol and the number across the cell and pads a
  zero's `??` with two spaces. The viewer drops both, as it does under `en-US`.
- **Text dates with month names**, which Excel reads, are a capability gate (`#NAME?`), not a date.
  `DATEVALUE("1/2")` depends on the current year and is `#VALUE!`.
- **`TIMEVALUE` with `下午`** is `#VALUE!`; Excel reads it after the time.
- **Macros' own text functions** (`Format`, `CStr` of a date) were not read: the PC does not allow scripted access
  to VBA projects, and the setting was left alone.

The reading also shows one difference that is not regional: id 12 (`# ?/?`) shows 46388.5625 as `46388 4/7` in Excel
and `46388 5/9` in the viewer.

## The other regions

133 readings per region: built-in ids 0 to 58 on nine values, twenty formats set on a cell, and 54 formulas. The
tables give what differs from `en-US`; the tests in `tests/xlsx-region.test.ts` hold them.

Built-in dates and clocks, on 2026-01-01 00:05 (ids 14 to 17 show the date, 18 to 21 the time):

| Region | 14 | 15 | 16 | 17 | 18 | 20 | 22 | `[$-F800]` on 2027-01-01 | `[$-F400]` on 13:30 |
| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `en-US` | `1/1/2026` | `1-Jan-26` | `1-Jan` | `Jan-26` | `12:05 AM` | `0:05` | `1/1/2026 0:05` | `Friday, January 1, 2027` | `1:30:00 PM` |
| `en-GB` | `01/01/2026` | `01-Jan-26` | `01-Jan` | `Jan-26` | `12:05 AM` | `00:05` | `01/01/2026 00:05` | `01 January 2027` | `13:30:00` |
| `zh-CN` | `2026/1/1` | `1-Jan-26` | `1-Jan` | `Jan-26` | `12:05 上午` | `0:05` | `2026/1/1 0:05` | `2027年1月1日` | `13:30:00` |
| `zh-HK` | `1/1/2026` | `1-Jan-26` | `1-Jan` | `Jan-26` | `12:05 上午` | `0:05` | `1/1/2026 0:05` | `2027年1月1日` | `13:30:00` |
| `ja-JP` | `2026/01/01` | `01-Jan-26` | `01-Jan` | `Jan-26` | `12:05 午前` | `0:05` | `2026/01/01 0:05` | `2027年1月1日` | `13:30:00` |
| `ko-KR` | `2026-01-01` | `01-Jan-26` | `01-Jan` | `Jan-26` | `12:05 오전` | `0:05` | `2026-01-01 0:05` | `2027년 1월 1일 금요일` | `오후 1:30:00` |
| `de-DE` | `01.01.2026` | `01. Jan 26` | `01. Jan` | `Jan 26` | `12:05 AM` | `00:05` | `01.01.2026 00:05` | `Freitag, 1. Januar 2027` | `13:30:00` |
| `es-ES` | `01/01/2026` | `01-Jan-26` | `01-Jan` | `Jan-26` | `12:05 AM` | `0:05` | `01/01/2026 0:05` | `viernes, 1 de enero de 2027` | `13:30:00` |

What these add to the Taiwan rules:

- **A region whose short date pads the day pads ids 15 and 16 too** (`dd-mmm-yy`). Germany has its own forms,
  `TT. MMM JJ`, `TT. MMM` and `MMM JJ`.
- **A padded 24-hour clock (`HH`) pads ids 20 to 22 only.** Ids 18 and 19 are padded only under Taiwan, whose 12-hour
  clock is padded.
- **`AM/PM` shows the region's words under China, Hong Kong, Japan and Korea**, in the built-in ids and in a saved
  `h:mm AM/PM`. It stays `AM`/`PM` under Taiwan, the United Kingdom, Germany and Spain.
- **A bare `/` is the region's date separator in a saved format too**: `yyyy/m/d` shows `2027-1-1` under Korea and
  `2027.1.1` under Germany.

Currency and accounting (`NumberFormatLocal`, then -1,234,568 under ids 5 and 42):

| Region | Id 5 | Id 42 | -1234567.891 under 5 | under 42 |
| --- | --- | --- | --- | --- |
| `en-GB` | `£#,##0;-£#,##0` | `_-£* #,##0_-;-£* #,##0_-;_-£* "-"_-;_-@_-` | `-£1,234,568` | `-£`, fill, `1,234,568 ` |
| `zh-CN` | `¥#,##0;¥-#,##0` | `_ ¥* #,##0_ ;_ ¥* -#,##0_ ;_ ¥* "-"_ ;_ @_ ` | `¥-1,234,568` | ` ¥`, fill, `-1,234,568 ` |
| `zh-HK` | `HK$#,##0_);(HK$#,##0)` | `_(HK$* #,##0_);_(HK$* (#,##0);_(HK$* "-"_);_(@_)` | `(HK$1,234,568)` | ` HK$`, fill, `(1,234,568)` |
| `ja-JP` | `¥#,##0;-¥#,##0` | `_-¥* #,##0_-;-¥* #,##0_-;_-¥* "-"_-;_-@_-` | `-¥1,234,568` | `-¥`, fill, `1,234,568 ` |
| `ko-KR` | `₩#,##0;-₩#,##0` | `_-₩* #,##0_-;-₩* #,##0_-;_-₩* "-"_-;_-@_-` | `-₩1,234,568` | `-₩`, fill, `1,234,568 ` |
| `de-DE`, `es-ES` | `#.##0 €;-#.##0 €` | `_-* #.##0 €_-;-* #.##0 €_-;_-* "-" €_-;_-@_-` | `-1.234.568 €` | `-`, fill, `1.234.568 € ` |

Ids 37 to 40 are `#,##0;-#,##0` everywhere but the United States and Hong Kong, which keep the parentheses. Every
space is U+0020, including the one before `€`. Hong Kong's symbol is `HK$` (Taiwan's is `$`).

Text dates, `DATEVALUE` (`X` is `#VALUE!`):

| Text | en-US | en-GB | zh-CN | zh-HK | ja-JP | ko-KR | de-DE | es-ES |
| --- | --- | --- | --- | --- | --- | --- | --- | --- |
| `1/2/2027` | 46389 | 46419 | X | 46419 | X | X | 46419 | 46419 |
| `2027/1/2`, `2027-01-02` | 46389 | 46389 | 46389 | 46389 | 46389 | 46389 | 46389 | 46389 |
| `13/2/2027` | X | 46431 | X | 46431 | X | X | 46431 | 46431 |
| `2/13/2027` | 46431 | X | X | X | X | X | X | X |
| `1.2.2027` | X | X | X | X | X | X | 46419 | X |
| `1-2-2027` | 46389 | 46419 | X | 46419 | X | X | 46419 | 46419 |
| `27/1/2` | X | 37283 | 46389 | 37283 | 46389 | 46389 | 37283 | 37283 |
| `1/2/27` | 46389 | 46419 | 36949 | 46419 | 36949 | 36949 | 46419 | 46419 |
| `2027年1月2日` | X | X | 46389 | X | 46389 | 46389 | X | X |
| `2 Jan 2027` | 46389 | 46389 | 46389 | 46389 | 46389 | 46389 | 46389 | 46389 |
| `January 2, 2027` | 46389 | X | 46389 | 46389 | 46389 | 46389 | X | X |
| `2. Januar 2027` | X | X | X | X | X | X | 46389 | X |
| `2 de enero de 2027` | X | X | X | X | X | X | X | X |

`TEXT` format strings. The string is read in the region's notation, so the same string gives different results:

| Format string | en-US | de-DE | es-ES |
| --- | --- | --- | --- |
| `#,##0.00` on 1234567.891 | `1,234,567.89` | `1234567,89100` | `1234567,89100` |
| `#.##0,00` | `1234567.89100` | `1.234.567,89` | `1.234.567,89` |
| `0.00` on 1234.5 | `1234.50` | `1.235` | `1.235` |
| `0,00` | `1,235` | `1234,50` | `1234,50` |
| `yyyy-mm-dd` on 46388.5625 | `2027-01-01` | `yyyy-30-dd` | `yyyy-01-01` |
| `mmmm`, `dddd` | `January`, `Friday` | `30`, `dddd` | `January`, `Friday` |
| `TT.MM.JJJJ` | `#VALUE!` | `01.01.2027` | `TT.01.JJJJ` |
| `JJJJ-MM-TT hh:mm:ss` | `JJJJ-01-TT 13:30:00` | `2027-01-01 13:30:00` | `JJJJ-01-TT 13:30:00` |
| `TTTT, T. MMMM JJJJ` | `#VALUE!` | `Friday, 1. January 2027` | `#VALUE!` |
| `hh:MM`, `mm`, `MM` | `13:30`, `01`, `01` | `13:30`, `30`, `01` | `13:30`, `01`, `01` |
| `dd/mm/aaaa` | `01/01/星期五` | `#VALUE!` | `01/01/2027` |
| `aaaa` | `星期五` | `星期五` | `2027` |
| `General` | `46388.5625` | `#VALUE!` | `#VALUE!` |
| `Standard`, `Estándar` | `#VALUE!`, `#VALUE!` | `46388,5625`, `#VALUE!` | `#VALUE!`, `46388,5625` |

`TEXT(x,"General")` is also `#VALUE!` under China, Japan and Korea, where Excel names the format `G/通用格式`, `G/標準`
and `G/표준`. Also read: `VALUE("1.234,5")` and `VALUE("1.234,50 €")` are 1234.5 under Germany and Spain, where
`VALUE("1,234.5")` is `#VALUE!`; `DOLLAR(1234.567)` is `¥1,235` under Japan and `₩1,235` under Korea (no decimals).

### What follows Excel's language, not the region

Excel's own language was Traditional Chinese in every reading, and these did not change with the region:

- **Untagged month and weekday names are English in all nine regions**, Germany and Spain included:
  `TEXT(x,"TTTT, T. MMMM JJJJ")` under Germany is `Friday, 1. January 2027`. Only the system long date (`[$-F800]`)
  and an explicit tag (`[$-407]`) give German or Spanish names. `region` follows this: it sets the region, not the
  language Excel is installed in. A German-language Excel is expected to show `Januar` for `mmmm`; that was not read.
- **`aaa` and `aaaa` are `週五` and `星期五` everywhere.** The viewer gives each East Asian region its own weekday names
  (`金曜日` under Japan, `금요일` under Korea), as that language's Excel is expected to, and none outside East Asia.
- **Ids 27 to 36 and 50 to 58** keep the Taiwan patterns in every region, with the region's order, separator and
  padding. The viewer shows them only under Taiwan; other regions show the file format's own table.
- **`e` and `ggge` give the Republic of China year** in every region. The viewer reads `e` as that under Taiwan and
  under a `[$-404]` tag.

### What OfficeView does with these readings

It matches them, with these differences:

- **TEXT strings Excel misreads are refused**, not reproduced: `yyyy-mm-dd` under Germany or Spain, a lower-case
  `m` that is not beside an hour or a second under Germany, a colour or a condition in brackets, and any letter not
  in the tables above. They show `#NAME?` with a `format-unsupported` diagnostic. A string that mixes notations
  (`#,##0.00` under Germany) is formatted by the same swap Excel applies, but its result there is not compared.
- **Text dates with a month name** are a capability gate in every region. Under `en-US` only `m/d/yyyy` and the ISO form are read, as before; its other forms are a gate. Digits with `/`, `-` or `.` that are not a
  date of the region are `#VALUE!`, as in Excel.
- **`VALUE`, `DOLLAR` and `FIXED`** are not functions the viewer calculates; a workbook's saved results are shown.
- **Currency decimals**: ids 7 and 8 have two decimals in every region, as Excel shows.
- **Charts inside Word and PowerPoint files, and formulas inside conditional formatting rules**, are read as `en-US`.
- **Accounting fill and `??` padding**, as under Taiwan.
