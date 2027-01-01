# Regional settings for workbook contents

What `region` (src/xlsx/region.ts) is checked against, and what is not checked.

## Sources

| Source | What it is | Used for |
| --- | --- | --- |
| **Excel reading** | Excel 16.0 build 20430, 64-bit, for Windows, UI language 1028, Windows region Taiwan (`zh-TW`, no user overrides that differ from the defaults). A separate hidden instance through COM, 2027-01-01. No Windows or Excel setting was changed. | `zh-TW` |
| **Windows regional data** | `New-Object System.Globalization.CultureInfo(name, $false)` in Windows PowerShell 5.1.26100 on Windows 10.0.26300, which reads NLS. `$false` gives Windows' defaults, not the user's overrides. | every other region |

The other regions are **not** Excel measurements. They apply Windows' data with the rules the Taiwan reading shows.
Measuring one means running the same script with the Windows region switched, which was not done.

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
- **Text dates with month names or `年月日`**, which Excel reads, are a capability gate (`#NAME?`), not a date.
  `DATEVALUE("1/2")` depends on the current year and is also gated. `"1-2-2027"` and `"2.1.2027"` are gated where Excel
  gives `#VALUE!`.
- **`TIMEVALUE` with `下午`** is `#VALUE!`; Excel reads it after the time.
- **Macros' own text functions** (`Format`, `CStr` of a date) were not read: the PC does not allow scripted access
  to VBA projects, and the setting was left alone.

The reading also shows one difference that is not regional: id 12 (`# ?/?`) shows 46388.5625 as `46388 4/7` in Excel
and `46388 5/9` in the viewer.

## The other regions

From Windows' regional data, with rules 2 to 4 and 7:

| Region | Short date | Long time | Decimal, group, date separator | Currency (positive, negative pattern) |
| --- | --- | --- | --- | --- |
| `en-US` | `M/d/yyyy` | `h:mm:ss tt` | `.` `,` `/` | `$`, 0, 0 |
| `en-GB` | `dd/MM/yyyy` | `HH:mm:ss` | `.` `,` `/` | `£`, 0, 1 |
| `zh-CN` | `yyyy/M/d` | `H:mm:ss` | `.` `,` `/` | `¥`, 0, 2 |
| `zh-HK` | `d/M/yyyy` | `H:mm:ss` | `.` `,` `/` | `HK$`, 0, 0 |
| `ja-JP` | `yyyy/MM/dd` | `H:mm:ss` | `.` `,` `/` | `¥`, 0, 1 |
| `ko-KR` | `yyyy-MM-dd` | `tt h:mm:ss` | `.` `,` `-` | `₩`, 0, 1 |
| `de-DE` | `dd.MM.yyyy` | `HH:mm:ss` | `,` `.` `.` | `€`, 3, 8 |
| `es-ES` | `dd/MM/yyyy` | `H:mm:ss` | `,` `.` `/` | `€`, 3, 8 |

Month and weekday names for `de-DE` and `es-ES` are Windows' (`Mrz`, `ene.`, `do.`). The East Asian regions use
English names by rule 6 and Windows' weekday names for `aaa` and `aaaa`.

Known departures from this table, both unmeasured:

- **Japan** uses `yyyy/m/d` and `¥-1`: Excel's Japanese format list shows `2012/3/14` and `¥#,##0;¥-#,##0`, which are
  not Windows' `yyyy/MM/dd` and `-¥1`.
- **Hong Kong** keeps Windows' `HK$`. Rule 5 suggests Excel may show `$` there as it does for Taiwan.

Not applied for any region: currency decimal digits (Japan and Korea have none in Windows; the built-in ids 7 and 8
always have two), and TEXT format strings in a region's own letters (`TT.MM.JJJJ`), which are refused under `de-DE`
and `es-ES`.
