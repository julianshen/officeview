# word-equations.document.xml

`word/document.xml`, copied unchanged from a `.docx` authored in **Word for the web** (word.cloud.microsoft, OneDrive) on
2026-12-04 and saved with File → Create a Copy → Download a copy. Only `document.xml` is kept: it is Office's own
equation markup, which is the point of the fixture. SHA-256 of the XML:
`c075f57d13df0b5dfd26b00348927c2d14331e88d0b842d1ddf882d3f7aee9f2`.

## Why Word for the web, not Word for Mac

The plan asked for Word on this Mac driven by AppleScript. Word 16.115.1 answered application-level events, but every
document-model event (`count of documents`, `make new document`) timed out with -1712, even after a clean relaunch.
The document was therefore authored by hand-driving Word for the web's equation editor (Insert → Equation, typing in
its build-up input box and using its Structures templates). There is no authoring script.

## What was entered

Each equation follows a label (`Equation N:`), so it is inline, except `sin θ`, which is alone in its paragraph and is
therefore a display equation (`m:oMathPara`).

| # | Planned linear input | How it was entered | Saved as (linear text) |
|---|---|---|---|
| 1 | `E=mc^2` | typed | `E=mc^2` |
| 2 | `(a+b)/c` | typed | `((a+b))/c`: the parentheses stay as an `m:d` in the numerator |
| 3 | `x=(-b±√(b^2-4ac))/2a` | typed, moving between slots with the arrow keys | `x=((-b±√((b^2-4ac))))/(2a)`: numerator and radicand are `m:d` |
| 4 | `∑_(i=1)^n i` | `∑` typed, limits and base filled with arrow keys | `∑_(i=1)^n i` |
| 5 | `∫_0^1 f(x)dx` | as 4 | `∫_0^1 f(x)dx` |
| 6 | `lim┬(n→∞) a_n` | Structures → Limit template | `lim┬(n→∞) (a_n)`: `m:limLow` inside `m:func`'s `m:fName` |
| 8 | `sin θ` | typed | `sin  θ`: an `m:func` with an empty argument, then a run starting with U+2008 |
| 9 | `√(3&x)` | Structures → cube-root template | `√(3&x)` |

## Not covered

Five planned constructs are not in the file. Word for the web's equation editor has no matrix, equation-array or
group-character (underbrace) structures, and its accent and overbar templates did not apply to their content
reliably:

- 7 `[■(1&0@0&1)]` (`m:m`)
- 10 `█(a=1@b=2)` (`m:eqArr`)
- 11 `⏟(a+b)` (`m:groupChr`)
- 12 `x̂` (`m:acc`)
- 13 `\overline{x}` (`m:bar`)

These stay covered by hand-written OMML in `parse.test.ts` and `linear.test.ts`, which follows ECMA-376 §22.1.2.
