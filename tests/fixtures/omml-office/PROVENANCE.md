# omml-office fixtures: provenance

Real Office markup for equations in PowerPoint slides and Excel drawings.

- Authored with: Microsoft PowerPoint for Mac 16.115 and Microsoft Excel for Mac 16.115 (CFBundleShortVersionString), zh-TW UI.
- Captured: 2026-12-07 (the stage 4b brief was dated 2026-12-06; the session ran past midnight, local time CST).
- How: a new blank presentation and a new blank workbook, three text boxes each (named boxA, boxB, boxC). Text and boxes were created through AppleScript. Each equation was inserted with Insert > Equation (a placeholder in the focused text box) and typed in linear format through System Events keystrokes (no IME; input source was English). Office built the professional form on the trailing space. Saved with the apps' own Save As (.pptx / .xlsx). Nothing was edited by hand afterwards. The XML files are byte-identical copies of the entries in the zip files.

## Files

| file | source entry |
| --- | --- |
| slide-equations.pptx | the saved presentation |
| slide-equations.xml | ppt/slides/slide1.xml |
| fallback-slide-a.png, -b.png, -c.png | ppt/media/image1.png, image2.png, image3.png (rId2, rId3, rId4: boxA, boxB, boxC) |
| drawing-equations.xlsx | the saved workbook |
| drawing-equations.xml | xl/drawings/drawing1.xml |

There is NO fallback-drawing.png: Excel writes no picture fallback (see below), and the xlsx has no xl/media folder.

## PowerPoint (slide-equations.xml)

Each box is a `mc:AlternateContent`: `mc:Choice Requires="a14"` holds the real `p:sp` with `a14:m` containing the OMML; `mc:Fallback` holds a copy of the `p:sp` whose `spPr` is a `a:blipFill` picture (r:embed to the PNG) with locked `a:spLocks` and the text ` `.

- boxA: the paragraph `Area = ` (ordinary `a:r` run) followed by an inline equation `πr^2 cm` (`a14:m` containing a bare `m:oMath`, no `m:oMathPara`). The fallback picture is of the whole box (text and equation together). bodyPr has `a:spAutoFit`.
- boxB: the display equation `x=(-b±√(b^2-4ac))/(2a)` alone in its paragraph (`a14:m` > `m:oMathPara` > `m:oMath` with `m:f`, `m:rad`, `m:sSup`). bodyPr has `a:spAutoFit`.
- boxC: a long equation `y=a_0+a_1 x+...+a_9 x^9` in a 260 x 70 pt box set to "shrink text on overflow" in Format Shape. Also an `m:oMathPara`. PowerPoint wrote `<a:normAutofit fontScale="55000" lnSpcReduction="20000"/>` (fontScale present). Equation runs carry `sz="2800"` in their `a:rPr`; the 55% scale is only in the bodyPr.

Display box (boxB): PowerPoint wrote no `a:pPr` at all (no `algn`), and `m:oMathPara` has no `m:oMathParaPr` and no `m:jc`. The display equation is centred by default, and nothing in the markup says so. Same for boxC. A renderer must treat "oMathPara with no `m:jc`" as centred, regardless of the paragraph alignment (the paragraph is left-aligned by default).

Not covered: left/right-justified display equations (`m:jc`), equation numbering, equation-array wrapping.

## Excel (drawing-equations.xml)

Each box is a `mc:AlternateContent` with `mc:Choice Requires="a14"` (the `xdr:sp` text box with `a14:m`) and an `mc:Fallback`. The fallback is NOT a picture: it is the same shape with the equation as linear plain text in an `a:t` run (for example `𝑥=(−𝑏±√(𝑏^2−4𝑎𝑐))/2𝑎`, using math-italic code points). No `a:blip`, no `xl/media`.

- boxA: `Area = ` run plus an inline `m:oMath` (no `m:oMathPara`) inside `a14:m`. Fallback text: `Area = ` and `𝜋𝑟^2 𝑐𝑚`.
- boxB: display equation alone, as `m:oMathPara` > `m:oMath`; no `m:oMathParaPr`, no `m:jc`, no `a:pPr`.
- boxC: the same long equation as the PowerPoint boxC, as `m:oMathPara`. **Excel cannot do shrink-on-overflow**: Format Shape > Text Box offers only "resize shape to fit text" and "allow text to overflow shape". The bodyPr of every Excel box is `vertOverflow="clip" horzOverflow="clip" vert="horz" rtlCol="0" anchor="t"` with no autofit child, so there is no `a:normAutofit` and no `fontScale` to test. The equation wrapped to three lines inside its 260 x 70 pt box (it fits at 11 pt).
- Equation runs in Excel are 11 pt (`sz="1100"`).

## Scrubbing
Before commit, the author name in `docProps/core.xml` (`dc:creator`, `cp:lastModifiedBy`) was replaced by `officeview` in both zip files, and the `x15ac:absPath` element (the local save folder) was removed from `xl/workbook.xml`. No slide, drawing or media entry was changed.
