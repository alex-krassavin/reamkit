# Changelog

All notable changes to **Ream** (`reamkit`) are documented here. The project
follows [Semantic Versioning](https://semver.org/).

## 1.40.1

A patch about what a slide deck looks like as a Word document, and about two
faults beside it: links a written document should not have, and WordArt that
was a blot in SVG. All five faults are in 1.40.0. The PDF, HTML, Markdown and
`.xlsx` output does not change.

Word was not run for this release. The rules the first three follow were
measured in it earlier, on files of our own, and the pages named here are
Ream's own of the written documents.

### Fixed

- **A slide's table stays on its slide** when a deck is written as `.docx`.
  Word hangs a floating table off the paragraph after it, and after the last
  table of a slide that is the one that opens the next page: the table came
  out a slide late. It has a paragraph of its own now, one point high.

- **…and keeps its columns' widths.** Only the grid was written, which Word
  does not go by: it gave each column the room its words ask for, and a wide
  table ran off the slide. The layout is written as fixed.

- **Centred words stand in the middle of their box** in a deck or a sheet
  written as `.docx`, where the box does not wrap its text (`wrap="none"`).
  Word makes such a box as wide as its longest line and leaves its left side
  where it is, so a centred title moved to the left and its coloured box ended
  with the words. Where every line surely fits, the box is now written as one
  that wraps, which looks the same. One whose words may be wider than it is
  written as before.

- **A written `.docx` has no link that would run something.** A link kept
  whatever target its file had, `javascript:` and `ms-msdt:` too. Web and mail
  addresses, files, `ftp:`, `ftps:`, `tel:` and addresses beside the document
  are kept. Any other link is written as plain words and told as a loss
  (`hyperlinks`), so `strict: true` now refuses such a file. PDF, SVG, HTML
  and Markdown have always left them out.

- **WordArt with a line round its letters** was a blot in SVG: the line was
  stretched with the letters, and at 1 pt grew as wide as a letter is tall.
  It is as wide as the file states. The PDF had it right.

Over the 484 `.pptx` test decks this changes the `.docx` of 78. In those and
three old `.ppt` files, 727 of 23 771 words were not on their slide's page or
lay off the paper, and 76 are now; 3 700 more stood well off their place, and
1 799 do now.

### Internals

- The tools Ream is built and checked with were updated for security
  advisories, and `@tanstack/config` gave way to its two current packages.
  None of them is part of the library, whose own dependencies are the same.

## 1.40.0

A release about what stands on a page beside its running text. Word's own
"DRAFT" watermark is a watermark again, formulas are set as Word sets them,
and tables and text boxes stand where Word stands them. Old `.ppt` decks
have their arrows, slide numbers and symbols, and pictures in the old EMF
and WMF formats the words and charts they had lost. A `.doc` no longer
prints what a tracked change deleted.

Read **Changed** before you upgrade: a text box cuts the text it has no room
for, which `strict` refuses, and tables in Word documents move. Where a
bullet says a rule is Word's, it was measured in Word for Mac, on files of
our own. Nothing was printed from PowerPoint or Excel for this release: what
is said of decks, sheets and metafiles follows their specifications, and was
compared with LibreOffice's pages.

### Added

- **Formulas are set as Word sets them.**
  - Every bracket but ( [ { was drawn as a bar, so ⌊x⌋ and ⟨x⟩ read as |x|.
    Most integrals were empty boxes, and so were letters of the script,
    Fraktur and double-struck alphabets, or plain letters. Each is drawn as
    what it is, and a typed hyphen is a minus.
  - A formula in a line of text and one on a line of its own each have
    Word's sizes, and Word's room about operators. A long one ran off the
    page; it goes on in the next line, an inch in where there is room.
  - Frames, phantoms, slanted fractions and points of alignment are read.
  - A `.docx` written from the document keeps all of it. The parts of a
    pre-script (`m:sPre`) were written in an order the schema does not
    allow, in every version before.

- **Formulas in the text of a drawing** (`a14:m`): on a slide, in a shape on
  a sheet and in a SmartArt node. They were left out, and reported as a
  loss. Where the file keeps a picture of the shape, that picture is still
  what is drawn.

- **Objects embedded in a sheet** show the picture their program left of
  them, an icon or a page of the file, on the cells the object names.
  Nothing was drawn. One the workbook holds no picture of is still reported.

### Changed

- **A text box cuts the text it has no room for, as Word does.** The text
  ran on over the page.
  - The words stay in the PDF behind the cut, where a search finds them, and
    Markdown, HTML and `.docx` hold them whole.
  - Lines that can no longer be read are reported as `dropped`, so
    **`strict: true` refuses such a file**: three of our 2283 Office test
    files, converted to PDF.
  - Text in a font Ream has neither the face of nor one as wide for is not
    cut, since the letters that stand in may take more room than the font's
    own.

- **Text boxes are as large as in Word.** One that does not wrap its text is
  as wide as its longest line, which puts the page number of many a footer
  in the middle, not at the left. A box sized as a share of the page takes
  that share. An old-style (VML) box keeps its insets, its anchor and its
  vertical text, and shrinks or grows to its text where it says so. A locked
  canvas is one picture, its words at the scale of its shapes.

- **Tables in Word documents stand where Word stands them**, by the
  document's compatibility mode. Under `'libreoffice'` they follow
  LibreOffice.
  - Up to mode 14 a table hangs out of its column by its first cell's margin
    only where it or its style states an indent. All did.
  - A centred or right-aligned table wider than its room spills over it as in
    Word, and one read from right to left (`w:bidiVisual`) begins at the
    right.
  - A table in a cell takes the outer table's layout, and the empty
    paragraph after it has no height. A floating table is placed by its
    cells' text or its rules, as the mode has it.
  - A `.docx` written from the document keeps the direction, the margins and
    the indent, and HTML gives a right-to-left table `dir="rtl"`.

- **`strict: true` accepts files it refused**, twelve of the same 2283, where
  what was missing is now drawn: signs of a formula, a formula on a slide,
  embedded objects, and the symbols of a deck.

### Fixed

- **Word's text watermark** ("DRAFT", "CONFIDENTIAL", from Design >
  Watermark) came out black, upright and in the line of the header, and
  pushed the text of every page down. Beside a picture it was missing, and
  in a `.doc` it was left out and reported as a loss. It stands where Word
  puts it, behind the text, turned, in its own colour and opacity, on first
  and even pages too, and a `.docx` written from either keeps it.

- **Text deleted with tracked changes is no longer printed from a `.doc`.**
  It stood beside what replaced it, with no loss: a contract's table said
  "13,44430,000" for "30,000". Convert again any reviewed `.doc` whose
  output matters. Deleted runs, pictures, notes, fields and table rows are
  left out of every output, and inserted text stays, as in a `.docx`. A
  paragraph deleted whole still leaves an empty one in both, with its number
  in a list.

- **Picture watermarks and washed-out pictures** were too dark. A picture's
  brightness and contrast change its colours as Word prints them. PDF/A and
  JPEG 2000 pictures keep the veil that stood in for it, and HTML shows the
  picture plain.

- **WordArt fills its shape** in Word documents, old-style and new, a
  `.doc`'s among it, and keeps its fill, opacity and outline in a written
  `.docx`. The arches, circles and buttons are still set straight.

- **Letters have the fill, transparency and outline Word gives them** (Text
  Effects, `w14:textFill` and `w14:textOutline`). A title filled with orange
  was black. A gradient is drawn in its mean colour and a dashed outline
  solid; shadows and glows are not drawn, and white letters that show only
  by one get a thin edge in its colour. Under `'libreoffice'` this holds for
  WordArt alone, as in LibreOffice.

- **Lists that had lost their numbers.** A list that links to a list style
  (`w:numStyleLink`) came out without numbers, bullets or indents, and no
  loss said so. A level starts again, or counts on, where `w:lvlRestart` or
  a `.doc` says. Where that names the level just before, Word prints no
  number; Ream keeps it.

- **Several pictures in one paragraph.** Where one of them was old-style, as
  the formulas of older documents are, only the first was drawn. A run that
  holds words and a picture lost one or the other.

- **A shape or a chart in a line with something else** stands centred or
  right where its paragraph does, and on the page the paragraph opens. It
  stood at the left, or at the foot of the page before.

- **Mirrored shapes and bent connectors.** A shape of a `.ppt` or a `.doc`
  mirrored on one axis turned the wrong way. An elbow or curved connector
  bends where it says; all bent in the middle. A level line of an old-style
  drawing slanted, and a level arrow could be missing.

- **EMF and WMF pictures**, in every format.
  - An EMF fills its box with the frame its header states. An icon with a
    caption came out too large, in one file 16 times as wide.
  - Its words are set in the font the picture names, as far apart as it
    says. They were in one font whatever it named, a Chinese caption was
    boxes, and a formula could be one heap of letters.
  - A WMF keeps the legends, axis words, pies and figures it lost to a clip
    that had been lifted.

- **Symbols and raised text on slides**, in `.ppt`, `.pptx` and the shapes of
  a sheet. A symbol font's letters were empty boxes: "ε = 4.0" said
  "□ = 4.0". Raised and lowered text stood on the line at full size, so CO₂
  said CO2. HTML, Markdown and `.docx` have both.

- **Old `.ppt` decks.**
  - Lines and arrows that stand upright or level were missing, and so was
    every line that leaves its colour to the format. Width, dashes and
    arrowheads are read, and a slide is painted in the file's order;
    pictures hid the arrows into them.
  - Slide numbers, dates and footers show what they stand for, where a "*"
    was printed. A date that is to be the day the file is opened is left
    empty, and only the general loss every `.ppt` has says so.
  - The words of a placeholder are found where an empty one stands before
    it. A first slide could lose its list.

### Internals

- The model gains, among others, `RunProperties.textAlpha` and `scriptRise`,
  the math nodes `borderBox` and `phantom`, `restartAfter` on a list level
  and `rightToLeft` on a table. A shape's text has no `fitToBox` now:
  old-style WordArt has a `warp`, as the new kind has.
- The skills and the scope guide say what is cut, drawn and left out now.

## 1.39.0

A release about Word documents again, and the charts, workbooks and decks
beside them. Charts draw much more of what they hold, and stock and radar
charts are drawn at all. Arabic letters join, brackets face the text they
enclose, and right-to-left text is ordered as Word orders it. Sections,
drawings, borders and page numbers stand where Word prints them, and a
document written as `.docx` keeps what was read.

Read **Changed** before you upgrade: `createConverter` lays out PDF and SVG
as `Ream` does, `strict` refuses more files, and hidden text is no longer
printed. Where a bullet says a rule is Word's, Excel's or PowerPoint's, it
was measured there, on files of our own, unless the bullet or the scope
guide says otherwise. It names the `layoutProfile` where a rule is limited
to one.

### Added

- **Charts draw more of what they hold**, and it is written back to `.docx`
  and `.xlsx`. Set as Excel prints it; Word and PowerPoint are taken to do
  the same.
  - Stock and radar charts, each an empty frame before, with the high-low
    lines, drop lines and up and down bars a line chart may have too. The
    colours of one that states none follow LibreOffice.
  - Data labels say what their switches ask, or the words their author
    typed, and stand on the side they name or where they were moved. Outside
    a pie a label was its point's value alone, and a scatter, an area and a
    line over bars had none. An `.xls` chart's labels are still not read.
  - Tick marks and minor gridlines. Every axis was a bare line.
  - An axis in dates (`c:dateAx`) spaces its points by date; they stood one
    slot apart. The unit and step of one that states none are not measured.
  - A title or a legend stands where its author dragged it, and a chart
    pasted with its source formatting keeps its own colours, fonts and line
    widths (`a:themeOverride`).
  - A chart inside a group of shapes of a `.docx` or an `.xlsx`, which was
    passed over. No program was asked about its place.

- **Emoji.** An emoji no other face draws (😀 🎉 🧡) was its font's missing
  glyph. It is now set in Noto Emoji, in black and white, fetched as the
  other Noto faces are (from `@expo-google-fonts/noto-emoji`, through
  `fontFetch` where one is given) and only for a document that holds one.
  `ScriptKey` gains `'emoji'`, and a `fontProviders` chain is asked for it.
  A flag, a skin tone, a keycap or a family is one picture, never cut in
  two. Under `layoutProfile: 'word'` an emoji is an em wide wherever Word
  draws it in Apple Color Emoji.

- **Sections in the next column** (`w:type` `nextColumn`, and its like in a
  `.doc`) begin there, after a section of as many columns on the same paper,
  and are written back. They were read and written as `nextPage`. On its
  later pages such a section's columns are still as wide as the section's
  before it; under `'libreoffice'`, up to mode 14, it is a page of one
  column. A `.doc`'s section columns are read; its text stood in one.

- **A line break that clears drawings** (`w:br w:clear`) goes on below them,
  or in the next room that reaches the edge it names. It was read as any
  other break.

- **Underlines of every kind Word names** are read from a `.docx` and a
  `.doc`, written back, and drawn with Word's dashes and waves. `words`, the
  long and dot-dash kinds, the heavy dash and the heavy and double waves
  were no underline, or a single rule from a `.doc`. In a deck, a sheet's
  shape or a text box, an underline takes its own kind and colour
  (`a:uFill`); every one was a single rule in the text's colour.

- **Lines, arrows and connectors on a sheet** (`xdr:cxnSp`) are drawn. They
  were not read. Curved connectors, and elbows of four and five legs, were
  rectangles in every format. No program was asked about either.

- **Chart sheets of an `.xls`** were left out without a word. Each is a page
  of its own, as Excel prints it.

- **Japanese era dates in workbooks.** The codes `g` to `ggg`, `e` and `ee`
  were printed as letters. They print the era and its year in a Japanese
  locale, and the year alone in any other, as in Excel.

### Changed

- **`createConverter().convert` lays out PDF and SVG as `Ream` does.** It
  had a way of its own, and gave wrong output without saying so:
  - **An `.xls` converted to PDF with `encrypt` came out unencrypted**, and
    one with `signature` unsigned: of the page options it took only `pdfA`,
    `info` and `section`. Convert again any such file that has to be
    protected. An `.xlsx` and a `.docx` were encrypted as asked.
  - To PDF, a `.pptx` came out as one blank page, with no loss. A `.doc`, a
    `.ppt` or a PDF was refused with an error.
  - The losses of reading the source were not reported, so `strict` let them
    pass.
  - Without fonts given, a workbook was set in one family whatever its cells
    name, and Han, Hangul and Arabic came out as boxes. SVG without fonts
    was refused.

  Both now give the same bytes and the same losses, for all seven formats.
  The output changes for callers who give no fonts, since each family and
  script is fetched. The converter still takes no password.

- **`strict: true` refuses more files, because more is reported.** All of
  this was left out or drawn plainer without a word:
  - Charts: a surface, bubble, pie-of-pie or bar-of-pie chart, whose frame
    stays empty; trend lines, error bars, a data table, the series lines of
    a stacked chart, the drop lines of an area chart, and shapes drawn over
    a chart. Reported as `degraded`: a 3-D line or area chart drawn flat,
    cylinders and cones as boxes, a logarithmic axis as linear, an `.xls`
    bubble chart as a scatter.
  - A chart whose part cannot be read, a sheet's chart of a kind new in
    Office 2016, a sheet's SmartArt with no cached drawing, and a formula in
    a drawing's text that no picture stands for.
  - In a workbook: cell notes the page setup does not print, embedded
    objects, and a grid clipped at its limits. Only `readXlsx` told of them.
    One cell note is enough to refuse a workbook, though Excel does not
    print it either. A metafile picture on a sheet that is drawn is no
    longer reported.
  - In a `.docx` Ream writes: a spreadsheet's data bars, icons and
    sparklines, letters stacked in a cell, a picture fill repeated at a
    stated size, an embedded font named and not embedded, and a picture
    whose bytes are missing.

- **What an author hid is not shown.**
  - Hidden text (`w:vanish`, and a `.doc`'s) was printed, and stood in the
    PDF's text layer, in SVG, HTML and Markdown. It is left out of all of
    them, as Word leaves it out of print, whether a run, a paragraph mark or
    a style hides it. A hidden item still counts in its list, a note whose
    reference is hidden is still printed, and a paragraph whose mark alone
    is hidden runs on into the next. No loss is reported. A `.docx` written
    from the document keeps the text, still hidden.
  - A shape, picture, chart or group hidden in the Selection Pane is left
    out in every Office format, and an `.xls` no longer prints its cell
    notes over the cells. In a `.docx`, a hidden picture or chart that
    stands in the line is printed and a hidden group there leaves its room
    blank, as Word has them. Excel and PowerPoint were not asked. A `.docx`
    written from the document does not hold what was left out.

- **A paragraph's direction is what its file states.** In every format, a
  paragraph that began with a Hebrew or Arabic letter was set right to left.
  A `.docx`, `.doc`, `.pptx` or `.ppt` paragraph now runs left to right,
  flush left, unless it says otherwise, as Word and PowerPoint set it. What
  a deck or a `.doc` says of it was not read, and is now. A sheet's cell
  with no reading order, and text read back from a PDF, still go by the
  first letter.

- **Word files that leave their defaults out, under
  `layoutProfile: 'word'`.** Where a package writes no `w:rPrDefault`,
  unnamed text is set as Word's own template sets it: the theme's minor
  font, Aptos with no theme, at 12pt. It was Times New Roman 10pt, which
  still holds under an empty one. With no `w:pPrDefault`, a paragraph that
  states no spacing has 8pt after it and lines of 278/240. Other fonts may
  be fetched.

### Fixed

- **Charts written to `.xlsx` and `.docx`.** Every series named cells of a
  `Sheet1` the file need not have, a scatter lacked the `c:scatterStyle` its
  schema requires, and a combination was written as bars. A chart in an
  `.xlsx` now names the cells it was read from, or states its values, as it
  does in a `.docx`; it keeps the lines, markers and axes it was read with,
  and is checked against the schema. In an `.xlsx` it is held by its cells
  again: each was placed in points, too narrow and off its cells in Excel.
  Workbooks written this way open in Excel with their charts' values right.

- **The columns of a section on a new page all begin at its own top
  margin.** Past the first, they began at that of the section before, and so
  did the rule between them.

- **Drawings that were missing.**
  - A chart in a table cell of a Word document was not drawn at all. A
    picture or a shape anchored in a cell, past the line where a page breaks
    the row, was on no page, and so was one in a turned cell ahead of its
    words. How Word sets drawings in cells is not measured.
  - Pictures in SmartArt nodes were empty on a slide, and in any diagram
    Ream lays out itself. So was a sheet's shape filled with a picture.

- **Text that was missing.** The runs inside `w:dir` and `w:bdo` never
  reached the page. They are set in the direction these name, except under
  `'libreoffice'`: LibreOffice ignores it. A footnote whose custom mark is
  only a blank was printed nowhere.

- **Page numbers are real wherever they stand.** `PAGE` and `NUMPAGES` in
  the text, a table, a text box or a note, and in a header's table or text
  box, printed the result the file stores: "1" for Word's "56". They print
  the real number, in the numerals of their section or their switch
  (`\* roman`), and so do `SECTIONPAGES` and `SECTION`, except under
  `'libreoffice'`. A locked field in the text and `PAGEREF` still print what
  is stored. A document whose stored numbers are wrong is laid out again, up
  to four times.

- **Sections begin, end and share a page where Word has them.** Under
  `'libreoffice'` they follow LibreOffice.
  - A page a continuous section shares keeps the header, footer, margins,
    borders and numerals of the section it began in. It had the last one's.
  - Up to compatibility mode 14, a continuous section goes to a new page
    where the page holds a footnote; in mode 15 it stays.
  - Columns are evened only where a continuous break ends them, and the rule
    between them stands beside its own columns alone.
  - A page break that ends a section leaves no blank page before one on a
    new page.

- **Text and drawings stand together as Word sets them.** Under
  `'libreoffice'` they follow LibreOffice.
  - A drawing wrapped top and bottom stood at the column's left, in the
    flow. It stands at its anchor, and lines and tables go below it.
  - Lines before a drawing's paragraph that the drawing reaches ran through
    it. They are set beside it, and several drawings beside a line leave it
    the room all of them leave.
  - A line takes a room beside a drawing where it is wider than 18pt and
    holds the line's first word; 36pt was asked for. Text begins there at
    the room's edge or its indent, not at the sum of both.
  - A VML shape whose `w10:wrap` names no type lets the text run through it.
    It was wrapped as a square.
  - A heading kept with the next paragraph stays with one a drawing is
    anchored in.
  - Words that a later filled shape, picture or shading covers are covered,
    in Word files, decks and sheets. They came out on top. PowerPoint and
    Excel are taken to paint as Word does.

- **Tables in Word documents.**
  - A row that runs on under repeated heading rows leaves room for them. A
    page could stand empty but for a line.
  - `w:pageBreakBefore` begins a page at any row whose first cell opens with
    it, except under `'libreoffice'`, which keeps to the table's first.
  - Up to mode 14, or where the document asks for it, a default paragraph
    style's left alignment and 12pt give way in a table to the table's
    style. `overrideTableStyleFontSizeAndJustification` is now read.
  - A cell's text keeps clear of a border thicker than its margins below
    mode 15 too.

- **Notes.** A section's `w:numStart` and `w:numRestart`, and a `.doc`'s,
  are read and written. A numeral format named in the settings part alone is
  not followed, as in Word; it was. A count that starts again on each page
  is not followed yet. Between two footnotes stands the larger of their
  spaces, not both, and a `.doc`'s notes open with the file's own separator.

- **Automatic spacing a style asks for**, as Word's "Normal (Web)" does, was
  none. It is 14pt, but not between the items of a list or at a table cell's
  top and foot.

- **Borders in Word's special patterns.** A 3-D, waved or hatched rule was
  one solid line, and a table's or a page's compound rule a double. Each is
  drawn line by line, in greys or in strokes, at Word's depth, and crossings
  in a table meet as Word's do. The pieces Word adds at the corners of a
  wave are not drawn, nor a coloured 3-D rule's shades. A paragraph's dashes
  grow with the rule. A `w:between` rule with no other rule is drawn. A
  `.doc`'s are drawn as a `.docx`'s, and a written `.docx` names the pattern
  the file named.

- **Page borders** hang from the line their space puts them on, not astride
  it, and meet at the corners as Word draws them. `w:shadow` and `w:display`
  are followed, dashes grow with the rule (except under `'libreoffice'`),
  and a `.doc`'s page borders are read.

- **A line may break at a soft hyphen**, and draws a hyphen there. It was
  dropped, and a word too wide for its line was cut between two letters.
  This holds in Hebrew and Arabic too, and for a `.doc`'s optional hyphens.
  Under `'word'` a U+00AD typed in the text is always drawn and breaks
  nothing, as in Word.

- **Frames, drop caps and text boxes.**
  - A frame's words are cut to the frame, so an exact frame's overflow no
    longer runs over the text below it. A line that begins at a drop cap's
    foot stands at the margin.
  - Text in some twenty more preset shapes stands in the shape's own text
    rectangle, not its whole box; a box that grows to its text grows by it,
    and a flip mirrors it. A line in a text box or a turned cell keeps its
    paragraph's indents.

- **Condensed and expanded text** (`w:w`) in a `.docx` was drawn at its full
  width. It is read and laid out at its share.

- **Small capitals and form checkboxes, under `layoutProfile: 'word'`,** are
  set as Word sets them: small letters at four fifths to the half point, on
  the line of the full size, and a checkbox as a drawn square at its
  `w:size`.

- **An inline picture of a `.doc` stands in its line.** It followed its
  paragraph's text. An inline shape still does.

- **Arabic letters join.** In Noto Sans Arabic, the face Ream fetches, every
  letter was drawn in its isolated form. Each now takes the form its
  neighbours give it, lam and alef are one ligature, and the PDF reads back
  as written. A face you supply that has neither single substitutions nor
  presentation forms still draws its letters apart, and vowel marks are not
  moved to their anchors.

- **Right-to-left text is ordered as Unicode asks**, in every profile.
  - Brackets, quotation marks and paired signs face the text they enclose.
    The text layer keeps them as written.
  - Mathematical operators, arrows and shapes take the direction around
    them. They counted as left-to-right letters.
  - Latin after Hebrew marked `w:rtl` in a right-to-left paragraph stands at
    the line's end, not beside its start.
  - A run's shading, underline and strike lie under its own letters, not its
    neighbour's.

- **Runs marked `w:rtl` or `w:cs` take their own bold, italic and size**
  (`w:bCs`, `w:iCs`, `w:szCs`), which were not read: every character in
  them, at 10pt where no size is stated. They took the Latin ones. Under
  `'libreoffice'` this goes by each character's script.

- **Under `layoutProfile: 'word'`, right-to-left runs are set as Word sets
  them.**
  - Each stretch of runs that agree in `w:rtl` is ordered on its own, and so
    is a list's number.
  - Numbers follow the run's language (`w:lang w:bidi`, now read). Under
    Arabic, or where none is stated, "4-5" is drawn "5-4" and the parts of a
    date with slashes stand in reverse; under Hebrew both stay whole. Digits
    take the run's Latin font, except under Hebrew and Yiddish.
  - An italic is the upright face leaning, except under Hebrew, Yiddish,
    Syriac and Divehi, which have the true italic.
  - List numbers, bullets, note marks and page numbers take Word's font,
    size, bold and side.
  - Direction marks and embeddings are neither drawn nor measured, and an
    isolate isolates nothing.

- **Hebrew and Arabic are as wide as in the font named.** The stand-ins draw
  Hebrew 13% wider than Times New Roman and 8% wider than Arial, and Arabic
  a fifth wider than Arial and narrower than Courier New. Text in these
  fonts is scaled to their widths, in every profile.

- **Under `layoutProfile: 'word'`, symbols stand on the line of the face
  Word draws them in.** A symbol, a currency sign or a fraction the run's
  font lacks stood on the line of the face Ream drew it in. MS Gothic and
  faces like it draw each sign in the middle of its cell, and a list marker
  follows its level's `w:hint`.

- **Han is drawn in the forms of the font named**, Japanese, Chinese or
  Korean, before the run's language is asked. A `.pptx`'s and a `.ppt`'s
  East Asian fonts are read, and the languages of a `.ppt` and an `.xls`.

- **No boxes where nothing should show.** A variation selector, a word
  joiner or a tag that no face has takes no room. Under `'ream'` and
  `'libreoffice'` a character no face draws reads back from the PDF as
  itself, not as U+FFFD.

- **`layoutProfile: 'libreoffice'` follows LibreOffice further.** Each
  character of a Word document is set by its own script and a paragraph
  ordered by its own direction, whatever `w:rtl` its runs state. The line
  over the notes is LibreOffice's own. A symbol font's code reads back as
  the code.

- **Shapes as their definitions draw them.** A cube, a decision, a
  terminator, a rectangular callout, a folded corner and a smiley face were
  plain rectangles, and the slants, shafts and corners of arrows, trapezoids
  and polygons were measured on the wrong side. A cube's, a bevel's and a
  can's faces are shaded as in Word. Each preset dash is its own pattern.
  Upright text in a shape turned a quarter is set level.

- **SmartArt's words** stand in the rectangle the diagram states, in the
  theme's font, on slides and in documents. They stood in the middle of
  their node, or under the ring inside it. LibreOffice was the only
  reference.

- **A chart is set as Office sets it.**
  - A chart's text in a `.docx` or `.pptx` takes the size, weight, colour
    and font it states; all of it was grey, 9pt and 13pt. What is unsaid is
    10pt black in the theme's font, as in Word, and in PowerPoint by
    analogy. Chinese, Japanese and Korean text is no longer boxes.
  - A series is drawn at its own width and dash, with the marker it names;
    every line was 1.5pt and solid. Axes, gridlines and frames take the
    theme's width and Office's greys.
  - Category labels that do not fit are turned before any is left out, and a
    value axis is cut into steps by its own length and its labels' size.
  - A series plots its cells' values, not the text they print: "$1,000" and
    "50%" plotted as 0. Hidden cells are left out, an empty one is a gap, a
    zero or a bridge as the chart says, values written in the chart itself
    are read, and a category axis prints dates, not serial numbers.

- **An `.xls` chart is drawn from its own records.** Its lines, fills,
  markers, titles, legend, number formats, stacking and second axis are
  read, and it stands in its anchor. It took an `.xlsx`'s defaults, at a
  fixed size where the flow had reached.

- **A sheet's drawings print as Excel prints them.**
  - They are painted in the order the file writes them, not kind by kind.
  - A picture is turned and mirrored as it states, a turned drawing prints
    on every page it spans, and a sheet fitted to its page shrinks its
    drawings' text and outlines too.
  - A text box sets its text in the theme's font, on each font's own line,
    and cuts it, or ends it in "…", where it says so. The sheet prints down
    to the box's last line.
  - A sheet with no cells prints its drawings, and one with no values its
    filled and ruled cells.

- **Hidden rows, columns and sheets of an `.xls` are not printed.** All
  were. An `.xlsx` written from either format keeps them hidden, and the
  sheet's default column width and row height; both were lost.

- **Formats and direction in workbooks.** A cell formatted as a month alone
  (`mmm`) printed the letters. A `x16r2:formatCode16` is read before the
  `formatCode` beside it, as in Excel. An `.xls`'s reading order is read,
  and a General cell keeps the side of its first letter whatever the order.

- **A deck's text takes its styles as PowerPoint gives them.**
  - A text box starts from the deck's default text style, a placeholder from
    the master's, and either from PowerPoint's own where the deck states
    none.
  - A shape's or a cell's own `a:lstStyle`, a paragraph's `marR` and a run's
    `a:highlight` are read. Spacing in points replaces an inherited fraction
    of a line, and a level that states no indent has none, not half an inch
    a level.
  - An empty paragraph draws no bullet, takes no number and stands at its
    mark's size.
  - A bullet takes the colour, size and font its nearest level gives it, an
    ordinary font's as LibreOffice draws it. "••" is one dot, and a large
    bullet no longer pushes its line down.
  - Text centred in its box, or at its foot, leaves out the space after the
    last paragraph.

- **A slide's tables are set as PowerPoint sets them.** Cells keep their
  margins and their anchor, in the theme's minor font. A style's rules stand
  on the edges of the part they belong to, its bands and fills are laid as
  PowerPoint lays them, and a rule takes its own dash. A turned or stacked
  cell breaks its lines at the height of its rows, and a word too wide for a
  cell is cut. Medium Style 1 and Light Style 1 - Accent 1, which decks name
  without defining, are known.

- **A `.ppt` reads its text boxes and styles**, as LibreOffice reads them. A
  box has its own insets, anchor, turn and no-wrap; every one was wrapped,
  level and at the top. Empty paragraphs are kept, a level starts from the
  one above it, a half or quarter body takes the body's bullets, a box's
  ruler sets its margins, and a bullet has its own font and size.

- **A document written as `.docx` keeps what was read.** The writer left
  out, and did not say so:
  - contextual spacing, complex-script bold, italic and size, a list level's
    tabs and formatting, the default languages, the document grid, `w:ptab`,
    `w:sym`, form checkboxes, and a page number with no stored result;
  - a floating table's place, page borders, line numbers, the gutter, the
    rule between columns, the background, picture bullets, the font table,
    the theme, and the title, author and dates;
  - a drawing's anchor, line, fill, shadow, arrowheads and linked boxes.

  In LibreOffice most copies now lay out as their originals; three, with a
  floating table, lists and page borders, were printed in Word too, and
  match. An `.xlsx` is still written without pictures, shapes, comments,
  hyperlinks, headers, footers and the formats of whole columns and rows,
  and no loss says so.

- **Text after a picture or a cut line keeps its own weight in the PDF.** A
  line after a picture, a formula, a turned line or a clipped cell could
  take the bold stroke or the letter width of a run before it.

- **Also in Word documents:** line numbers stand 9pt from the text in a
  section of several columns, not 18; `w:start` counts the lines passed over
  before the first number; a chart in a note, an equation's size and the
  curves of Word's WordArt are read.

### Internals

- The bidi class and mirror of every character come from a table generated
  from ICU 79.1 (Unicode 18.0) by `scripts/build-bidi-table.ts`, and the
  emoji no fetched face draws from `scripts/build-emoji-gap.ts`.
- `Ream` and `createConverter` share one list of readers
  (`src/core/converter/readers.ts`).
- The skills and the scope guide say what is read, drawn, written and left
  out now, and that `createConverter` brings every reader and writer into a
  bundle.
- The tests check written charts against the chart schema, and none
  downloads Noto Emoji. A timing test of a chart's point overrides no longer
  reads a clock.
- The model gains, among others, `RunProperties.hidden`, `boldCs`,
  `italicCs`, `fontSizeCsPt` and `bidiLang`, `Run.clearBreak`,
  `'nextColumn'` as a `sectionStart`, nine underline styles, `Chart.undrawn`
  and the `'radar'` chart type. `Run.field` can be `SECTIONPAGES` or
  `SECTION`.

## 1.38.0

A release about Word documents, old and new, set where Word sets them. The
`.doc` reader now reads Word 6.0 and Word 95 files, footnotes and endnotes,
text boxes, autoshapes and metafile pictures, and hands a `.doc`'s lists on
to `.docx` as Word lists. List numbers come in every format Word prints,
spelled out in twelve languages. Notes, tables, frames, drop caps, borders
and shading are laid out as Word lays them out, and Word's fonts are
followed further: the faces it substitutes, the symbols it reads, the bold
it makes and the line each face stands on.

Many of these fixes hold under `layoutProfile: 'word'`, the profile that
sets a Word document as Word sets it; a bullet says so where a fix is
limited to it. The rest hold in every profile. Each rule was measured in
Word for Mac on probe documents of our own, read back through AppleScript
and Word's own PDF.

### Added

- **Word 6.0 and Word 95 `.doc` files are read.** Such a file came out as
  one empty page, with a loss that read as if it held nothing. It is now
  read as a Word 97 file is: its text, styles, fonts, sections, headers and
  footers, and tables with their borders and shading. Its eight-bit text is
  decoded in each run's own code page, Shift-JIS, GBK, Big5 and Hangul
  included, and a fast-saved file reads too. Its drawing objects, automatic
  numbering, footnotes, endnotes and comments are not read yet, and a
  `degraded` loss names them.

- **A `.doc`'s footnotes and endnotes.** Their references were dropped and
  the notes went unread. Each note is now read from its story as the body
  is, with its tables, pictures and lists. A reference takes the number the
  layout gives it, or prints its own mark where it has one, in the numerals
  its section names.

- **A `.doc`'s drawings.** Only inline rasters were drawn; the rest was
  dropped or counted in the loss report. Now:
  - A floating JPEG or PNG is placed and wrapped as its anchor says.
  - A text box holds its text, set in by its insets; linked boxes form a
    chain.
  - An autoshape is drawn as its preset or its own freeform path, with its
    fill (solid, shaded or picture), its outline (colour, width, dashes,
    arrowheads), its rotation and its flips. Where it states nothing it is
    white with a black 0.75pt line, as in Word.
  - A group lays its members out in its own coordinates.
  - A WMF or EMF picture is drawn, inline or floating. One that still can't
    be read, such as a Mac PICT, is counted in the drawings loss.
  - A shape Word saves in line (as a `SHAPE` field) stands in line with its
    height, and keeps its paragraph's page break and keep with next.

  A shape placed against the page stood against the margin; it now stands
  where Word puts it. A shape with neither a preset nor a path of its own,
  a freeform built from shape formulas, and a text box whose text is
  missing are still reported as not read.

- **A `.doc`'s lists reach `.docx` as Word lists.** The `.doc` reader now
  gives the document its numbering, as a `.docx` has it: each list with its
  levels (format, template, start, what follows the number, legal
  numbering, indents, stops and the number's formatting) and each override
  with its restarts. Written as `.docx`, a `.doc` opens in Word with its
  lists numbered and indented as the `.doc` reads them; before, its numbers
  were text. They count as Word counts them: per list across its overrides,
  a bullet restarting the levels below it, a legal level numbering those
  above it in digits.

- **List numbers in every format Word prints.** A list or page number is
  now printed in each of the 60 formats of ECMA-376 §17.18.59 and the nine
  Word adds (Greek, three zero-padded, Turkish, Bulgarian), as Word for Mac
  prints them. Where Ream knew a format it often numbered otherwise:
  - `upperLetter` 28 is BB, not AB;
  - `chicago` and the Hebrew and Arabic letters run in periods of their
    own;
  - `ideographDigital` writes 〇, `koreanCounting` Hangul, and
    `chineseCountingThousand` fills a gap with one 〇 (一百〇一);
  - an alphabet's or a Roman numeral's 0 is one space.

  Word's own formats, written as a custom `w:numFmt` in
  `mc:AlternateContent`, are read and written back, decimal as the
  fallback. A `.doc`'s format codes are each read as their format; a code
  of no format prints no number, as in Word.

- **List numbers in words in twelve languages.** `cardinalText`,
  `ordinalText` and `ordinal` follow the language of the paragraph mark
  (the document's default, the paragraph style's, the mark's), as Word
  does. They were spelled in English, Russian and German only, and are now
  spelled in French, Spanish, Italian, Portuguese, Polish, Ukrainian,
  Dutch, Turkish and Swedish too, with Word's own forms, regional variants
  spelled as their language. `ordinal` takes the marks of French, Dutch,
  Swedish, Spanish, Portuguese, Italian, Polish and Turkish as well. Any
  other language is spelled in English, as Word spells it. From a
  million up Word prints nothing, in every language, and so does Ream (it
  printed "One million" in English and digits in German and Russian). A
  `.doc`'s runs now carry their language, so its numbers are spelled in it
  too.

- **Drop caps.** `w:dropCap` and `w:lines` were read nowhere, so a drop cap
  stood on a line of its own above its paragraph. It now stands as Word
  sets it: as wide as its letter and as tall as its lines, at the column's
  edge, the paragraph's lines running beside it `w:hSpace` off, down to the
  line that starts at its foot. A margin drop cap stands in the margin. The
  letter is cut below the last line beside it, on a whole point. This
  holds in headers and footers too, and in a `.doc`, whose frames and drop
  caps are now read.
  - `w:position`, raised or lowered text, is read (from a `.doc` too) and
    written back. The line grows with it, as in Word.

- **Mathematics in Noto Sans Math.** The mathematical characters the Latin
  substitutes lack (∈ ∀ ⟨ ⨁ ⦃) were boxes, and so were most arrows
  (↚ ↦ ⇒ ⇄). Word draws them in Cambria Math. Ream now draws them in Noto
  Sans Math, fetched like the other Noto faces (through `fontFetch` where
  one is given) when a document holds one. `ScriptKey`
  gains `'math'`, and a `fontProviders` chain is asked for it. Under
  `layoutProfile: 'word'` these characters stand on Cambria Math's line,
  not on Noto Sans Math's taller one, and a bold one is widened as Word
  widens Cambria Math.

### Changed

- **Under `layoutProfile: 'word'`, a Word document's unnamed font and size,
  and the fonts Word lacks, are Word's.** This changes which faces are
  fetched and what a `fontProviders` chain is asked for. Without the
  profile nothing changes.
  - Text that no layer names a font for (no `w:rFonts` on the run, in its
    styles or in `w:docDefaults`) is Times New Roman, in its Latin and its
    complex-script slots: Tinos is fetched and a chain is asked for Times
    New Roman. It was Arimo, which still draws what the face lacks, such
    as ₸.
  - Text that no layer gives a size is 10pt. It was 11pt.
  - A font the document does not embed, no provider answers by name and
    Word for Mac does not have is set in the face Word substitutes, read
    from the document's font table (a `.doc`'s too), even a name Ream's
    own tables know, such as Liberation Mono:
    1. an East Asian character set first: Shift-JIS Yu Gothic, Hangul
       Batang or Malgun Gothic, GB2312 SimSun or Microsoft YaHei, Big5
       PMingLiU or Microsoft JhengHei, by family and alternative;
    2. Word's own reading of a name: Arial Bold is Arial, Verdana-Bold
       Verdana, Liberation Serif Times New Roman, Helv Arial; a name Word
       has with Bold, Italic, Regular or the like after it is that name's
       upright face, and a name it lacks with Bold Italic after it is
       Arial;
    3. the entry's alternative name, where Word has it;
    4. Hebrew, Arabic, Thai and Vietnamese entries by family;
    5. Cambria for a roman family or a name with no entry, Calibri for any
       other.

    A name in another script than Latin is Word's only where it names an
    Office face so (メイリオ, 宋体, 바탕); any other is set in Yu Gothic
    where it holds Han, Kana or Hangul, and in Cambria otherwise. What Word
    for Mac has is its own font list and the system's, cut to the names it
    was found to set in their own face: it lacks Heiti SC and PingFang SC.
  - A face Word has without Latin letters (Geeza Pro, Al Bayan, Arial
    Hebrew, the Noto faces of other scripts) lends the letters, digits and
    punctuation it lacks to Cambria, Calibri or Calibri Light, by Word's
    list, on that face's line. A chain is asked for the face lent to. They
    were drawn in Arimo.

- **HTML notes carry their labels as text.** The HTML writer numbered every
  note 1, 2, 3 and let the browser's `<ol>` print the numbers. Each label is
  now written at the reference and at the note, as the PDF prints it:
  footnotes in Arabic and endnotes in lower-case Roman numerals unless the
  document names others, and a custom mark as its run sets it. The list
  shows no numbers of its own; anchors and backlinks keep their names.
  Markdown keeps GFM footnotes, which number themselves.

### Fixed

- **A `.doc` reads what it states.** Much of what a Word 97 file says was
  dropped on the way in:
  - Tables: every row took the first row's cell edges, so a total row
    spanning four of five columns came out as five cells. The grid is now
    every row's edges, a cell spans what its own cover, and horizontal
    merges fold into the first cell. A cell of two paragraphs no longer
    breaks into two cells. Header rows repeat, and rows keep their height
    and can't-split; cells keep their padding (none stated is none) and
    vertical alignment, and the table its indent.
  - Table borders: every table had a black 0.5pt grid. Only the borders the
    file states are drawn now, in their exact colours, a cell's own taking
    sides away. Their line patterns (dotted, dashed, thin-thick and the
    rest) are read; every border was single or double.
  - Runs: text colour, highlight and shading; strike, capitals, small
    capitals, superscript and subscript, letter spacing, character scale,
    and raised or lowered text. Hidden text and double strikethrough are
    not read yet.
  - Paragraphs: line spacing (every paragraph came out single-spaced),
    shading, and borders with their spacing and the rule between
    paragraphs.
  - A list item stands where its level indents it, its number in the
    mark's formatting with the level's over it.
  - Every paragraph carries its mark's formatting, which sets the line an
    empty paragraph, a trailing break or a line of tabs leaves. Such a line
    took the default size.
  - An empty paragraph holds no character. It held a zero-width space,
    which a `.docx` written from it kept, and which an underlined mark drew.
  - Text that states no size is 10pt in every profile, as in Word; it was
    11pt.
  - Runs carry their right-to-left and complex-script flags.
  - A symbol is the character its font draws there; every one was set as
    `(`.
  - A framed paragraph keeps its frame: a framed page number stands where
    it is framed, not in the flow.

- **List numbers count where Word counts them.**
  - The items of headers and footers count in one count of their own, band
    after band in Word's order: a section's even header, header, even
    footer, footer, first-page header and footer, then the next section's.
    The `.docx` reader numbered each part from 1, and a `.doc` gave a
    band's items no number, only a generic bullet.
  - A list counts across all the footnotes in the order the body refers to
    them, and across all the endnotes apart. Every footnote's list started
    at 1. A note now numbers a paragraph its style numbers.

- **Notes print the numerals Word prints.** Endnotes print i, ii, iii and
  footnotes 1, 2, 3 where the document names no format; Ream numbered both
  1, 2, 3. A format the document names, in `w:footnotePr` and
  `w:endnotePr` in the settings or a section (or a `.doc`'s section), is
  printed and written back. A reference with a mark of its own
  (`w:customMarkFollows`) prints the mark and takes no number; Ream printed
  a number there and numbered the notes after it one too high.

- **Footnotes and endnotes stand where Word sets them.**
  - A note referred to from a table cell stands at the foot of its line's
    page. It followed the body. Each piece of a row broken over pages
    brings its own notes. A paragraph holding a note reference and a
    picture no longer loses the reference.
  - The separator is a paragraph of its own, taken from the notes part
    when the settings name it, else Word's own single line: its spacing,
    its line and any text print. The rule is 144pt long and a twentieth of
    its size thick, from the first line's indent, at the right in a
    right-to-left paragraph. Ream reserved a guessed 10pt and drew a fixed
    0.75pt rule.
  - Where a reference's line fits and its note does not, the line stays
    and the note goes on to the next page under the continuation
    separator, split line by line under widow control. Ream moved the line
    with its note. A carried note that fills the next page takes all of
    it.
  - The endnotes open with their separator, flowing on from the body and
    kept with the first note, and each page they go on to opens with the
    continuation separator.
  - In a section of columns, the notes follow the compatibility mode. Up
    to Word 2010 (mode 14) each column has its band under it. In Word 2013
    and later (mode 15) one band spans the page's foot, its notes in
    balanced columns of their own (`w15:footnoteColumns`, now read and
    written), and on a page the endnotes go on to, the continuation
    separator takes no room.
  - A note the page cannot hold whole is cut as Word cuts it in each mode.
    In mode 15 a line stays on its page only where all its notes begin
    there.
  - A table row whose line refers to a note breaks as text does, and widow
    control keeps a paragraph's lines under a note that goes on, as Word
    does in each mode.

- **A Word table's rules end and meet as Word draws them.** Rules were
  stroked with ends projecting half their width: a 6pt top overhung the
  table by 3pt on each side, and verticals ran through heavy tops and
  bottoms. In every profile now:
  - A horizontal reaches, square, over the heaviest vertical at each of its
    ends. A vertical stands between the foot of the rule above it and the
    head of the rule below. Inside the table the heavier rule runs
    through, and a table's side runs through an inside rule of another
    weight.
  - The rules along one edge hang from the top of the room the row gives
    them, not from its middle.
  - A corner is filled with one rule's colour, chosen as Word chooses it:
    by weight, then by darkness.
  - A cell that spans columns is ruled over its top column by column, from
    the cells above it. It took their heaviest rule across its whole width.
  - A cell with no borders of its own meets its neighbour with the table's
    inside border, left out only where both cells say none.

- **Double and outset borders as Word draws them.** A double border is
  three times its `w:sz`, each line and the gap between them as wide, in a
  table, a cell, a table style or a paragraph; a 0.5pt double drew as a
  single hairline. `outset` and `inset` draw one line of the stated
  width, not a double three times as wide. `dotDash` and `dotDotDash`
  draw dashed; they drew solid.

- **A Word table broken over pages is edged as Word edges it.**
  - Each page's part is edged as a table of its own. The last row, or
    piece of one, on a page closes it with the bottom its cells state,
    else the table's bottom; the piece that opens the next page draws the
    top its cells state, else the table's top; never the inside border.
    A row broken inside itself was left open on both sides. The closing
    line has room of its own, and a row with no room left for it goes
    over.
  - A row carried onto a new page draws only the top it states. The row
    above's bottom was drawn a second time. Under a repeated header row
    the edge is the heavier of the header's bottom and the row's top.
  - At a page's top and foot the verticals stop as at the table's edges.
  - In mode 15 a row that the page breaks keeps widow control in its
    cells: no paragraph is left one line on either side, and a cell with
    none of its lines on the page takes the row over. Mode 14 and earlier
    break it line by line, as before.
  - A table that a column break carries into the next column of a section
    is set at that column's left. It was drawn over the first column.

- **A right-aligned or centred line in a table cell stands between its
  paragraph's indents**, as in the body. It took its room from the cell's
  whole width and was set from the left indent, so a right-aligned line ran
  past the cell's margin, over its rule or off the page, by both indents.
  In every profile; a spreadsheet cell's indent is kept the same way.

- **The cell margins of a table that names no style.** Such a table now
  falls under the document's default table style (`w:default="1"`), as in
  Word. With no default table style at all, as in a package with no styles
  part, Word sets the text 10 twips from the rule rather than Normal
  Table's 108, and the table keeps its indent in a document of Word 2010
  and earlier.

- **A table's borders keep clear of its text in Word 2013 and later.** In a
  document of compatibility mode 15, a left-aligned table stands with the
  outer edge of its first cell's left border at its indent, half that
  border right of where it stood, every vertical edge moving with it. A
  cell's text stands its margin in from the middle of each border, or half
  the border where that is more: a 3pt rule no longer runs over the text
  of a cell with a smaller margin. Below mode 15 nothing changes.

- **Text frames are set as Word sets them** (`w:framePr`).
  - Text runs on both sides of a frame, `w:hSpace` off each side and
    `w:vSpace` above and below it. A side is filled only where it is wider
    than a quarter inch.
  - A ruled frame's top and bottom rules lie inside its box and take the
    corners; each side is ruled on its own, at its own width, colour and
    pattern. The text keeps clear of the rules, and an automatic box grows
    by them. The frame was one rectangle in the top rule's style, its text
    at the box's top.
  - A frame anchored to the text stands where the flow has reached, the
    lines around it within its room, and goes on to the next page with the
    text after it rather than cross the foot.
  - A frame paints its first paragraph's shading once, as its box.

- **A paragraph's borders and shading as Word draws them.**
  - The rules of `w:pBdr` stand outside the text with their space, the
    side rules 1.5pt out; the text and the next paragraph keep clear of
    them, and the shading reaches them. Paragraphs with the same rules and
    indents make one box, parted by a `w:between` rule. A box broken over
    a page has its top rule on the first and its bottom rule on the last.
  - The same box is made in headers, footers, notes, table cells and text
    boxes, where the rules took no room and the band was drawn round the
    text alone. A cell cuts the box at its sides.
  - Shading is painted 1.5pt past the indents on each side, line by line,
    the spacing before and after left bare; in a cell, up to the cell's
    edges; on every page and column the paragraph reaches. A hanging first
    line is inside the band.
  - A paragraph that states a shading that paints nothing takes away its
    style's.
  - A triple border and the nine thin-and-thick patterns are drawn line by
    line, as Word draws them: each pattern's lines and gaps at their own
    widths, the thin line outside or inside as the pattern names it, the
    rings meeting at the corners, the text clear of the whole depth. They
    were drawn as one rule, so a header's or footer's rule from a template
    lost its thin line beside its thick one. A double's lines meet at the
    corners as rings too.
  - `w:shadow` is drawn: a solid line in the rule's colour, as deep as the
    rule, right of the box and under it, from the inner edge of the top or
    left rule to past the far corner. The box keeps that depth again above
    a shadowed top rule and below a shadowed bottom one, and joined
    paragraphs share one shadow. It was not read.

- **Text in a Word text box stands half its outline in from the box**, as
  Word measures insets from the outline's inner edge, and a shaded
  paragraph's band stops there. In an ellipse or a rounded rectangle that
  does not grow to its text, the text stands in the shape's text rectangle,
  not its bounding box.

- **Lines break where Word breaks them.**
  - After a typed hyphen: a line may break after `-`, U+2010, an en dash or
    an em dash, before anything but another hyphen or dash. U+2011 never
    breaks. Only a word too wide for any line broke there, so an address
    such as `e-mail@example.test` went down whole.
  - A word, or a run of pieces glued together, that no line can hold (a
    tab and a row of underscores, a word across two runs, a word and its
    note marks) goes to a line of its own and fills it, cut between its
    characters; a note mark is never cut. Its first piece ran past the
    margin by the width of what it was glued to, and pieces were cut to
    the widest line rather than the narrowest.
  - Under `layoutProfile: 'word'`, a word wider than its line is cut after
    as many characters as fit, one at the least, as Word cuts it. The
    default profile keeps its six-character floor.
  - Under `layoutProfile: 'word'`, a justified line of a mode 15 document
    keeps one more word where squeezing its spaces, by up to a quarter of
    their width, makes it fit, and only as far as Word keeps it. A `.doc`
    and a mode 14 document squeeze nothing, as in Word.

- **Tabs are measured while a line is chosen.** A tab's width was settled
  only after the line was broken, so a line with wide tabs in its middle
  ran out of its column.
  - A line counts each tab as it is built and breaks before a tab, never
    after one. A tab whose stop the line cannot reach goes down to the
    next line with what follows it.
  - In a right-to-left paragraph the tabs and the first-line indent count
    from the right. A tab there is a tab: a box was drawn in its place. A
    justified line left unstretched starts on the right, and a line that
    holds a tab keeps room for the space it breaks at.
  - A paragraph's tab stops join those its style and list level give it,
    and `w:val="clear"` takes an inherited one away. The style's stops were
    replaced whole and the level's never arrived.
  - A `num` tab stop stops the text as a left one does. It was dropped.
  - A tab's leader is counted as its face draws it, at the face's and the
    run's scale and with the run's letter spacing.

- **A picture wider than its column keeps its size**, as Word and
  LibreOffice set it, its right side running into the margin. It was
  shrunk to the column, height and all. A picture no line can hold gets a
  line of its own; the lines before it were run together into one.

- **A picture alone in its paragraph keeps the paragraph's page break and
  keep with next.** Such a picture, or shape, opens the next page where its
  paragraph says so, and goes there with its caption where the paragraph
  keeps with the next. It stood under whatever came before it.

- **A section takes each header and footer it does not name from the one
  before, type by type.** A section naming only its default header lost the
  first-page header and footer it inherits. The `.docx` writer names a band
  two sections share on the first only, as Word writes it.

- **A balanced section takes the least height that holds it**, the columns
  filled in turn, as Word balances them. The odd line went to the last
  column, and a paragraph widow control keeps whole was pushed whole into
  the next.

- **A Word document's lines stand as tall as Word stands them.** These
  follow Word's line model, which Ream uses for a Word document in the
  default profile and under `layoutProfile: 'word'`.
  - Each face Word has stands at its own line, and each of its bold and
    italic cuts at that cut's own. A stand-in's line stood for most faces,
    and every cut at its regular's.
  - An East Asian face stands its line at 1.3 times its ascent and descent,
    the gap left out, split half above and half below: MS Gothic and MS
    Mincho 1.297 em, Meiryo 1.95, Yu Gothic 1.444. The face that draws the
    text decides: Han in a face without it stands on MS Mincho's line,
    Hangul on Malgun Gothic's, whatever face Ream draws it in. At 11pt, a
    line of Han in MS Gothic stood 1.67pt too tall and one in Meiryo 5.5pt
    too short.
  - A line of exact height stands its baseline four fifths of the way
    down, whatever the faces on it. It hung from the bottom by the faces'
    descent, so text in exact lines stood low.
  - A superscript or subscript is drawn at its face's own size and offset,
    in whole half points (7pt for an 11pt Arial, Calibri, Cambria or
    Times New Roman run), held inside its line. A line of them alone stands
    its run's own line.
  - A blank other than Word's own spaces (the space, the en, em and
    four-per-em spaces, the ideographic space) stands on the line at its
    own size, in the face Word draws it in: a 72pt no-break space lifts a
    line of 12pt text.
  - Under `layoutProfile: 'word'`, a character read out of a symbol face
    stands on that face's line whichever face draws it, and MT Extra and
    Marlett stand on the lines Word sets them at.
  - Under `layoutProfile: 'word'`, the script of a face Word has without
    Latin letters (Al Bayan, Geeza Pro, Arial Hebrew and the rest), and
    the Latin characters it keeps, stand on the line Word sets that face
    at, whichever face draws them. Arabic in Al Bayan stood on Noto Sans
    Arabic's line, 76pt apart at 36pt where Word sets 54pt.
  - Under `layoutProfile: 'word'` too, a right-to-left line keeps the face
    Word draws each of its characters in, as a left-to-right line does, so
    its Arabic or Hebrew, a Latin
    letter lent to Cambria, an emoji arrow or a symbol stands on its own
    face's line.

- **A theme font is the face its document's languages pick.** Every Office
  theme leaves its complex-script and East Asian fonts empty and names a
  face per script instead, which was not read, so Arabic, Hebrew and East
  Asian text fell to the run's ASCII face. The face is now picked by the
  document's `w:themeFontLang`, as Word picks it, not by the run's
  language. A slot pointed at a theme font the languages leave empty states
  it unnamed, so a lower layer's font no longer shows through, and a theme
  pointer beats a literal font in the same element. A theme token written
  as a font name (`+mn-cs`, as LibreOffice saves it) is a font Word lacks,
  not a pointer. In every profile.

- **Each script goes to the font slot Word sets it in.** A run that is not
  right-to-left sets its Hebrew, Arabic, Syriac and Thaana in its ASCII
  font, and Thai and the scripts of India in its high-ANSI font, as Word
  does; Ream used its complex-script font. A run marked `w:rtl` or `w:cs`
  sets everything there. `w:cs` is now read, from a `.doc` too, and
  written. A list marker sets its Hebrew, Arabic, Indic and Thai letters
  in its complex-script font, as Word does. In every profile.

- **East Asian faces as Word sets them.**
  - An East Asian face's Latin letters are drawn in a stand-in of their
    kind: the Mincho, Myeongjo, Ming and Song faces in Tinos, where they
    came out sans, and the half-width faces (MS Mincho, MS Gothic, SimSun,
    SimHei, BatangChe, GulimChe and the rest) in Cousine squeezed to half
    an em.
  - Where no layer names a run's East Asian font, its Han, Kana and Hangul
    go where Word's Latin face sends them: Batang and MS Mincho after a
    roman face, Malgun Gothic and MS Gothic after a sans one, Malgun
    Gothic and MS Mincho after a monospaced one. A named face without
    Hangul sends it where Word's own list says, and AppleGothic draws its
    own. Their lines follow; they all stood on Noto's.
  - Under `layoutProfile: 'word'`, Hangul is as wide as in the face Word
    draws it in (an em in Malgun Gothic, where Noto Sans KR has 0.92), the
    blanks of the Japanese faces are as wide as Word sets them, and what
    the code page of MS Gothic, MS Mincho, SimSun, NSimSun, SimHei,
    BatangChe or GulimChe writes in two bytes is an em wide (α → “ ①).
  - Under `layoutProfile: 'word'`, `w:hint="eastAsia"` sets the characters
    Western and East Asian text share (¡ ° × α Ж – “ → ①, the private use
    area) in the run's East Asian face, or in MS Mincho where that slot
    names a Latin face. The hint is now read and written back.

- **Word's own bold.** Word makes the bold of a face it has no bold cut of
  itself, each glyph a fiftieth of the face's em wider, the spaces left as
  they are. Under `layoutProfile: 'word'` such a run (MS PGothic, Gulim, MS
  Gothic, Century, KaiTi, AppleMyungjo, Arial Unicode MS, Impact and
  others) is now set so, where the stand-in's own bold was drawn. The Han
  and Kana Word draws in MS Mincho and the Hangul in Batang are widened
  too. The widened glyphs come from the face's own embedded program: plain
  and bold share one subset, whose widths agree with the program, as PDF/A
  asks.

- **Faces set as wide as they are.** No open face matches some faces Word
  draws, and their stand-ins ran short or long of Word's lines. Each is
  now scaled to the face's own widths, cut by cut: Lucida Sans Unicode,
  Lucida Sans and Lucida Grande (Arimo, about a tenth wider), Lucida
  Console and Lucida Sans Typewriter, Consolas (Cousine, narrowed to its
  cell), AppleMyungjo (Tinos, about a sixth wider), AppleGothic and STSong.
  Under `layoutProfile: 'word'` the blanks of Courier New and Consolas are
  as wide as Word sets them too.

- **Text in a symbol font reads as the pictures its font draws.**
  - Wingdings, Wingdings 2 and 3 and Webdings each have a table of their
    224 bytes, the characters Unicode encodes for their pictures. They were
    read through 19 bytes shared with Monotype Sorts, most coming out as a
    Latin letter, a box or the wrong shape. Monotype Sorts and Zapf
    Dingbats are read through the whole Dingbats table. A `w:sym` reads
    through the same tables, and so does a `.doc`'s symbol.
  - A symbol font's own code (U+F020 to U+F0FF) is its glyph in every
    profile: Symbol's U+F0A7 is ♣. Under `layoutProfile: 'word'` all of
    its text reads as Word reads it: Symbol's `a` is α, and any other
    character a Windows code page holds is the glyph at its byte there. A
    `w:sym` of Symbol outside its bytes is read the same way.
  - A `w:sym` in a symbol face is set in that face, on its line, in every
    profile; it was set in the run's own faces.
  - Under `layoutProfile: 'word'`, a symbol font Word lacks draws in the
    symbol font its alternative name gives. With none, the characters a
    Windows code page holds are boxes as wide as Word's, kept in the text
    layer and reported as undrawn, while other characters and list markers
    are drawn.

- **A missing glyph is blank, as in Word's PDF.** Where a symbol face has
  no glyph (Symbol's empty bytes such as `€` or `–`, a byte Wingdings 2 or
  3 lacks, a `w:sym` a picture face cannot draw), and where a text face
  meets a symbol font's code (a pasted U+F0B7), Word draws the face's
  missing glyph, blank. Ream drew a visible box, or the character in
  another face. A symbol face's missing glyph is now blank in every
  profile, and under `layoutProfile: 'word'` all of them are, at Word's
  widths (Symbol 0.6 em, the picture faces half an em, Arial 0.75 em). A
  U+FFFD is the face's own glyph where it has one, else, under the Word
  profile, its missing glyph; typed in Symbol it is the brace piece at byte
  FD. The text layer reads each missing glyph as U+FFFD, as Word's does.

- **Arrows as Word draws them.** The arrows a face lacks (↚ ↦ ⇒ ⇄ and 87
  more of the block) were boxes in Arial, Calibri or Times New Roman; they
  are drawn in Noto Sans Math (see Added), as are ↯ and the white arrows
  ⇫ to ⇰. Under `layoutProfile: 'word'` the emoji arrows (↔ ↕ ↖ ↗ ↘ ↙ ↩ ↪)
  go to Apple Color Emoji by the stretch they stand in, where the face
  lacks one of them or the character after them, an em wide and on that
  face's line. A face that draws them itself (Menlo, MS Gothic, Arial
  Unicode MS) sets them at its own width, on its own line.

- **Line numbers.** Each number's digits are embedded in every face the
  body draws, so a line set in another face than the document's default no
  longer loses its number. Under `layoutProfile: 'word'` the numbers are
  set in Word's Line Number style over Normal and the document defaults,
  not in the face and size of the line they number.

- **A document written as `.docx` keeps what Word needs.** The writer
  dropped:
  - an anchored drawing's place: it went into an empty paragraph of its
    own, one more line in Word. It is now written into the paragraph it is
    anchored in;
  - a paragraph's mark formatting (a picture's paragraph too), `w:hideMark`,
    and a run's East Asian font and language;
  - a cell's vertical alignment, text direction and `auto` or `nil` width;
  - automatic spacing before and after, written as a stated 14pt, which
    moved every page down;
  - capitals and small capitals;
  - a text frame: a framed page number fell back into the flow;
  - the notes' separators and the settings that name them, the notes'
    numerals and custom marks;
  - Word's Normal Table as the default table style: without it, Word set a
    table's text against its rule;
  - list overrides and legal numbering, and a list in a table, a header or
    a note.

  A double border's width is no longer tripled at each round trip, and the
  dash-dot patterns are written by Word's names. A size a Word document
  states nowhere stays unstated, where the package's defaults stated 11pt,
  so it reads back as Word's 10pt under `layoutProfile: 'word'`.

- **Icons and masks in metafiles.** A lone monochrome mask (`SRCAND`) was
  dropped, and an icon's second pass (`SRCINVERT`) skipped. Both are drawn
  now, as Windows draws them, so the OLE icons of `.docx` and `.pptx` files
  and a pivot chart's field buttons appear. A WMF bitmap copy reads its rows
  from the top: an icon stood in a black square.

- **A `.ppt` shape is drawn as its type.** The reader knew a dozen shape
  types and drew every other one as a rectangle, and took a right arrow for
  a line. Every type now maps to its preset (arrows, braces, connectors,
  moons, cans, callouts), turned and mirrored as the shape says. A
  trapezoid stands on its short side, and a shaded fill is turned with its
  shape.

- **A zero-width joiner or a direction mark draws nothing.** Arimo and Noto
  Sans Arabic carry visible glyphs for ZWNJ, LRM and RLM, and Ream drew
  them: a stroke in every Persian word and before a Hebrew list number. The
  glyph is now embedded without an outline; the text keeps the character.

- **A PDF whose forms share their resources no longer hangs.** A form with
  no resources of its own draws with its parent's, which list every form
  again, and the reader walked a page's fonts once for every chain of its
  forms: 13 700 times for seven forms, so that some files held the parse
  for hours. Each resource dictionary is now walked once.

- **A glyph named `diamond` or `heart` is the black suit** (U+2666, U+2665),
  as the Adobe Glyph List names it. Symbol's ♦ and ♥ in a PDF with no
  `/ToUnicode` read back hollow.

- **`createConverter().convert(…, { to: 'svg' })` lays out with the
  caller's options.** A caller's `layoutProfile`, hyphenation or any other
  layout option never reached the layout, and the layout's losses were not
  reported. It now lays the document out as `Ream.convert` does.

### Internals

- A PDF's embedded font program is inflated once, not once per walk and per
  run: a LibreOffice PDF of 1.3 MB parses in 1.4 s instead of 5 s.
- The `supply-fonts` skill now says what the Word profile sets text in: the
  default font and size, Word's substitutes, symbol fonts, East Asian faces,
  Word's own bold, arrows and mathematics. Each change has its review
  recorded.
- The `.doc` and `.ppt` readers share one table of shape types and one
  reader of shape properties and shading.
- The README and the scope guide list what a `.doc` now yields: footnotes
  and endnotes, merged cells, floating pictures, autoshapes and text
  boxes, text colour, and Word 6.0/95 files.
- The byte gate's hash for a table in a package with no styles part
  changes: its cells now stand 10 twips in, as Word sets them.
- `.doc` files Word saved from our probes, with made-up content, join the
  tests, and new tests hold rules Ream already followed: a paragraph mark
  does not raise a line that holds text, the step between lines of two
  faces, and a Word 97 file's justified lines.
- The model gains, among others, `RunProperties.complexScript`, `raisePt`,
  `fontHint` and `fontSizeDefault`, `Run.customMark`,
  `FrameProperties.dropCap` and `lines`, `ParagraphProperties.tabsCleared`,
  the notes' numerals and `footnoteColumns` on `SectionProperties`, and
  `FlowDoc.fontTable` and the notes' separators. `NumberingFormat` names
  every format Word prints.

## 1.37.1

A patch with nothing new in the library: it moves Ream's XML parser to its
current release.

### Internals

- **fast-xml-parser 5.12.1** (from 5.12.0). The release only makes the parser
  faster: it skips a quoted attribute value in one step, which reads long
  attributes such as a vector path several times faster, and brings
  fast-xml-builder 1.3.2 with it. Every XML part of the corpus, 43 984 of them
  in 2 247 documents, parses the same under both versions with the options
  Ream parses with (with and without `preserveOrder` and `removeNSPrefix`),
  and about 3% faster.

## 1.37.0

A release about the agents that write code with Ream and the fonts it sets
text in. The package now carries Agent Skills: short, versioned instructions
that Claude Code, Cursor, Copilot, Codex and other coding agents load to use
it correctly. A `fontProviders` chain now chooses a face for each family the
document names and for each writing system its text holds, so the fonts
installed on the user's machine are used at last.

### Added

- **Agent Skills in the package** (`skills/`), versioned with it through
  [TanStack Intent](https://github.com/TanStack/intent). There are four:
  - `convert-documents`: parse once and convert to any target, which targets
    need fonts, files in the browser and in Node.js, passwords, the loss
    report and strict mode, a PDF read back.
  - `supply-fonts`: PDF and SVG without network, the CDN substitutes from a
    mirror of your own, your own typefaces, the fonts installed on the
    machine, and what boxes in place of letters mean.
  - `documents-to-markdown`: any document as Markdown for a language model
    or a search index.
  - `pdf-compliance`: PDF/A, PDF/UA, signing, encryption, bookmarks, metadata
    and renderer parity, with the combinations that throw and the one that
    is ignored without a word.

  In a project that uses `reamkit`, `npm install -D @tanstack/intent` and
  `npx intent install` let an agent find them; the README has the details.
  Every recipe in them runs in the test suite.

- **The fonts installed on the machine.** In a Chromium page,
  `fontProviders: [localFontProvider(), remoteFontProvider()]` sets each
  family in the font of that name when the machine has it, through the Local
  Font Access API, and in its open substitute when it does not. A font whose
  licence forbids embedding is never used. Each family drawn in a local or a
  remote face is reported as a `substituted` loss on `fonts.substitution`.

- **`FontRequest.script`.** A chain is now also asked for the face of each
  writing system the document holds that the Latin substitutes cannot draw:
  Japanese, Korean, Chinese, Arabic, Hebrew, Thai, the scripts of India and
  the geometric symbols. `remoteFontProvider` answers with the Noto face the
  automatic path fetches. The `ScriptKey` type is exported from the package
  root.

### Changed

- **A `fontProviders` chain is asked per family.** It was asked once, with no
  family, for the four faces of the whole document. Now it is asked for the
  default faces, then for each family the document names and does not embed,
  then for the face Caladea borrows its Cyrillic and Greek from, then for
  each writing system. The first provider that answers a request wins it.
  - A remote-only chain now produces the same bytes as the automatic path: a
    Times document comes out in Tinos and a Calibri one in Carlito, where
    both used to come out in Arimo, without the Noto faces their Japanese or
    Arabic text needed.
  - `callerFontProvider` answers every request, so no provider after it is
    asked. Put it last: `[localFontProvider(), callerFontProvider(fonts)]`. A
    chain of the caller's bytes alone produces the same bytes as `fonts`.
  - A chain that answers no default faces, such as `[localFontProvider()]`
    alone, keeps the families it found and fetches the rest as the automatic
    path does.
  - A provider of your own is now asked with a `family` or a `script`; one
    that answers every request shadows the providers after it, as
    `callerFontProvider` does.

  `Ream.convert` and `createConverter().convert` both work this way, and
  give the same bytes for the same chain. Without `fontProviders` nothing
  changes.

### Fixed

- **`localFontProvider` never answered.** The chain asked it for no family,
  and it answers only for a family it finds installed, so the chain the
  README showed never used a font from the machine. It does now (see above).

- **A face drawn by name gets a bold and an italic.** A family installed in
  its regular face alone drew its bold runs regular, and so did a document
  that embeds only a font's regular face. Such a face is now stroked bold or
  slanted, as a substitute without the variant already was.

- **The signature options as they are.** The README and the examples guide
  offered "optional PAdES and RFC 3161 timestamping", and the recipe listed
  `pades` and `timestampUrl`, which `SignatureOptions` has never had. Both now
  say what is written: a detached PKCS#7 signature (`adbe.pkcs7.detached`)
  over SHA-256, RSA or ECDSA through WebCrypto, in an invisible field, with
  the signing time the signer states, and list the real options.

### Internals

- `@tanstack/intent` is a dev dependency. The skills' planning records are in
  `skills/_artifacts`, and `tests/skills/skill-recipes.test.ts` runs every
  recipe they give, offline. A Check Skills workflow fails a pull request
  that changes a file a skill describes without a recorded review
  (`intent maintainer review`).
- `resolveFontsViaChain`, never exported from the package, is replaced by
  `resolveFacesViaChain` (`src/core/fonts/chain-faces.ts`).

## 1.36.1

A patch about Word documents, laid out where Word lays them out: tables
whose widths are written as percentages or disagree with their grid, a
header's picture placed against the page, a break at the end of a
paragraph, and tabs one after another. ben-vt reported all four (#143–#146).
Each rule was measured in Word for Mac on probe documents of our own, read
back through AppleScript and Word's own PDF.

### Fixed

- **A table width written as a percent string** (#145). `w:w="100%"` on a
  table's or a cell's width was read as no width at all, so a fixed table
  shrank to its grid and its text was squeezed into a strip. The docx
  package writes every percentage width this way up to 9.x. `w:w` is now
  read as Word reads it:
  - A percent sign makes it a percentage whatever `w:type` says (`dxa`,
    `auto` and `nil` too). The fraction of a percent is dropped: `"33.6%"`
    is 33%.
  - A unit makes it absolute whatever `w:type` says: `"2in"` under `pct` is
    144pt.
  - A table's indent (`w:tblInd`) is taken only from an absolute measure.
  - A cell margin given as a percentage, `auto` or `nil` is zero on the
    table's default (`w:tblCellMar`) and is ignored on a cell's own
    (`w:tcMar`).

  Table styles read their indent and margins the same way.

- **Percentages in drawings and charts written with their sign**, such as
  `lumMod val="75%"`, `gs pos="35%"`, `srcRect l="25%"`,
  `normAutofit fontScale="62.5%"`, `c:gapWidth val="150%"` and `c:overlap`.
  This also covers line spacing, bullet size, picture transparency, custom
  dashes, and a 3-D chart's depth and gap. Strict OOXML writes all of them
  this way, and they were dropped, so strict documents lost their colour
  tints and shades: chart gridlines came out black and SmartArt arrows dark.

- **A table's columns are laid out from its cells, not from a stale grid.**
  A table's `w:tblGrid` is only the grid Word last laid it out at. The docx
  package writes 100 twips for every column, with the real widths in the
  cells, and such tables came out as thin slivers, or at their raw widths
  with the rest of the line empty. They are now laid out as Word lays them
  out:
  - A fixed table takes its cells' widths and stretches them to its own
    width: 1in beside 3in in a full-width table is 25% and 75%.
  - An autofit table fits its cells' widths and its text, and is never
    wider than the line. A word too long for its column widens it.
  - A percentage is a share of the table's width.
  - No cell is narrower than its margins, so cells with no width or a zero
    width no longer draw on top of each other.

- **A percentage table in an older document reaches past the margin.** In a
  document laid out as Word 2010 and earlier lay it out (compatibility mode
  14, or none stated), a 100% table spans the text column plus its outer
  cell margins. Ream already set it out on the left by its first cell's
  margin; it now reaches past the right margin by its last cell's, as in
  Word. An autofit table stops at the same line.

- **A table's own cell margins beat its table style's.** A table with a
  style (Table Grid, say) and its own `w:tblCellMar` was drawn with the
  style's inset: a left margin of 0.5in came out as 0.075in. Cell margins
  are now ranked as Word ranks them, side by side:
  1. a cell's own `w:tcMar`;
  2. the `w:tcMar` a table style gives its regions, then its whole table;
  3. the table's own `w:tblCellMar`;
  4. the style's `w:tblCellMar`, for its regions and then its whole table,
     through `basedOn`;
  5. Word's built-in Normal Table: 0.075in left and right.

  A table style's `w:tcMar` is now read. A first- or last-column region's
  margins reach the whole row, as in Word, while its shading stays in its
  own cells. In HTML a cell that states only its left margin keeps the
  table's right one.

- **A table style that states no band size bands nothing.** Without
  `w:tblStyleRowBandSize` or `w:tblStyleColBandSize`, the band regions of a
  style were applied as if the size were 1. Word applies none of them, nor
  with a size of 0; a size stated up the `basedOn` chain counts.

- **A header's or footer's drawing is placed against what its anchor
  names** (#143). An anchored picture, shape or floating table in a header
  or footer was aligned against the text area whatever it asked for. A
  first-page picture as wide as the page, aligned right against the page,
  left a white strip as wide as the margin down the sheet. Headers,
  footers, the body, table cells and turned sections now share Word's one
  placement rule:
  - Every `relativeFrom` and every alignment is honoured: page, margin,
    column, character, the margin bands, and the inside and outside
    margins.
  - `inside` and `outside` follow the sheet's own count of odd and even
    pages, with mirrored margins or without.
  - A `margin`-relative drawing on a page whose footer is taller than its
    margin is placed against the text area that page has.
  - An alignment against the anchoring paragraph is ignored, as in Word.

- **A frame that names no vertical anchor hangs off the margin.** A
  `w:framePr` without `w:vAnchor` was placed against its own paragraph and
  could stay in the flow. Word measures it from the margin, and Ream now
  does too.

- **A break at the end of a paragraph leaves a line** (#144). After a
  `w:br` at the very end of a paragraph, the paragraph mark stands on a
  line of its own, in the mark's size and the paragraph's line spacing. A
  heading ending in a tab and a break is two lines tall, as in Word, and
  the text after it no longer rides a line too high. This holds in table
  cells, headers and text boxes too.
  - A line a break leaves empty stands as tall as that break's own font.
    It was always 14.4pt.
  - `w:cr` breaks the line like `w:br`. It was dropped, and the words on
    either side ran together.
  - A column break at the end of a paragraph sends the mark, and what
    follows, to the next column. It was ignored.
  - A continuous section that holds a column break is no longer balanced,
    as Word fills it column after column.

- **Tabs one after another go on from stop to stop** (#146). A right,
  centre or decimal tab with nothing before the next tab gave its stop to
  that next tab. A footer's page number after two tabs was centred on the
  centre stop instead of ending at the right one. Such a tab now takes the
  pen to its stop, and the next tab goes on to the stop after it. The
  spaces at the end of a right or centre segment hang past the stop, as in
  Word.

## 1.36.0

A release about the bookmarks panel. A PDF Ream writes now opens with an
outline: a Word document's headings, a workbook's sheets, a deck's slides,
or a source PDF's own bookmarks. The text a PDF's links, notes and bookmarks
carry now reaches the reader as written, in any script. With it come Excel's
number formats laid out as Excel lays them out, and Word's tables painted and
carried across pages as Word does it. There are also fixes contributed by
HongyiHank (@HongyiHank): a slide's letter spacing (#129), and the root cause
behind #131.

Each rule was measured on probe documents of our own: in Word, Excel and
PowerPoint for Mac, in LibreOffice, and in the PDF readers of macOS and MuPDF.

### Added

- **A PDF has a document outline** (#138). The bookmarks panel (ISO 32000-1
  §12.3.3) lists what the document is made of. Each entry jumps to the top of
  its first line and keeps the reader's zoom. The entries are:
  - **A Word document's headings**, `.docx` and `.doc`, at every outline level
    from 1 to 9. A built-in Heading style is known by Word's name for it,
    whatever id the document gives it, and it keeps its level, as in Word. A
    paragraph's own `w:outlineLvl` gives the other levels. Entries nest as
    LibreOffice nests them, all open. Headings in table cells count. Headings
    in headers, footers, text boxes and notes don't, nor do empty headings,
    Title or Subtitle.
  - **A workbook's sheets**: one entry per printed sheet, named after the
    sheet, at its first page.
  - **A deck's slides**: one entry per slide, the words of its title, else
    "Slide N".
  - **A source PDF's own bookmarks**, read and written again with their
    titles, nesting and open or closed state. A bookmark that opens a web
    address keeps its place and its address.

  Titles are PDF text strings, so Kazakh, Chinese, Arabic or Hebrew read in
  the panel as written. A list number stays in the title; a soft hyphen is
  dropped. The outline is on by default:

  - `outline: false` writes none.
  - `outline: { maxLevel: 3 }` keeps levels 1–3.
  - `outline: { openPanel: true }` asks the reader to open the panel with the
    document. Without it, the reader decides.

  `PdfOutlineOptions` is exported from the package root.

- **A tagged PDF's bookmark points at its heading.** In tagged output
  (`tagged`, PDF/UA, PDF/A level a), every entry a heading opens names that
  heading's structure element (`/SE`). Assistive technology can go from the
  bookmark to the heading itself, not only to a place on the page. Sheets,
  slides and a source PDF's bookmarks have no element of their own and name
  none.

### Fixed

- **A link's, a note's and a signature's text reads as written.** These
  strings were written as UTF-8 bytes inside a PDF literal string, which a
  reader decodes as PDFDocEncoding:
  - a link's description;
  - a sticky note's text and author;
  - the signer's name, reason, location and contact.

  macOS Preview showed "Қазақ тілі 中文" as mojibake. They are now PDF text
  strings. ASCII text is written byte for byte as before.

- **A link to a non-ASCII address opens that address.** `/URI` must be 7-bit
  ASCII (§12.6.4.7), and a non-ASCII href went out as raw UTF-8. Preview
  followed "/wiki/Қазақ_тілі" to a wrong page and dropped a link to
  "пример.рф" altogether. The path, query and fragment are now percent-encoded
  UTF-8 and the host is its IDNA name: the URI a browser follows from the same
  href. HTML and DOCX keep the address as written.

- **A right-to-left link keeps its word order.** A link's description was
  gathered in the order its line is drawn, so on an Arabic or Hebrew line its
  words came out backwards. Two links on one line were also listed, and
  visited by Tab, in reverse. Both now follow the order the text was written.

- **PDF → PDF keeps a bookmark that opens a web address.** Such a bookmark
  (§12.6.4.7) used to turn into a jump to the next bookmark's page, or vanish
  when it came after the last of them. `freeculture.pdf` lost 4 of its 58. It
  now keeps its place, its level and its children:
  - A relative address resolves against the document's `/URI /Base`.
  - A non-ASCII address goes out as ASCII, like a link's.
  - An address outside the link allowlist (http, https, mailto) keeps the
    bookmark, which then does nothing.

- **Excel's number formats lay out as Excel lays them out** (#132). This was
  measured on 365 cells of our own probe workbooks, each read back as Excel
  for Mac displays it:
  - **A minus sign leads the whole cell.** `$#,##0` showed -5 as `$-5`; it now
    shows `-$5`. A value that rounds to zero shows no sign.
  - **Text between digit placeholders stays in place.** `000-00-0000` and
    `(###) ###-####` give `123-45-6789` and `(555) 123-4567`.
  - **The decimal point is always written.** `#.##` shows 1 as `1.`.
  - **A fill fills its cell.** `"$"* #,##0` puts `$` against the left edge and
    the number against the right, in PDF, SVG and HTML.
  - **Blanks keep their width.** `?` leaves a digit's room and `_)` a
    parenthesis's, so decimal points and fractions line up down a column.
  - **A value no section admits fills the cell with `#`.** So does text too
    wide beside a fill, as in Excel.
  - **A section for negatives only writes no minus sign.**
  - **A text cell shows its format's text section.** `"["@"]"` brackets it,
    `_(@_)` pads it, and `;;;` hides it.
  - **Smaller fixes in the same grammar:**
    - a quoted `%`;
    - scaling commas;
    - `?` in fractions;
    - `00/00`;
    - scientific mantissas;
    - `General` with text around it;
    - brackets inside quotes.

- **A table's own borders override its style one side at a time** (#135). A
  table that turned off its frame and verticals over Table Grid also lost the
  style's rules between its rows. Word and LibreOffice draw those rules, and
  now so does Ream.

- **A table in a text box keeps its shading and its rules** (#136). They were
  painted with the page's own tables, before every shape, so the box's fill
  covered them. The same held for a shaded paragraph in a text box.
  - A shaded paragraph in a table cell is shaded; it was not drawn at all.
  - Shading patterns such as `pct25` are blended over the fill. `nil` paints
    nothing.
  - A run shaded white is painted white.
  - In HTML, paragraph shading, run shading and highlights are drawn.
  - DOCX → DOCX writes a highlight back as a highlight.

- **Automatic text colour turns white over a dark background** (#137), as in
  Word. The background is the first of these that is set:
  1. the run's shading;
  2. the paragraph's shading;
  3. the cell's shading;
  4. the text box's fill.

  The switch is at Rec. 601 luma below 59.77 of 255, measured in Word. A
  highlight doesn't count.

- **A table row of fixed height keeps it on the next page** (#139). The first
  row of every continued page came out as tall as its text alone: 15 pt for a
  34 pt row. As in Word:
  - **Exact rows.** An exact row is never broken across pages. One taller
    than a page gets a page of its own.
  - **At-least rows.** An "at least" row breaks only where the room left
    holds its minimum, and the part carried over keeps that minimum.
  - **Rows with no height rule.** A row broken across pages starts its
    carried-over part at the top of the new page.
  - **Borders.** A row's border takes room on top of its height rule.

- **A Chinese or Japanese paragraph no longer starts with a one-character
  line** (#131). HongyiHank reported this with the root cause. A paragraph
  where every possible line breaking holds a line with nothing to stretch was
  laid out from its end, leaving the remainder on the first line
  (`这` / `是一个非常长的中…`). Such paragraphs are runs of CJK text, or a long
  word alone in a narrow cell. They now break first-fit, as PowerPoint and
  Word set them. This reaches PPTX, DOCX and XLSX alike.

- **Chinese and Japanese in one document each get their own face.** A run's
  ideographs are drawn in the face of the run's language: Noto Sans SC for
  `zh`, JP for `ja`, KR for `ko`. One kana anywhere used to send every
  ideograph to Noto Sans JP, which lacks simplified forms such as 这 and 们.
  A deck with a Chinese slide drew it with blanks. The language is read from
  `w:lang`, from `a:rPr @lang`/`@altLang`, and from a spreadsheet font's
  `charset`.

- **A slide's letter spacing and unwrapped boxes** (#129, by HongyiHank). A
  run's `spc` tracking was never read, and a box marked `wrap="none"` wrapped
  anyway. Both now reach the page.

### Changed

- **A PDF with headings, sheets or slides carries an outline.** This is new
  output by default; `outline: false` writes the PDF without it, as before.

- **A heading in a table cell is a heading in a tagged PDF.** It is now its own
  H1–H6 element under the cell's TD or TH, and the cell's other paragraphs
  are a P each. Before, it was text inside the cell's single P. Cells without
  a heading are unchanged.

### Internals

- fast-xml-parser, Ream's XML parser, is at 5.12.0 (from 5.7.3), and the
  documentation site's Astro is at 7.4.12.
- The byte gate's workbook hashes change because a workbook's PDF now carries
  its sheets in the outline.
- The Han tests run on Noto Sans SC and JP cut down with hb-subset (OFL-1.1,
  see the fixtures' NOTICE.md).

## 1.35.1

A patch about lists and tabs, set where Word sets them. Every case was
measured on probe documents of our own in Word for Mac: where each paragraph
and each tab stands, read back through AppleScript.

### Fixed

- **A bullet in a symbol font is the character the font draws.** Word stores
  such a bullet in the font's own code — U+F02D is the minus sign of Symbol —
  and every private-use code used to print as "•", so a list Word marks with
  dashes came out dotted. The code is now read in the marker's own fonts, the
  paragraph mark's with the list level's on top: Symbol's dash prints as "−",
  its bullet as "•", Wingdings' square as "▪". Only a code no table knows
  still falls back to "•".

- **A list in a table cell sits together.** `w:contextualSpacing` — "don't add
  space between paragraphs of the same style" — was applied to the body alone,
  so a list set in a borderless table, a common way to lay out a form, stood
  each item apart from the next, and the text after it slid down the page.
  It now holds in table cells, headers, footers and footnotes too, as Word
  applies it: a paragraph that asks gives up its own space before and after
  next to a paragraph of the same style, and the paragraph beside it keeps
  its own.

- **The first line of a list item knows what its tab costs.** The tab after a
  list marker was measured only once the line was set, so the line breaker
  took the first line of every item to be some 30pt wider than it is: a
  justified bulleted item could run up to 21pt into the right margin, and the
  width of the marker itself decided where the line broke.

- **Tabs fall on the document's own grid.** `w:defaultTabStop` was not read,
  and every tab past a paragraph's own stops went to a 36pt grid. Word in a
  Russian locale writes 708 twips, 35.4pt, so each step of the grid put the
  text 0.6pt further right than Word does, and could move a line break. The
  interval is read from a `.docx`'s settings and a `.doc`'s document
  properties, and written back by the DOCX writer.

- **A tab in a `.doc` is a tab.** The `.doc` reader turned every tab into a
  space and read no tab stops, so a form's underlined blanks — runs of tabs out
  to a stop — came out as stubs. Tabs now reach the layout as tabs, set on each
  paragraph's own stops and its style's, with deletions, leaders, bar stops
  and list stops read as Word reads them.

- **Symbol's signs.** In the Symbol font 0xB4 is the times sign, 0xD7 the dot
  operator and 0x2D the minus sign; 0xD7 was read as the times sign and 0x2D
  not at all. This reaches the text of embedded metafiles, PowerPoint bullets
  and Word's `w:sym` characters.

## 1.35.0

A release about the letters Kazakh, Tatar, Bashkir, Chuvash, Uzbek,
Azerbaijani, Sakha, Altai and Khakas add to the Russian alphabet — ә ғ қ ң ө
ұ ү һ і, and җ ҙ ҡ ҫ ӑ ӗ ӳ ў ҳ ҹ ј ҝ ҕ ҥ ӧ ӱ ӌ with them — drawn and read back as
the letters they are.

Every case was measured on probe documents of our own in the six faces an
Office document most often names — Calibri, Cambria, Arial, Times New Roman,
Courier New and Aptos — in all four styles, against the PDFs Word, Excel and
PowerPoint for Mac export of the same documents and the `.doc`, `.xls` and
`.ppt` they save. Carlito, Arimo, Tinos and Cousine draw all 52 letters at
exactly the widths of the faces they stand in for; Cambria's substitute draws
none of them.

### Added

- **Cambria's Cyrillic and Greek are drawn in a roman.** Caladea, Cambria's
  substitute, is a Latin face with no Cyrillic and no Greek, and every Russian,
  Kazakh or Greek letter of a Cambria run was drawn in Arimo, a sans, in the
  middle of a roman line. They are now borrowed from Noto Serif, squeezed in
  each style to Cambria's own widths, and fetched only for a document whose
  text holds such a letter; the Latin stays in Caladea. Against Cambria 6.90
  the Cyrillic advances go from 9–11 % off on average, 67 % for one letter, to
  4–5 %, and the lines of the Cambria probe that break where Word's do not from
  27 to 7. The HTML writer's stack for Cambria names Noto Serif too.

- **A letter and a combining mark written apart are drawn as one letter.** A
  decomposed й, ӑ, ӗ, ӳ, ӧ, ӱ or ў is drawn as its composed letter, and a mark
  with no composed form — the stress on а́ — is set on its letter by the face's
  own anchors (GPOS `mark` and `mkmk`), as HarfBuzz sets it. Before, the mark
  stood beside its letter in every face. Calibri's stress mark is still drawn
  beside it: Carlito has no combining acute.

- **The Cyrillic of the Adobe Glyph List.** A PDF whose font names its codes
  instead of mapping them — TeX in T2A, an old Type 1 Cyrillic face — reads as
  text: the reader knows all 327 names the list gives the Cyrillic block
  (`afii10017`…, `schwacyrillic`, `kadescendercyrillic`, `obarredcyrillic`).
  Only `uni04D9` was read before.

### Fixed

- **ә and Ә read back as Cyrillic.** The substitutes for Arial, Times New
  Roman and Courier New draw the Latin and the Cyrillic schwa with one glyph,
  and /ToUnicode named it Latin: every "және" of a Kazakh document read back,
  copied and searched as "жəне". A glyph two letters share is now named after
  the letter the page drew.

- **And so does the Latin schwa a PDF from Office for Mac wrote for them.**
  Word, Excel and PowerPoint for Mac export a Kazakh ә as ə in those faces.
  The reader reads a schwa among Cyrillic letters as Cyrillic, across the runs
  such a PDF cuts a word into, and leaves a word of the Latin alphabet
  ("Azərbaycan") as it is.

- **A line no longer runs past the right margin.** A left-, centre- or
  right-aligned paragraph was broken as if its spaces could be squeezed, which
  only a justified line is drawn with: lines ran up to 13 pt into the margin,
  4 to 25 of them in each probe document, where Word's have none. Such a
  paragraph may now break a word earlier than before. The last line of a
  justified paragraph is pulled in where it was packed past the measure.

- **Horizontal scaling is drawn as it was measured,** to a tenth of a percent
  (`Tz`); it was rounded to a whole one.

### Internals

- The tests cut Caladea and Noto Serif down with hb-subset (OFL-1.1, see the
  fixtures' NOTICE.md). The byte gate's `text-basic.docx` changes: its first
  line reached 0.6 pt into the margin.

## 1.34.1

A patch with nothing new in the library: it is the first release npm
publishes with no token, and the project moves onto npm 12.

### Internals

- **Published through npm trusted publishing.** The Release workflow holds no
  npm token any more: npm trades the job's GitHub OIDC token for a short-lived
  credential bound to this repository and its `release.yml`, and attests the
  build's provenance as before. Granular tokens that bypass 2FA lose direct
  publishing around January 2027.

- **npm 12, and no install scripts.** npm 12 runs a dependency's install
  scripts only when the project allows them. None of ours needs its script —
  esbuild, unrs-resolver and fsevents find their prebuilt binaries without
  one — so all three are denied in `allowScripts`, for the library and for the
  documentation site, and CI installs npm 12 before every `npm ci`. Nothing
  changes for those who install reamkit: its runtime dependencies have no
  install scripts.

## 1.34.0

A release about the scripts of India, set as HarfBuzz sets them, and about
Word's binary `.doc`, set as Word sets it.

A document in Hindi came out as boxes, and nothing said so (#115). The fix
took a face for each script, an engine for the whole of OpenType Layout and a
shaper restated from HarfBuzz's, checked glyph by glyph against hb-shape. The
`.doc` work came from the same documents and others like them: their pages ran
together, their headings were plain, their fonts were nobody's. Every case was
measured in Word for Mac on probes of our own, by page counts and by where
each word stands.

### Added

- **The scripts of India are shaped.** Devanagari, Bengali, Gurmukhi,
  Gujarati, Odia, Tamil, Telugu, Kannada and Malayalam each fetch a Noto face,
  and a word in them is drawn as it is read, not as it is typed: the short i
  of हिन्दी before its ha, a conjunct for na, virama and da, a Ra that starts a
  syllable riding over it as a reph, a Tamil vowel sign drawn on both sides of
  its consonant. The shaper restates HarfBuzz's Indic shaper over a GSUB and
  GPOS engine of our own, and agrees with hb-shape 15 on every one of 5 530
  words of the Universal Declaration of Human Rights in eight of the languages,
  8 992 syllables and all but 3 of 44 646 random strings. A mark the face
  places by its anchors stands off the line, letter spacing goes after a
  cluster, and a line of these scripts is set in the run's complex-script font
  (`w:cs`, §17.3.2.26). Text in any other script is drawn byte for byte as
  before. Fixes #115.

- **And read back as written.** /ToUnicode names each glyph only shaping
  reaches by the letters it was made from, and each word is bracketed with
  /ActualText (§14.9.4), so pdftotext reads हिन्दी and not िहन्दी. veraPDF
  passes Hindi as PDF/A-1a, 2a, 2u and PDF/UA-1. MuPDF doubles the tail of
  such words by its own reckoning of the bracket; the source says why.

- **A syllable cut by a run keeps each sign's colour.** A syllable is shaped
  whole in the run it begins in, and each glyph takes the colour of the
  character it was made from, as Word draws it: the orange vowel sign of कृ in
  a word coloured sign by sign stays orange.

- **WordArt bends them shaped.** A curve (§20.1.9.10 `a:prstTxWarp`) takes the
  shaper's glyphs, offsets and order; before, half the signs were not drawn.

### Fixed

- **A word bracketed with /ActualText reads as its text** in Ream's own PDF
  reader, inline or named through the page's /Properties, nested inside a
  tagged paragraph or not. Word, InDesign and Chrome write the same brackets
  round ligatures and hyphens.

- **A `.doc` breaks its pages.** A page break (0x0C), a column break (0x0E), a
  line break (0x0B) and a paragraph set to start a page now do what they say;
  they were dropped, read as a space, or not read. A paragraph that ends in a
  break leaves its mark at the head of the next page, as Word sets it.

- **Each section of a `.doc` is its own.** It starts where its SEP says — a
  new page, an odd or an even one, or the page in hand — on its own paper,
  inside its own margins and gutter, under its own headers and footers: a
  first page's own, even pages' own, "same as previous" taken from the section
  before. 53379.doc, eight sections, goes from 23 pages to 28.

- **A `.doc` reads its style sheet and its fonts.** A heading is the
  heading's weight and size, a character style's italic reaches its run, and
  every run is set in the face Word sets it in, slot by slot, down the style
  chain to the document's defaults ([MS-DOC] §2.9.271). Before, every run was
  11 pt in the layout's default face.

- **A page number in a `.doc`'s header or footer counts the pages**, restarting
  and in the numerals each section asks for; it printed the number Word cached
  on every page.

- **Each character of a run is set in the font its slot names**: ASCII in
  `w:ascii`, East Asian text in `w:eastAsia`, complex script in `w:cs`, the
  rest — Cyrillic, Greek, accented Latin — in `w:hAnsi` (§17.3.2.26). A run
  inherits each slot on its own, so one that names only `w:eastAsia` and
  `w:cs`, as Word writes them by the thousand, keeps its style's ASCII font.

- **A page break stands where it is in its run.** A `w:br w:type="page"` in a
  run with text broke the page after the whole paragraph; "Latin", the break
  and "Second" printed "LatinSecond". The run is cut at the break, as Word
  itself writes one.

- **A list marker ends in what its level puts after it** (§17.9.29 `w:suff`):
  a tab, a space or nothing, in a `.docx` and a `.doc` alike; every marker
  was followed by a tab. And a marker's character is asked of the face that
  draws it: "第 1 章", Hebrew and Han numbering, and the Wingdings bullets of 13
  corpus files were a column of dots.

- **A property written twice reads as Word reads it.** LibreOffice writes
  `<w:b w:val="false"/>` twice, and the pair read as bold; a doubled size or
  outline level was lost.

- **A faked bold strokes in the colour it fills with** (§9.3.6); it was ringed
  in black.

### Changed

- **A character no font can draw is a loss.** It was drawn as an empty box with
  nothing in the text layer and nothing in the losses, and `strict: true` let
  it through. It is now a `text` loss naming the first characters and the page.

### Internals

- vitest is at 5.0.5. The Indic character table is generated from ICU by
  `scripts/build-indic-table.ts`; the shaping tests run on Noto faces cut down
  with hb-subset (OFL-1.1, see the fixtures' NOTICE.md).

## 1.33.2

A patch for a slide's lines, from the first fixes contributed to Ream from
outside — by Chinmay Singh (@Chinmay67), #116 and #117.

### Fixed

- **A slide's connectors and straight lines are drawn.** A connector,
  PresentationML's `p:cxnSp`, had no reader, so every connector on a slide was
  dropped: the elbow arrows between a diagram's boxes, the axes and vectors of
  a drawn chart, a dash-dot rule. A connector carries the same `p:spPr` and `p:style`
  as a shape and is read as one; and a box with no width or no height — which
  is what a horizontal or a vertical line is — is no longer thrown away as
  empty, so the rule a layout draws under every title comes back too. Fixes
  #112.

- **An outline with no colour is not drawn black.** An `a:ln` that sets only a
  width says nothing about the colour; with no style line to take one from it
  was stroked black all the same. It now takes its fill from the nearest
  layout or master shape that states one, keeping its own width, and with
  nothing to inherit the shape has no outline. Fixes #114.

### Internals

- The development toolchain's vite, markdown-it and fast-uri are at their
  current patch releases, and the documentation site's dependencies with them;
  the site describes 1.33.1. The runtime dependencies are unchanged.

## 1.33.1

A patch about what a document gives up as text — to Markdown, to a language
model, to a caller that reads the text and not the losses.

It started with Markdown made for a language model from Word, Excel and PDF
attachments, and with three reports from that use: a workbook's cell came back
cut to its column, a locked PDF came back empty instead of saying so, and a PDF
of ruled tables came back a cell to a paragraph with its sums broken in two.
Each was a mark of the page — a column's edge, a table's rules — standing in
for the text it framed. Excel's own PDF of a probe workbook settled what a cut
cell is: its whole text under a clip.

### Fixed

- **A cell's text is never cut — its box clips it.** A non-wrapping cell whose
  text overran its column was cut in the print model, by an estimate of its
  width, and the cut text was what every target got: Markdown, DOCX and HTML
  printed "Монтаж кровли" as "Монтаж кр". The text stays whole now, and the
  page clips it at the cell's box, as Excel's own PDF does — on the side Excel
  cuts it: the start of left-aligned text shows, the middle of centred text,
  the end of right-aligned text. HTML clips it in CSS. In the corpus 9 361
  cells of 86 workbooks come back whole in Markdown.

- **A workbook's cell stays in its own column in Markdown.** A page runs a
  cell's text on over its empty neighbours, and a right-aligned label running
  left came back in the column before its own.

- **Bold runs across a space in Markdown.** A PDF from TeX sets no space
  between two words and the reader writes one in the plain face, so a bold
  title came back `**Trace-based** **Just-in-Time** **Type**`. Whitespace now
  joins the emphasis around it — a line under or through it, or a link over it,
  still keeps two spans apart — and bold over the whole of a heading goes,
  since the `#` says it already. 94 of the corpus's documents change only these
  marks.

- **Markdown reads a PDF kept as a page for marks it drops as the document it
  is.** The reader keeps a page where its marks stand when it is mostly marks,
  which is what a paged target wants. Two kinds of mark are only the text's:
  letters the file names no character for, drawn because nothing else can be
  done with them, and the rules of a ruled table — an estimate drawn cell by
  cell is 84 strokes to 9 lines. Markdown drops both, and from such a page it
  had every line a paragraph and every sum cut where its groups stood apart:
  "1 250" and "000". It reads the file again, flowing, and gets the rows and
  the sums whole. DOCX, PDF, SVG and HTML keep the page.

### Changed

- **A PDF's wrong password is refused with `WrongPasswordError`**, as an Office
  package's is, and so is a locked PDF opened with no password; an Office
  package opened with none throws that class too, so one `instanceof` asks for
  a password whatever the file. A PDF used to come back as a document with no
  text and a line in the losses. Every revision of the Standard handler stores
  a verifier: RC4 and AES-128 files (R2–R4) were not checked at all, and a
  wrong password decrypted rubbish with nothing said. The owner password opens
  a file as well, and streams and strings are decrypted by their own crypt
  filters — a file that keys only its embedded files opens without one.

### Internals

- The documentation site's llms.txt says what Ream reads and writes — PDF in,
  Markdown out — and its abridged set is the guides; the site has one sitemap,
  states its content signals and carries the copyright in full.

## 1.33.0

A release about charts, set and drawn as Excel sets and draws them.

Excel's own PDFs of probe workbooks were asked again, about charts this time:
what face a chart's text is in, what a pie's labels say and where they stand,
how a 3-D chart stands. Excel's PDF draws a 3-D chart as a picture, so those
were measured by their pixels — how deep a bar is, which way its depth runs,
how much darker its top and its side are than its front. The corpus then showed
what else a chart part asks for that was not drawn: a stack's width, a
cluster's overlap, gridlines a chart has not got, axes their author deleted.

### Added

- **3-D bar and column charts stand in three dimensions.** §21.2.2.15
  `c:bar3DChart` was drawn flat. Each bar is a box now, standing in a box of
  walls and a floor seen as the chart's view (§21.2.2.228) turns and tilts it:
  each point of depth moves `sin rotY` across and `sin rotX` up; a bar is
  `depthPercent` of its width deep and the box that and `gapDepth` more; a
  bar's top is 0.76 of its colour and its right side 0.635, a bottom or a left
  side seen from below or turned left 0.4. The gridlines run across the side
  wall and along the back wall, the floor is ruled in light grey unless the
  chart clears it, and the walls are filled and ruled as the chart says. A 3-D
  value axis takes no 5% past its data — 10…20 runs 0…20 — the upright axis
  stands on the box's outer edge, and a value labels a column over the far
  edge of its top. A view of no angle at all is flat, as Excel draws it.
  chart-dupe.docx, tdf128207.docx and LIBRE_OFFICE-100610-0.pptx's five bar
  charts now stand in 3-D.

- **A 3-D pie is a tilted disc.** §21.2.2.140 `c:pie3DChart` is an ellipse
  `sin rotX` as tall as it is wide, standing 0.25·cos²(rotX) of its radius
  deep, its front edge each slice's colour darkened; a view without `rotX` is
  edge on, as Excel draws it. A slice stands out by its `c:explosion`, the
  series' own and each point's; a flat pie's first slice turns to its
  `c:firstSliceAng`; and a pie fills the box its author sized the plot to.

### Fixed

- **A chart's text in the face, size and colour Excel sets it in.** Not the
  workbook's Normal font at 9pt in grey, a 13pt title: the theme's minor font at
  10pt in its text colour, the title and the axis titles bold, under the
  chart's own `c:txPr` and each element's over it. A workbook without a theme
  part sets its charts in Calibri when its Normal font is a plain Calibri, and
  in Aptos Narrow, the Office 2023 minor font, otherwise — a Normal font marked
  as the theme's (`<scheme val="minor"/>`) among them. Word and PowerPoint
  charts are drawn as before.

- **A pie's data labels say what they are asked, where Excel sets them.** A pie
  with no `c:dLbls`, or whose switches show nothing, carries no text; shares are
  whole and add up to a hundred — 10, 20 and 15 of 45 read 22%, 45% and 33%;
  the parts come in Excel's order, joined by the chart's separator. A label
  stands inside its slice where it fits, outside, wrapped and tied back by a
  leader line, where it does not, and where its author dragged it if they did;
  labels set round a pie give way to each other rather than pile up. 10 of the
  corpus's 25 pies drew shares nobody asked for.

- **A scatter's axes told apart by where they sit.** The x axis's fixed ends,
  step, number format and title went to the y axis: DataTableCities.xlsx now
  runs −180…180 by 60 and −90…90 by 30, in `0"°"`, as it says.

- **A plot its author sized is that box** (§21.2.2.104, an `inner` manual
  layout), the axes' labels and titles outside it. Fifteen of the corpus's
  charts size theirs.

- **A stack is one bar wide, a cluster spaced by its overlap.** A stack took
  0.7 of its slot whatever its `gapWidth`, where Excel stands one at 150 in 0.4
  of it; `c:overlap` was not read, and the bars of Excel's own clusters, which
  it spaces at `-27`, touched and stood a tenth too wide.

- **Gridlines only where an axis has them, nothing of a deleted axis.** Every
  chart was ruled, those without `c:majorGridlines` too, and a horizontal bar
  chart took its gridlines' rule off its category axis; an axis its author
  deleted (`c:delete`) still drew its rule and its labels.

- **A chart in HTML has its frame, its plot's fill and its gridlines**, which
  the HTML writer stopped drawing when they moved into layers of their own.

### Internals

- The development toolchain is at its current releases — vite 8.3.2 among them,
  and api-extractor's lodash and minimatch at their patched ones through an
  override — and the documentation site runs on Astro 7 and on 1.32.1. The
  runtime dependencies are unchanged.
- The corpus harness keeps only whole fonts in its font cache and fetches again
  a file that is not one; the SVG stand measures a page by its own background;
  the veraPDF suite waits as long as veraPDF takes.

## 1.32.1

A patch about what a file can make Ream do, and about numbers as Excel writes
them.

CodeQL, added in 1.32.0, flagged regular expressions that a document built for
the purpose could make quadratic. Looking for the same shape through every
reader found over twenty more, each a place where a crafted file could stall a
conversion, and a chart part could ask, in a few hundred bytes, for more
memory, stack or steps than there are. Every one is now read in time linear in
what it reads; each was run side by side with the code it replaces, over
hundreds of thousands to millions of random inputs, and never read anything
differently. Excel's own PDFs of probe workbooks then settled how
a number is shown: General in a cell, a format that asks for many places, and a
value axis's step and labels.

### Fixed

- **A crafted file no longer stalls a conversion.** Each of these took the
  seconds shown on input built to stall it, and now takes milliseconds:
  - an agile-encrypted package's descriptor, read before any password is
    checked (16 s and 5 s);
  - a number format's code, read again in every cell that names it (15, 41, 3
    and 24 s), and a part repeating `<!DOCTYPE ` (12 s);
  - wildcard criteria in COUNTIF, SUMIF, MATCH and the lookups, which a
    conditional format evaluates as the sheet is drawn — `*a*a*a*a*a*b` over a
    hundred letters took seconds, and each star more multiplied it; a slicer's
    style number and a VML length (8.9 s);
  - the Word scans beside the parser — the embedded fonts in fontTable.xml
    (9.6 s), the fonts to download (4.9 s), the document's language (18.9 s), a
    MACROBUTTON's text (8.3 s), a picture bullet's size (8.8 s);
  - in a PDF, a FreeText note (17 s), a /DA colour (6.3 s), a face name split
    at its capitals (6.5 s), a text field's stale appearance (2.4 s) and the
    blanks a line ends in (12.8 s);
  - in Markdown, the blanks trimmed off a line, a span and a list item (24 s and
    30 s), and a list item's number read off its marker (33 s).

- **A chart part no longer runs out of memory, stack or time.** A `c:ptCount` of
  two billion ran the process out of memory, a fatal error no caller can catch;
  a `c:majorUnit` of 0.001 drew 30 003 labels and 0.00001 overflowed the stack;
  values at ±1.7E+308 sent the search for a step round forever; a series
  of 200 000 points overflowed `Math.min`. A chart now keeps at most 1 048 576
  points, as many as a sheet has rows, shared among its series; a point's own
  colour and label are looked up rather than searched for.

- **A tag of any length is read.** fast-xml-parser 5.7.3: 5.7.0 overflowed the
  stack on a tag past about 125 000 characters, and Word writes such tags
  itself — the `o:gfxdata` copy it keeps of every VML shape. Every XML part of
  the corpus, 46 021 of them, reads the same under both.

- **A value axis cut and labelled as Excel does it**, measured on 44 axes of its
  PDFs: no step cuts the axis into more than 500 intervals; the automatic ends
  round out to the author's step; the far end takes 5% of its reach from the
  near end (70…96 runs 0…120 by 20, where we drew 0…100 by 10); two fixed ends
  divide their own span; a label is General in nine characters, the sign among
  them. A scientific label's E and + are in the font subset — they drew blank.

- **A number shown to as many places as its format asks.** A code asking for
  101 places threw out of the whole conversion, and past seventeen significant
  digits we printed the binary expansion — 0.1 to twenty places came out
  0.10000000000000000555. As Excel shows it: a double's first 15 significant
  digits, rounded half away from zero where the format cuts it, then zeros. The
  same rule writes out a number from 1E+21 up, rounds a scientific mantissa on
  the decimal (1234.5 under `0.000E+00` is 1.235E+03), and rounds a value under
  a millionth that lands on a half (2.5E-08 to eight places is 0.00000003). All
  103 probe cells read as Excel's; 52 had not.

- **General in a cell as Excel writes it**, read off 248 cells of its PDFs: the
  number as it is, to 15 significant digits, where it fits; else the finest of
  it rounded or in scientific notation, without the zeros a mantissa ends in;
  rounded on the decimal. A column's room leaves out the cell's padding, which
  had kept one digit more than Excel shows; a merged cell has the whole merge;
  and a number too wide for every way of writing it fills its cell with #
  rather than being clipped to another number. 20 of the corpus's 642 workbooks
  change, 653 cells in all.

### Internals

- CI runs its actions at their current majors (checkout, setup-node and
  upload-artifact v7, upload-pages-artifact v5, deploy-pages v5) and builds on
  Node 24: GitHub had warned that the release job's actions were written for
  Node 20, and the builds ran on 23, out of support since 2025.
- The stand's LibreOffice lock holds when two builds ask at once, its owner's
  pid in the lock itself. The corpus harness decodes `&quot;` and `&apos;` in
  mutool's text, reads its font cache rather than checking it first, and writes
  each fetched file beside its name before renaming it into place. The test CFB
  builder writes as many FAT sectors as its streams need.
- The documentation site runs on 1.32.0, and its guides say how a workbook
  comes out: its PDF the printed pages, its HTML and SVG as Excel's window
  shows it.

## 1.32.0

A release about workbooks, and Excel as the judge of them.

Until now a spreadsheet was checked against LibreOffice — its PDF, its pixels.
This release asked Excel. Excel exports a PDF without a window, and each
question LibreOffice answers its own way was put to it as a small workbook
built for that question: where a chart across a page break prints, how a sheet
that reads from the right turns round, what colour a table's stripes are, what
a tint of 0.8 comes to. Where a file carries Excel's own arithmetic — the
absolute position it writes beside every anchored drawing — that was read as
well, and it settled how wide a column is in a Chinese or Japanese face.

A workbook also has two new ways out. As HTML it comes out as Excel's window
shows it, not as its printed pages without the paper; as SVG, as pictures of
its sheets, each whole, its text drawn from the faces' own outlines.

### Added

- **A sheet that reads from the right.** §18.3.1.87 `rightToLeft` is read: the
  grid turns round — column A at the right edge, each cell's left and right
  borders crossed over, the drawings mirrored but not turned (a right arrow
  still points right) — and on paper the sheet meets the right margin. What a
  cell shows does not turn: its text keeps the side its alignment names, and
  runs on past the cell the way that side points. General alignment sets text
  by its first strong character, on any sheet. `readingOrder` is read and
  written back. tdf66668.xlsx, a Hebrew house budget, came out as its own
  mirror image.

- **The notes a sheet shows.** A note whose VML shape is visible is drawn
  where Excel draws it: in its `x:Anchor` box, the comment's runs in their own
  faces, VML's hard shadow, a line to the cell's corner. A window always shows
  them; paper does under `cellComments="asDisplayed"`, and lists them all only
  under `atEnd`. A window also flags every noted cell with Excel's red corner —
  purple for a threaded comment — and shows the note on hover.

- **A table drawn in the style it names.** §18.8.40: the sixty styles Excel
  builds in — TableStyleLight1…21, Medium1…28, Dark1…11, from the standard's
  own presetTableStyles.xml — and the ones a workbook defines in
  `<tableStyles>`. Each region is laid over the table in §18.8.41's order — the
  whole table, column and row stripes, last and first columns, header and
  total rows, their corner cells — with its fill, weight, colour and rules, a
  region's `vertical` and `horizontal` ruling between its cells. Stripes run
  through the data rows only, from the first. The cell's own formatting stays
  on top, edge by edge; its text takes the table's colour only where its font
  names its colour as the Normal style does, which is how Excel tells a
  `theme="1"` black from an `rgb` one. Six styles were set beside Excel's PDF
  of them.

- **Structured references.** `Table[Column]`, `[#All]`, `[#Data]`,
  `[#Headers]`, `[#Totals]`, `[@Column]` and column ranges evaluate, and a
  defined name that is itself a formula resolves — simple-monthly-budget.xlsx
  tops its gauge at `SUM(tblIncome[Amount])`.

- **A category axis on several levels.** A pivot chart labels its categories
  on two levels and more (§21.2.2.115 `c:multiLvlStrCache`): the first labels
  each bar, each later one is a row of groups under it, centred under what it
  spans, ruled apart. WithChartSheet.xlsx's six bars stood in the first six of
  sixteen slots under a jumble of years and measure names.

- **CodeQL.** Code scanning with the `security-extended` queries runs on every
  push to main, every pull request and weekly, over the library's TypeScript
  and the workflows themselves.

### Changed

- **A workbook as HTML is Excel's window.** `convert('html')` (and the
  `createConverter` facade) projects a workbook for a screen: every visible
  tab, an empty one too, a `<section data-sheet>` under its name; one table a
  sheet, all of its columns at full size; no print area, repeated titles, page
  breaks, printed headings or centring; text running on across the row.
  Drawings stand where they are anchored, over the cells. The window's
  gridlines are drawn where `showGridLines` asks — on every edge no border
  claims and no fill covers, giving way to a neighbour that rules it. Headers
  and footers are print furniture and are left out. Until now it was the
  printed pages without the paper: column bands a page wide, shrunk by the
  print scale, the sheets run together, the drawings stacked above the grid.

- **A workbook as SVG is a picture of each sheet.** Each sheet whole, on a
  page of its own as large as what is on it — the way LibreOffice's whole-sheet
  export draws one — with its gridlines where the window shows them. Every
  glyph is drawn from its face's own outline, sized, condensed and slanted as
  the PDF sets it, the words laid over it unseen for search and selection, so
  the page is one drawing in any viewer with no font to find. Pictures, shapes
  and their opacity, dashes and gradients are placed as the PDF places them.

- **A workbook with no theme takes Office 2023's colours.** A theme colour in a
  workbook that carries no theme part is Excel's own starting theme now —
  accent1 156082, then E97132, 196B24, 0F9ED5, A02B93, 4EA72E — where it was
  2013's 4472C4 set. Excel's PDF of such a workbook paints exactly these.

### Fixed

- **A tint as Excel works it.** §18.8.19 is worked in the Windows HLS model —
  0…240, integer steps — in tenths of a percent, as Excel works it: all fifty
  shades of its colour picker come out to the digit (4472C4 lightened 80% is
  D9E1F2, where it was DAE3F3), and so do 471 cells of a 483-cell grid Excel
  drew of 23 colours under 21 tints. A tint lightens an `rgb` or `indexed`
  colour as it does a theme one.

- **Columns as wide as Excel makes them.** A Chinese, Japanese or Korean face's
  digit counts a pixel more than its half-width figure — 宋体 12 is 9px,
  ＭＳ Ｐゴシック 11 and 宋体 11 are 8px — which every absolute position Excel
  wrote beside an anchor in 45540_form_Footer.xlsx, 50299.xlsx and 55745.xlsx
  agrees with. A column no `<col>` covers is its `baseColWidth` digits and
  padding rounded up to Excel's step of eight pixels (Calibri's famous 64px).

- **Drawings on paper.** A sheet's drawings print on the pages their cells do:
  each page shows the part over its own rows and columns, cut off where they
  end — a chart across a page break prints in two pieces — a drawing in the
  print titles repeats on every page, nothing outside the print area prints,
  and the rows a drawing reaches print. Hidden rows and columns take no room; a
  drawing's anchor counts columns in the grid's own unit, and moves with a
  printed headings band. Drawings cover the cells under them, and one marked
  `fPrintsWithSheet="0"` stays on the screen. A control a VML group holds
  stands where Excel put it — 45540_form_Footer.xlsx's 27 industry check boxes
  had come out as a list after the form — and a box placed by points alone
  lands on the rows Excel counted it by.

- **Charts.** An automatic value axis takes Excel's ends and step, measured on
  eight of its column charts. The category axis lies where it crosses the
  value axis (`crosses`, `crossesAt`, `tickLblPos`) — on the zero line of a
  chart with values below zero — and a reversed one keeps its values at its
  start; a crowded axis is thinned by the labels it draws, a point's index
  among them. A bar chart keeps its names inside its frame, and a long title
  wraps. A chart's system colours are read and transformed (`sysClr` with
  `lumMod`/`lumOff`). A chart sheet prints landscape, its chart filling the
  page.

- **Data bars and icon sets.** A data bar joins its 2009-extension half by id —
  solid where `gradient="0"`, 10–90% long, inset, the full height of a merge,
  in its theme or indexed colour; a colour scale, bar or icon set evaluates a
  stop that is a formula; an icon set that shows its icon only hides the value.

- **Cells.** An indent is three spaces of the Normal font a level, from the
  side the cell is aligned to, where it was three digits from the left. A `?`
  in a number format is a digit — Excel's own Accounting zero printed "-??" —
  and a `0` pads the integer part. Printed headings shrink with a sheet the
  print scale fits, where full-size row numbers grew every row. A line in a
  row of fixed height stays while its baseline fits.

- **HTML.** A run that names its font keeps its size, weight and colour — the
  family's quotes closed the style attribute, and nearly every run fell back to
  the browser's default face. A row keeps its height, a cell its vertical
  alignment, a fixed grid its widths. A cell's edge goes to the neighbour that
  rules it. A line draws its arrowheads, and a horizontal one draws at all.

### Internals

- What drawing a page asks of every writer — a line's token order, a justified
  space's stretch, a faked italic's lean, dash patterns, a washed picture's
  veil — lives in `layout/line-paint`, shared by the PDF and SVG writers.
- Two benches beside the PDF one: `npm run stand:html` (port 4478) and
  `npm run stand:svg` (4479) set a workbook's web page and SVG beside
  LibreOffice's.

## 1.31.0

A release about three documents and the pages they come back on.

comments.pdf is a conference paper TeX set in two justified columns, with
figures of boxes and arrows, code listings across the head of a page, a ruled
table of benchmarks, bar charts and a signature stamp. canvas.pdf is a cheat
sheet of small tables, two columns to the sheet under dark bars. freeculture.pdf
is a book of 352 pages that ends in a two-column index. Each was converted to
`.docx` and opened in Word and in LibreOffice beside its source, page by page,
until it came back on the pages it has: comments.pdf on 14 in both, every page
ending in the paragraph the source ends it in, where Word had set it on 28 and
LibreOffice on 22; canvas.pdf on 2, where it took 5 and 6; freeculture.pdf on
355 in Word and 354 in LibreOffice, where it took 395 and 376.

Two changes did most of it. A PDF's own faces now travel with its `.docx` —
rebuilt from the programs the page drew with, kerned and joined as the page set
them — so a line breaks where the page broke it, not wherever a substitute's
widths put the break. And a Word document is laid out the way Word sets it:
lines as tall as Word makes them, the spacing between two paragraphs shared
rather than added, a paragraph's first and last lines kept from standing alone,
a heading kept with what it heads — each rule measured in Word before it was
written.

### Added

- **A PDF's faces travel with its `.docx`.** The reader keeps, per face, the
  outline of every character the page drew and the advance it set it at —
  TrueType, CFF and Type 1 alike — and the writer builds a TrueType font of
  them, with the page's own advances and a Unicode cmap, and embeds it
  (`w:embedTrueTypeFonts`). A face the page kerned carries its pairs as GPOS
  `kern`, and its runs ask to be kerned (`w:kern`); a face that drew "fi",
  "ffl" or Calibri's "tt" as one glyph carries them as GSUB ligatures
  (`w14:ligatures`), and the document states Word 2013's layout
  (`compatibilityMode` 15), the only one in which Word forms them. OS/2
  `fsType` is honoured: a restricted face stays out, with a `fonts.embedding`
  loss. A face whose program cannot say what the page showed stays out too, and
  so does one that sets a shaped script. Word opens such a package with Minion
  Pro and Old Hungarian drawn from it on a machine that has neither.

- **A space as wide as the page set it.** A face's space is the width the file
  states, not the 500 an unreached `/Widths` reads as — pdfTeX's subsets had
  embedded spaces twice their own width. A word space TeX shrank to fit a line
  is written as narrow as TeX set it (§17.3.2.43 `w:w`, never below two fifths
  of the face's), so a re-set line holds the words the page's does.
  `RunProperties.widthScale` carries `w:w` — written, laid out and drawn — and
  `w:spacing` is written back, where it was read and dropped.

- **A figure and the words set on it are one drawing.** Paths that stand
  together and draw something — a curve or a slant among six paths and more, a
  chart's bars — are found before the page's text is read, with their axes, the
  pictures inside them and the labels set on them, and set as one inline group
  in a paragraph of their own in their column; one that reaches across a gutter
  spans the columns. The writer writes a drawing group as the `wpg:wgp` it is,
  where it wrote one empty shape, and a text body that does not wrap as
  `a:bodyPr @wrap="none"`. A chart whose face numbers its glyphs and says
  nothing of its codes has its labels drawn as the shapes they are.

- **Code listings, and tables across the columns.** A line set wholly in a
  typewriter face is a line of code, kept on its own with its comments on the
  stop the page set them at. A row of four cells and more is a table's, and a
  block of such rows spans the page where it reaches over the gutter; the line
  over it heads it, its first column starts where its words do (`w:tblInd`,
  now written), a rule across it is the top border of the row under it and as
  wide as the page draws it, and a rule drawn down between two of its columns
  divides them. A page's gutters are looked for without its listings and its
  tables.

- **Page numbers are numbers.** The numeral in a running band that changes from
  page to page is the page's number, decimal or roman as written; where the
  count starts again a section opens, numbering its pages in those numerals from
  the number the page prints (`w:pgNumType w:fmt`, read and written —
  `SectionProperties.pageNumberFormat`), and the band prints a PAGE field. A book
  that leaves its blank pages out, its count jumping as it does, is numbered all
  the same. A tagged document's head and foot are read off the words its tree
  names nowhere.

- **A book's two sides have feet of their own.** Where a book signs its even
  pages at one edge and its odd ones at the other, each side gets a footer
  (`w:evenAndOddHeaders`) that says what that side's pages say, and its number.
  A foot is found by its line nearest the text, so a side that adds a line under
  its folio has a foot all the same: freeculture.pdf's 235 folios, and the URL
  under most of them, had been read into its text.

- **A section's lines may run down the sheet.** §17.6.20 `w:textDirection` is
  read, written and laid out (`tbRl`, `btLr`), and a PDF page whose words run
  down its sheet is set as such a section: hello_world_rotated.pdf's five pages
  open in Word with their words down a landscape sheet.

- **A Word document is laid out the way Word sets it.** Each rule was measured
  in Word for Mac before it was written:
  - a line stands as tall as its faces make it — the hhea line, or the typo line
    where a face says to use it — the tallest ascent and the deepest descent
    taken apart, a list marker adding its ascent, a picture standing on the
    baseline; nineteen families match Word to within 0.002 of their size;
  - a paragraph's first and last lines never stand alone on a page
    (`w:widowControl`), a heading goes to the next page with what it heads, and
    a paragraph asked to stay whole does (`w:keepNext`, `w:keepLines`) — read
    from `.docx` and `.doc`, written, and laid out;
  - two paragraphs stand the larger of their spacings apart, not the sum, and a
    space before is dropped at the head of a page or column where Word drops
    it; automatic spacing is 14pt in every compatibility mode;
  - a table's horizontal borders take the room they are wide, and a Word 2010
    table stands out by its first cell's margin, its first column in line with
    the text above it;
  - each page sets its body below the header and above the footer it shows;
  - a line beside a float holds what its indents and the float leave, with no
    fixed gap, and a VML shape stands off its text by Word's 9pt.

### Fixed

- **A page in columns is read down them.**
  - A gutter is the white between two columns, not where most of a ragged
    column's lines end: freeculture.pdf's index came back with its columns a
    third narrower than the page's, thirteen pages run to twenty-seven. A
    justified column is read in its columns, and a column a few ems wide beside
    a gap the page's lines run across is a table's.
  - A page that turns to its next column short of the foot breaks there, the
    break a paragraph of its own and the next column's first line standing
    where the page stands it; a last page set in balanced columns ends their
    section on that page.
  - A block of prose beside another is set as its paragraphs, not a line
    apiece; the white under a block across the page is its space after; a page
    that opens a section starts it on its own sheet, and every section is set on
    its sheet's margins.
  - An index's entries hang: each is a paragraph, and the lines that carry one
    on are part of it.

- **A paragraph ends where the page ends it.** In a justified column a line
  short of the measure ends its paragraph; a centred line the next one's first
  word would have fit on ended its; a line that opens with a bullet or a hanging
  label opens a list item; a line set out on stops is a paragraph of its own,
  and a run the page reaches with spaces lands on the stop the lines around it
  share; a line stands on its type's baseline, not on a footnote mark set over
  it; a paragraph is indented from the edge of its column.

- **Words come back as they read.**
  - A step as wide as most of the face's space is a word space —
    freeculture.pdf came back "law,Internet" through all its pages; a dot
    stepped on after a word is the rest of an ellipsis, a space drawn over a
    word is none, and a highlight's band runs across the space between the
    words it marks.
  - A dash closed up to its word takes no space at a line break: "pages
    291–300".
  - An accent TeX strikes over a letter is composed with it: "naïve", not
    "na¨ıve".
  - Greek and TeX's mathematics are read by the names its fonts give them, "α"
    and "∗" among them.
  - A Type 1 face is as bold as its program says ("NimbusRomNo9L-Medi"), and a
    CFF flex curve lands where Type 2 says it does: freeculture.pdf's "1" stood
    with a gap after it, and its "L" had lost its foot.

- **A heading on a bar keeps its bar.** A box filled in one colour behind a
  single line is written as that paragraph's shading (`w:shd`) with borders of
  its colour, and moves with the line; the writer writes a paragraph's shading
  and its rules' `w:space`, which it read and dropped.

- **Pages.** A media box with no area is a Letter sheet (boundingBox_invalid.pdf
  lost a page to it); what stands off the sheet is a mark on it, not a line of
  the page; a tagged document opens a page where its source page ended short,
  spaced from its top only where its tree opens it there; a path inside its clip
  is drawn however far its curves' handles stand (comments.pdf's signature had
  come back as a black bar).

- **A `.docx` read and written again.**
  - `word/settings.xml` is written: even-page headers, a head-bound gutter,
    `doNotExpandShiftReturn` and the compatibility mode come through.
  - `word/styles.xml` states the defaults the writer leaves out, which Word
    otherwise takes from its own Normal — every paragraph 8pt further from the
    next, lines 1.08 apart, an 11pt run set in 12.
  - A line spaced in lines is written back in 240ths of a line — Word's own
    Normal, 1.08 lines, had come back as 0.65 — and a line break as `w:br`, not
    a newline inside the text.
  - A drawing the text wraps round is not behind the text; a drawing anchored
    to a paragraph that breaks to a new page goes with it; a page break on a
    line of its own stays on the page it ends; a header picture bound to `ve:`
    (Word 2008 for Mac) is found.

- **A remote face the network lost is asked for again.** A rejected download, a
  set that failed and a set that came without one of its faces are forgotten as
  they settle, so one dropped connection no longer breaks a family for the life
  of a server; a required face still throws, the network's error as its
  `cause`.

### Internals

- The test suite makes no network request: the Arimo face the library downloads
  for a document that names no font is checked in, under its OFL-1.1.
- The model gains `FlowDoc.typesetBy` (`'word'` for a document Word sets, whose
  rules the layout then follows), `FlowDoc.faceOutlines` and
  `FlowDoc.compatibilityMode`; `RunProperties.widthScale`, `kerningMinPt` and
  `ligatures`; `ParagraphProperties.widowControl`, `keepNext` and `keepLines`;
  `SectionProperties.textDirection` and `pageNumberFormat`.

## 1.30.0

A release about four hundred pages and the `.docx` each one becomes.

Until now a PDF read into a document was judged by a score over the pixels of a
PDF written back out. This release judged it where it lands: every file of the
pdf.js suite converted to `.docx` twice — by LibreOffice's own PDF import and by
Ream — both drawn by the same LibreOffice, and set beside the source page. All
four hundred were looked at, a sheet of twelve at a time.

Two things came of looking rather than counting. The reference is wrong in
places of its own: it draws a page's whole media box where a viewer shows the
crop box, drops fill and stroke opacity and an image's colour key, fails on
some JBIG2, and cannot show a text box turned by an angle once it is saved as
`.docx` — its own package reopens with the words upright. Where it is, the
source page decides, and several fixes below score farther from the reference
and nearer the page. And the writer turned out to drop things the model has
long carried: a picture's crop and turn, a fill's opacity, a line's own dash
pattern — as much a loss on a `.docx` read and saved again as on a PDF.

### Added

- **Blocks set side by side read down each on its own.** An invoice sets its
  dates and numbers in a stack of labels and values beside the address it
  bills, each stack with its own leading, and read across every line caught a
  line of the other into a row: bigboundingbox.pdf came back as "INVOICE →
  Jun 3, 2013 → 23 Main Street" and ran onto a second page. A column is read
  region by region now, and a band of blocks on different baselines is set as
  the borderless table a writer would set it in, each block read down on its
  own. Blocks whose lines do share their baselines stay one text, read across
  on its stops.

- **A dashed line keeps its pattern and its cap.** §8.4.3.6 — `d`, `J` and a
  graphics state's `/D`, `/LC` and `/LW` are read, and a stroke becomes a line
  with the page's own pattern (`a:custDash`, in pen widths) and cap; the butt
  cap is stated too, since a `.docx` line that states none is capped square.
  The writer writes `a:custDash` at all now — the reader always parsed it.

- **Opacity survives the trip.** §11.6.4.4 — a fill's `/ca`, a stroke's `/CA`
  and a picture drawn part-way through are written as `a:alpha` and
  `a:alphaModFix`, and a line read from a `.docx` keeps its opacity apart from
  its colour instead of fading twice. bug1755507.pdf's card no longer stands on
  a solid black shadow, and inks_basic.pdf's grey ink line is grey.

- **A picture keeps how it is drawn into its frame.** Its crop (`a:srcRect`),
  turn and mirror (`a:xfrm`) are written; a cropped picture read from Word and
  saved again no longer comes back whole and squeezed into the frame its crop
  was sized for. §8.9.5 — a PDF image whose matrix mirrors it is a flip and
  then a turn.

- **A CMYK JPEG is given back in the colours its inks paint.** A PDF states a
  four-component JPEG as ink, and a picture file of CMYK is read by every
  viewer in Adobe's inverted convention, so cmykjpeg.pdf's photograph arrived
  as a black rectangle. The baseline decoder takes four components and Adobe's
  YCCK, and such a JPEG is re-coloured through the image's space and `/Decode`.

- **An image's colour key leaves the samples it names unpainted** (§8.9.6.4),
  held against the sample values before `/Decode`.

- **What a form writes stands in its own box.** A button's caption, a field's
  value, a tick and a free-text note are placed where the annotation stands,
  above the box they are written on, instead of being read into the page's
  lines: evaljs.pdf's "Execute" stood at the margin, two hundred points from
  its button. A form that asks for its appearances rebuilt (`/NeedAppearances`,
  §12.7.2) shows its fields' values rather than the stale text of the old
  appearance; a free-text note with no appearance is drawn from its
  `/Contents` (§12.5.6.6); an appearance paints inside its `/BBox`.

- **A path filled with a pattern drawn in lines takes the pattern's tone.**
  §8.7.3 — hatches and grids, which nothing lifted, are filled with the
  pattern's colour at the strength its tile covers; an uncoloured pattern
  (§8.7.3.3) in the colour `scn` gives it.

### Fixed

- **Text keeps the words it is.**
  - A ligature is read as the letters it joins: "ﬁrst", "difﬁcult" and
    "chaostreﬀ.at" were not the words they spell to a search or an edit, and a
    face without the form set it in another's, wider.
  - A word space inserted between runs takes the size and face of the words
    around it: in 60-point type an eleven-point space closed "78 110" up to
    "78110", and in small type it pushed lines over.
  - A ToUnicode range is judged code by code (§9.10.3): TCPDF's `<0000>
    <00ff> <0000>` left every Latin letter of basicapi.pdf unmapped.
  - A glyph named by its index is read through its program's `cmap`, and the
    number in its name in the numbering the font uses — decimal `g1004` is
    not glyph 4100.
  - A composite font's CIDs are read as characters where its `/CIDToGIDMap`
    says so, and a non-embedded core face — Arial, Verdana, Times New Roman
    and their like, `Identity-H` with no `/ToUnicode` — is read in its own
    glyph order: issue11242_reduced.pdf reads "VAT Code" where it read
    nothing.
  - A font whose `/Encoding` names no encoding is read through its program's
    own, and a code its `/Differences` leave `.notdef` is no character.
  - Punctuation a font names no character for is read off the shape the page
    draws — a dash, a colon, a full stop, a bracket — and traced glyphs that
    stand together are drawn a word at a time, not a shape apiece
    (TAMReview.pdf: 42,000 shapes to 2,600).
  - A glyph kept before a dropped one in a TrueType subset is read to where
    it really ends.
  - Right-to-left text keeps its size, weight and face in the complex-script
    slots Word reads it by, a right-to-left line ends on its left, and a
    mixed run is put in reading order by the bidi rules (UAX #9).

- **A face is named, weighted and classed the way it is.**
  - A run names its font's family — `Inter`, not `inter-semibold`, which no
    word processor has — without the producer's debris: `Courier
    New,Bold-WinCharSetFFFF`, `-Identity-H`, a serial number or a synthesised
    slant is not part of the family.
  - A face is bold where its own program says so, and not where only the
    ForceBold hint says so against a name that states `-Light`.
  - A family the substitution tables know decides its class over the
    descriptor's flags — for a sans as much as a serif — and a family named
    for its fixed pitch (`Roboto Mono`, `LucidaTypewriter`) is a typewriter
    face.

- **A line stands where the page set it.**
  - Every line is set in an exact box at the page's own pitch, and the white
    before a paragraph is the gap less the boxes standing in it; a placed
    line stands on the page's baseline, and the paragraph a floating mark is
    anchored in takes no room.
  - A gap that lands on a stop the lines around it share is a tab; a column
    of figures ending together is set against its right edge; a ruled set of
    paragraphs is ruled between its members; a rule drawn cell by cell is one
    rule.
  - A line has the spaces the page shows, once each; a line the page set in
    one piece may run into the margin rather than wrap onto a page of its own;
    a narrow column keeps its measure; a sheet of a line or two keeps a line
    its next word would have fit on.
  - Type too small to read — TCPDF's one-point "Powered by TCPDF" — is a mark
    on the sheet, and measures nothing; a running foot is found under a
    one-line sheet; the last text of a sheet, set far below the rest, stands
    where the page set it; a blank page is still a page.
  - A page number field keeps its size, and a one-line foot its side.

- **Drawings are drawn as the page draws them.**
  - The `v` and `y` curves are drawn (§8.5.2.2).
  - An axial shading runs the way its matrix carries it onto the page, and a
    shape shows only the part of its axis it covers: issue10572.pdf's six
    stripes had come back as twenty-four hairlines.
  - A fill set in an Indexed space is its table's colour; a line stroked with
    a shading pattern takes the sweep's middle, not black.
  - An inline image is read to where its own encoding ends, past an `EI` its
    bytes happen to spell.
  - JBIG2: the standard tables B.7 and B.10 are the spec's, and a symbol
    dictionary starts from the statistics it names.

- **A tagged document is read the way it means it.** §14.8 — its `/RoleMap`
  is followed, inline elements (MathML among them) are a stretch of their
  parent's line, an element's own text keeps its place among its children,
  and a space stands between two stretches only where the page shows one.

- **The `.docx` Word reads.**
  - The properties of a paragraph are written in the order CT_PPrBase
    demands; Word refuses or drops a child out of order.
  - A float's z-order is ranked from Word's own floor, 0xF000000: numbered
    from zero, the first two marks of every page came back over everything
    drawn after them.
  - A foot whose run names no face no longer throws.

### Internals

- **The stand.** `npm run stand` serves a bench at http://localhost:4477 and
  `npm run stand:build -- <pdf…>` puts files on it: the source page, drawn to
  its crop box, beside LibreOffice's `.docx` and ours, each drawn by the same
  LibreOffice, with a map of where the two disagree. The list sorts worst
  first; a pass over a corpus survives its slowest file and `--missing` picks
  up where the last one stopped.
- The visual harness can render the `.docx` we write (`--target docx`), and a
  test walks the writer's own output against the sequence each property block
  declares.

## 1.29.0

A release about two invoices.

Not test files: the invoice and the receipt this project's own billing sends,
converted to `.docx` and opened. They came back unusable, and every fault was
ours — while the four hundred files of the pdf.js suite, measured before and
after, moved from 6.308 to 6.278 over the same 366 comparable files, one of
them accounting for the difference.

That gap is the point. A corpus of renderer bug reports is one page and one
feature apiece; a document a business sends is labels down the left and figures
against the right margin, two address blocks side by side, a rule typed out of
hyphens, a space in the corner of every sheet, and a subset font that declares
U+0000 for every mark of punctuation. Nothing in the suite is shaped like that,
and the score said everything was fine.

### Added

- **A page number is a field.** §17.16.19 — the reader has marked the number in
  a running foot a `PAGE` field since it learned to find a foot at all, and the
  docx writer had no fields, so the mark was dropped on the way out and a
  receipt's second sheet came back saying "Page 1 of 2". The writer writes
  `w:fldSimple` now, and the number AFTER the first one is a `NUMPAGES` field:
  "Page 1 of 2" is two fields with a word between them, not one field and a 2
  that stays 2 in a longer document.

- **Consecutive lines on the same stops are a TABLE.** §17.4.38 — "Description
  / Qty / Unit price / Tax / Amount" and the item under it, the payment history
  under that. Two stops at least, which is three columns, because one stop is a
  contents entry with its page number at the measure and a list of those is a
  list. The stops are matched within ten points, since a heading sits over its
  column and a figure against the far side of it, and each column begins where
  the EARLIEST row begins it — measured to the middle, "Receipt number" came
  back one letter per line down a thirty-point strip. The white before the
  table belongs to its first row's paragraphs, and each row stands as far from
  the next as the page stood it.

- **The stops themselves** (§17.3.1.38 `w:tabs`, §17.3.3.30 `w:tab`) and
  **paragraph rules** (§17.3.1.24 `w:pBdr`), which the docx writer could read
  and never write.

### Fixed

- **A line the page SET OUT stands on stops, not on a space.** A gap no word
  space could be has ended a paragraph since 1.28.0, and was then written as a
  space, which closes the two pieces up: "548 Market Street
  walonade@icloud.com's Organization" was one line of an address that has two
  columns. The reader writes a tab and remembers where the piece after it
  begins; a stop is measured from the text area's left edge, not from where a
  column's lines happen to start.

- **A page of labels and figures is read ACROSS.** Such a page breaks a dozen
  lines at the same x, which is what a gutter looks like from the outside and
  nothing like two columns from the inside. Read down them, every amount was
  taken off the line it belongs to and carried to the end of the document —
  "Total excluding tax" on one sheet and "$100.00" on the next — and declared
  as columns, the labels were then indented past the ten-point strip they had
  been given and came back ONE LETTER PER LINE. A column of prose is set flush
  left and comes out ragged right; a column of figures agrees on its right edge
  and on nothing else. Only the first is a page set in columns, and a band no
  ink crosses is not a gutter either unless it separates lines over and over.

- **The margins are measured to INK.** Both invoices open every sheet with a
  single non-breaking space at x=0: taken for the leftmost thing on the page it
  put the left margin at zero and moved every line thirty points left of where
  the page sets them. Blanks are not ink. Pictures ARE, on the far side: one
  short line over a logo 384 points wide had the right margin come in past the
  picture's own edge, and the layout — which may not set a block wider than its
  measure — shrank the logo by an eighth to fit.

- **A rule belongs to the paragraph it separates.** A PDF has no rules, it
  draws lines, and each was anchored to the page at the y it was drawn at while
  the words around it re-set: a receipt came back with a black line struck
  through "Max plan - 5x" and another through "Payment history". The block
  below takes it as a top border, the block above as a bottom one where nothing
  follows closely enough. And a rule TYPED out of hyphens is a line of its own —
  read as prose it joined the sentence over it and the address under it ran on
  from there.

- **A Type 3 glyph is a drawing, in every reading.** §9.6.5 — such a font has
  no program and no face: its glyphs ARE marks, a content stream apiece, and
  re-setting its codes in a substitute draws the letter a second time.
  bug1245391_reduced.pdf sets three Chinese characters as 89×85 bitmaps and
  they came back doubled, the file's light serif under a substitute's heavy
  sans. The invisible run — the OCR layer under a scan — is still kept, because
  nothing paints it.

- **U+0000 in a `/ToUnicode` is a producer saying it does not know**, not a
  claim that the glyph IS the null character (§9.10.3). Stripe declares one for
  every piece of punctuation it sets — the colon of "Kazakhstan VAT:
  86-1696045", the hyphens of an invoice number and a postcode, the parentheses,
  the en dash of a date range — and taken as an answer it stopped the reader
  asking the font program. Where that one says nothing either the mark is
  unrecoverable, and a flowing document has nowhere to put a shape inside a
  line: placed as a floating drawing it landed a word away from the line it
  belongs to. Such marks are dropped where the line around them is readable;
  where the line is ALL drawn glyphs they are its text and they stay.

- **A sheet that holds nothing but its foot still states one.** The last page of
  a receipt is blank but for "Page 2 of 2": asked for four rows of text to
  measure the gap above the foot against, the reader found one, could not
  confirm the foot repeated, and left page one's foot in the body — where it
  came back at the TOP of the second sheet.

- **A property nobody stated is not a property with another value.** The header
  and footer parts are written from raw run properties, and each absent field,
  compared straight against the default, came out as the string "undefined":
  `<w:color w:val="undefined"/>` in the foot of every reconstructed PDF.

- **A picture set in the run keeps no distance from the text.** §20.4.2.8 states
  four; Word reads their absence as zero and LibreOffice supplies its own frame
  spacing, which put an inline logo nine points right of the margin.

### Internals

- The scratch a corpus run leaves behind — `.diff-work-<pid>`, `.scout-<pid>`
  and the LibreOffice cache — is no longer tracked. 318 MB every clone was
  paying for.

## 1.28.0

A release about the reading a caller actually gets.

1.27.0 measured the wrong thing, and the correction comes first. The corpus
harness pinned `pdfLayout: 'positional'` for every PDF, so the whole 400-file
sweep behind that release measured a placed reading — words dropped at the
coordinates the page gave them. Unpinned, 387 of those 400 are read as
DOCUMENTS by default: paragraphs, headings, columns, tables. The path a user
takes had never been measured once. The option is gone (below), and every
number here is taken on the default path.

On that footing: 366 of the 400 come back in the same number of pages as the
file has, and their summed worst-page difference is 6.31. Of the 364 files
comparable in both sweeps it is 5.72 against 7.77 for the 1.27.0 build, and
the count under 0.01 — a page you cannot tell from its source — went 282 to
293. Those two sweeps are not the same measurement, so the honest claim is the
direction and the per-file numbers below, not the total.

What that reading is made of is most of this release: a page is read for its
gutters and its rules, so a page set in columns comes back in columns and a
page ruled into a grid comes back as a table; a running head is a head, a foot
is a foot with its number; a paragraph keeps its indent, its tab stops and a
word the line broke in half; an exponent stands over its letter and a matrix
comes back a matrix. Then the glyphs themselves: a font that cannot say what
its characters are is drawn from its outlines, one that names them after
nothing is drawn by those names, and a font of pictures is read as pictures.

One defect stays open and belongs in the number. Twenty-two files that
paginated alike at 1.27.0 no longer do: the flowing reading now sets a
paragraph with the measure the page gave it, and where a line is wider than
the sheet the wrap costs a line and the page count parts. ShowText-ShadingPattern.pdf
is the plainest case — the picture is right, the pagination is not.

### Removed (breaking)

- `pdfLayout` is no longer part of the public API. A caller holding a
  `Uint8Array` cannot know whether it is a paper or a form, so asking it to
  choose only moved the guess outward; since 1.27.0 the file decides on its
  own and the option was an override nobody needed. Removing it in a minor is
  deliberate while the reader is this young — and it was doing real damage to
  verification, not to callers.

### Added

- **A page ruled into columns comes back as the TABLE it is.** ZapfDingbats.pdf
  rules five hundred entries into groups of glyph, name and code; read as prose
  it came back as one long list. The regions between the gutters are the
  table's columns now and the rows are its rows — a cell is what one row leaves
  in one region, the grid is measured from the page, each cell keeps the
  alignment its own line witnesses, and the row keeps the pitch the page set it
  at. The same page went from four sheets to the two it has.

- **The glyphs of a font that cannot say what its characters are.** A subset
  font may carry no usable `cmap`, or name its glyphs after nothing a reader
  knows. Both are answerable without guessing: the CFF charstrings are a
  program, so they are run (§9.6.4, Type 2 hints, seac, flex and all), the
  `glyf` outlines are read as outlines including composites, and a face nobody
  can address by character is addressed by the names its `post` table gives —
  format 2.0 over the Macintosh standard order. What the file draws is drawn.

- **The CMaps a file NAMES instead of embedding, and one that runs down the
  page.** §9.7.5.2 — the predefined CMaps are a fixed set with fixed meanings;
  a file that names one is not incomplete. Their vertical forms advance the pen
  DOWN the page, with the `W2`/`DW2` metrics that says how far.

- **The gradient a bare `sh` paints, in the colour space it states.** §8.7.4.5
  — a shading painted by the operator rather than through a pattern, function-
  based (type 1) included, in the space the shading dictionary names.

- **The colour an ICC profile states, and the colour a CalRGB states.** §8.6.5.5
  and §8.6.5.7 — an `/ICCBased` stream is decoded through its profile instead
  of being read as whatever `/N` looks like, and a `/CalRGB` runs its gamma and
  matrix into XYZ, adapts onto D65 by Bradford, and comes out sRGB. Three
  renderers disagree with each other on the CalRGB samples and no two agree on
  both pages; the model from the specification matches poppler byte for byte,
  and the measurement is written into the code so the next reader need not take
  it again. calrgb.pdf 0.630 → 0.621.

- **A fax whose every line says which coding it is.** CCITT Group 3 2-D
  (K > 0): each line begins with the bit that says whether it is coded one-
  dimensionally or against the line above.

- **A check box and a text markup the file drew no appearance for.** §12.5.5 —
  an annotation with no `/AP` is still on the page, and a viewer draws it from
  its own type and state.

- **A matrix comes back a matrix.** §22 OfficeMathML — a bracketed block of
  rows and columns is read as a matrix inside a delimiter, not as three lines
  of loose numbers that happen to be near each other.

- **A section that must open on an odd sheet gets one.** ECMA-376 §17.6.22 —
  `w:type="oddPage"`/`"evenPage"` survives the round trip and the blank sheet
  it implies is printed, charged to the section that ENDS. Two files in 1121
  state it and LibreOffice honours it in neither; Word is the authority here
  and this follows the specification.

### Fixed

- **A code means what the font's encoding says it means.** Annex D.2/D.6 — a
  simple font's codes were read as Latin-1 whatever the font said. Standard,
  WinAnsi and MacRoman are tables, `/Differences` amends them by glyph NAME,
  and a symbolic font's built-in encoding wins over all of them. A font of
  pictures — ZapfDingbats — is read as pictures now and drawn from the two Noto
  symbol faces, not as the letters those codes carry in text.

- **A face nobody can address by character is drawn by name.**
  TrueType_without_cmap.pdf 0.006 → 0.002: with no `cmap` and nothing stated,
  a code is a glyph index, and the question "what letter is this" has no
  answer — so it is not asked.

- **A page is read for the columns it actually has.** Not always two and a
  middle, and rarely two and nothing else: the gutters are measured from where
  ink stops, a title is centred against its COLUMN rather than against itself,
  a line with a tab in it does not run on into the next, and nineteen boxes in
  a grid are not a page of prose.

- **A running head is a head and a running foot is a foot.** Repeated bands at
  the top and bottom of every sheet were coming back as body paragraphs, the
  foot's page number with them; a foot may be several lines deep and its
  regions stand where the page put them.

- **A paragraph keeps the indent the page set it with**, the leader that fills
  its line stays a leader instead of a row of spaced dots, a word broken across
  a line comes back together, and an exponent stands over its letter.

- **The regions of a head or foot stand on one line.** Left, centre and right
  are three regions of ONE line — in the sheet writer and in the PDF reader
  both — joined by tabs at centre and right stops, not stacked three deep.

- **Words painted with a gradient come back in its colours**, not in black:
  text filled with a shading pattern takes the colour from the middle of the
  gradient it was painted with.

- **A JBIG2 dictionary that refines builds its shapes again.** §6.5.8.2 — four
  files draw the same four shapes, each stating them a different way, and all
  four came back blank or half-drawn. The out-of-band decision that ends a
  strip is READ after the last instance; a region inside a dictionary shares
  that dictionary's decoder and statistics rather than making its own; and the
  Huffman path builds an aggregate the same way the arithmetic one does. All
  four now at 0.007.

- **A picture the page asked to be seen THROUGH**, a `/Separation` or
  `/DeviceN` IMAGE run through its own tint transform, and a transport filter
  undone on every stream rather than only inside an image.

- **A page keeps its own size, and a document may have several**; a crop box
  cuts the line it crosses, not just the sheet around it.

- **The same line struck four times is one line**, an underline a page STROKES
  is an underline, and one it draws in pieces is too.

- **A letter set in italic is still that letter**, a ligature is two letters
  and says so, and a page whose words are set at an ANGLE is a page being
  drawn rather than a paragraph being read.

- **A paper set in Latin Modern is not set in a grotesque.** The fallback
  reached for a sans face where the document asked for a serif one.

- **`true` is a TrueType tag**, and a font wearing it is readable; the picture
  a Type 3 glyph paints is painted; an array operand may hold names, and one of
  them is a colour.

- **The bare-shading loss is reported where it happens**, not on every file
  that follows it.

## 1.27.0

A release about what the reader SEES.

1.26.0 asked what reaches the `.docx`. This one goes a step back — what Ream
reads off the page at all — and measures it the other way round: the file's own
rendering against Ream's rendering of what it read, worst page of each, over
the four hundred PDFs of the pdf.js suite. That number answers a narrower
question than 1.26.0's and a sharper one: everything downstream is built on it,
and a page the reader never saw cannot be written back by any writer.

Over the 389 files comparable across the work the summed worst-page difference
went 17.64 to 9.12 — 48% less wrong — with 52 files better and not one worse;
the count under 0.01, a page indistinguishable from its source, went 259 to
282, and the count rendering pixel-for-pixel identically 84 to 97.

Most of what follows is a page that came back BLANK, or came back showing
something the file says not to show. Neither is a small error, and neither is
visible in a diff of the words.

One correction to how this is measured, which also qualifies 1.26.0's JBIG2
claim: mutool renders a JBIG2 refinement region as solid black, so a file it
got wrong the same way we did scored as agreement. Those files are rasterised
through poppler now, and the numbers above use the corrected harness on BOTH
sides.

### Added

- **The layers a file turns off stay off.** §8.11 — a file may divide its marks
  into optional-content groups and state, in its own default configuration,
  which of them a viewer shows: a CAD drawing keeps its dimensions on one and
  its hatching on another, a form keeps each language on its own. Reading them
  all is not a smaller loss than reading none, because the hidden layers are
  drawn OVER the visible one — one such page came back with text no viewer
  shows, over colours no viewer shows either. Honoured on `/OC … BDC` marked
  content, on an XObject's own `/OC`, through an `/OCMD`'s four policies, and
  with `/BaseState` deciding the groups the configuration does not name.

- **A tint becomes the colour its transform gives.** §8.6.6.4/§8.6.6.5 — a
  `/Separation` or `/DeviceN` states its colorants, an alternate space, and the
  transform between them; without running that transform a fill has only its
  tint to go on, and a tint of 1 read as a strength of ink is BLACK. Running it
  needs a function that can be CALLED, so §7.10 is here in full: sampled tables
  (multilinear, over any number of inputs), exponential, stitching, and the
  type-4 PostScript calculator — a program in braces run on a stack, which is
  the one kind that cannot be read off a dictionary at all. A shading defined by
  one is sampled through it now too, instead of being dropped.

- **A stencil mask is painted in the page's own colour.** §8.9.6.2 — one bit per
  pixel saying WHERE to paint, the colour being whatever the non-stroking colour
  was at the `Do`. It was dropped entirely. It comes back as RGBA — that colour
  throughout, opaque where the stencil paints and clear where it does not —
  which is what the mask means and what every format downstream can show.

- **An image written into the content stream is read.** §8.9.7 — an inline image
  names no resource: it IS the resource, between `BI` and `EI`, and was skipped
  over. Its data is binary and may hold the bytes `EI` itself, so its end is
  MEASURED where the dictionary says how much there is — an unfiltered image is
  exactly `ceil(W·BPC·comps/8)·H` bytes — and searched for only where a filter
  makes the length unknowable. Its abbreviated keys and filter names (Table 93)
  decode down the same path once wrapped as a stream.

- **The built-in metrics of the 14 standard fonts.** §9.6.2.2 — they need be
  neither embedded nor given a `/Widths` array, "because a conforming reader
  shall have built-in font metrics for them", and without them every advance in
  such a file is a guess. "Chapter 1 " in 12pt Helvetica is 56pt of type; a flat
  half-em made it 70.5, and with it the line's width, the gaps between its runs,
  its alignment and the column it was assigned to.

- **The CIE spaces a file states its colours in.** §8.6.5.6 `CalGray` — one
  number through one gamma against a stated white, which is unambiguous, and
  read as a device grey a page of swatches was 0.258 wrong where it is now
  0.044. §8.6.5.8 `Lab` — the one CIE space with no argument about the way out;
  a page painting two grids of blue swatches through an `Indexed` palette whose
  base is one came back entirely blank. (`CalRGB` is deliberately still read as
  a device space: no two renderers agree on the chromatic adaptation at the end
  of its transform, and guessing made some pages worse.)

- **An annotation with no appearance stream still marks the page.** §12.5.5 — a
  viewer draws one from the annotation's own properties where the file supplies
  no `/AP`. Ink, Line, Square, Circle, Polygon and PolyLine are drawn; a text
  field's `/V` is set in the `/DA` it names against the AcroForm's `/DR`; and a
  Highlight, Underline, StrikeOut or Squiggly marks the words its `QuadPoints`
  cover, cut at the quad's edges by proportion of the advance rather than
  applied to the whole line.

- **A rule drawn under words is those words' underline.** Nothing in the format
  says a run is underlined: the file draws a thin filled rectangle beneath the
  words and the reader is expected to see a line. Lifted as artwork it is
  anchored where it was drawn, which is right until the text re-sets and then it
  is a dash floating between two lines. Recognised, it goes on the RUN and
  travels with the words. The signature is narrow on purpose — a table rule and
  an underline are the same shape, and only their placement tells them apart.

- **The file decides whether it is a document or a page.** A conversion cannot
  have both: words that move cannot agree with rules that do not, so anchored
  artwork over reflowed text puts every label on the wrong box. A form or a
  drawing is mostly MARKS — one form sets 28 numbered rows in 355 ruled boxes —
  and a paper is mostly LINES with a rule or two between them, so the marks are
  counted against the baselines on the MEDIAN page. The reader records which
  reading it took and why, and `pdfLayout: 'flow' | 'positional'` still
  overrides it outright.

- **A flowing reading keeps the margins, the weight, the placement and the
  spacing.** The measure its author set, taken from the leftmost glyph of the
  median page rather than invented; the weight the `/FontDescriptor` states, or
  the name where it states none; the alignment its position across the measure
  witnesses; and the space that OPENED a paragraph, less the line it would have
  taken anyway. Before this a converted paper ran edge to edge, in one weight,
  flush left, with every paragraph running into the next.

### Fixed

- **The package is a document XML can carry.** XML 1.0 §2.2 — everything below
  U+0020 except tab, newline and return is forbidden and there is no escape for
  them. They arrived from the PDF reader, and one of them lost the whole
  conversion: LibreOffice answered "source file could not be loaded" and Word
  refused it too. Found by converting the first file to hand and opening it,
  which is what a user does and what no corpus score measures.

- **The crop box cuts the marks away, not just the sheet.** §14.11.2 — it is the
  region "to which the contents of the page shall be clipped". The page was
  being SIZED by it and the marks outside it lifted all the same, which is worse
  than ignoring it: a book carrying a printer's slug in the 42 points the crop
  cuts off the top had it stand at the head of the page and push the sheet
  taller to hold it.

- **A picture the matrix turns, and the clip that cuts it.** §8.9.5 — a picture
  is placed by the CTM and the CTM may TURN it; taking only the column lengths
  threw the turn away and set the picture square at the origin of its own space.
  §8.5.4 — and a clip is stated in the page's coordinates while the picture may
  be turned within them, so intersecting the two boxes as they stand crops along
  the wrong axes. Carried back through the placement matrix the clip lands in
  the unit square the image is drawn into, where a crop is what `a:srcRect`
  means: the fraction off each of the picture's OWN edges.

- **A shading stitched out of shadings keeps their own steps.** §7.10.4 — a
  stitching function's subfunctions were reduced to their first and last colour,
  which is right for a plain ramp and wrong for anything else. A subfunction may
  be a stitch itself, and a `/Bounds` that leaves the fade between two colours
  zero wide is a hard EDGE; kept only at its ends, twelve such pairs came back
  as twelve smooth fades instead of twenty-four flat bands.

- **A code with no character does not fall back to a control.** §9.4.3 shows
  GLYPHS. Where a simple font states neither a `/ToUnicode` nor glyph names,
  Latin-1 is the only guess there is — a good one for a text font and a bad one
  below U+0020, where a code lands on a C0 control by accident and the
  substitute face draws a notdef box for it. One paper was carrying 47,084 of
  them into its text; with them gone its word count is 3131 against 3107, the
  difference being "words" that were nothing else.

- **A font that says nothing about its characters says so.** §9.10.2 — a
  composite font may state no `/ToUnicode` and embed a program whose `cmap` is
  missing or unreadable; its codes are glyph indices with no way back to text.
  Decoded to the empty string, every run in it was dropped where it stood and
  the page came back BLANK with nothing said about it, which is the one loss
  this reader must never take in silence.

- **`/BlackIs1`, and an Indexed image's `/Decode`.** §7.4.6 — the fax decoder
  codes a black run as 1 bits, but what the FILTER hands on is the flag's
  business; a sheet carrying the same picture twice, once encoded each way, had
  the second come back inverted. §8.9.5.2 — and an Indexed image's decode maps
  to INDEX values, not to 0..1, so two grids drawn from one palette through
  opposite decodes came back identical instead of mirrored.

- **ForceBold is a hinting flag, and zero is not a weight.** §9.8.2 — the flag
  says whether the rasteriser should thicken the stems at very small sizes, not
  that the face is a bold cut, and where the descriptor states a weight that
  weight is the answer. §9.8.1 gives the weight as one of 100…900, so a producer
  writing anything else has written a placeholder rather than a weight.

- **JBIG2: one symbol takes no bits to name, and MMR planes share a stream.**
  §6.4.5 Table 34 — `SBSYMCODELEN` is `ceil(log2(SBNUMSYMS))`, which is zero for
  a dictionary of one, and reading a bit that is not there desynchronised the
  whole text region. Annex C.5 — a grey-scale image's bitplanes are coded into
  ONE MMR stream, separated by EOFB and byte alignment; decoding each from the
  start of the data recovered one plane of ten.

- **A page background is not clutter, and a headerless file is still a PDF.** A
  filled rectangle covering the sheet was discarded as decoration by an area cap
  that predates the placed reading, so a page with a coloured ground came back
  white. And a file whose `%PDF-` header a producer dropped is still recognisable
  by its `startxref` … `%%EOF`, and was being refused outright.

## 1.26.0

A release about what a converted PDF actually looks like when you open it.

1.25.0 taught the reader the page. This one asks the next question — what
reaches the `.docx` — and the answer, on a corpus of four hundred real PDFs
measured end to end (the file's own rendering against the file through Ream,
through LibreOffice, back to pixels), was: not much. A page of placed artwork
came back as a column of drawings stacked in document order; a page a browser
printed came back a black rectangle; a paper written in LaTeX came back with
its layout right to the point and every word on it rubble; a scanned page came
back empty.

Over the 389 files comparable across the work, the summed worst-page difference
went 53.28 to 39.13 — 27% less wrong — and the count of files under 0.01, a
converted page nobody would need to open, went 114 to 224.

### Added

- **A drawing that states where it goes is placed there.** §20.4.2.3 — the docx
  writer emitted `wp:inline` for everything and said so in its own comment. The
  model has carried the anchor since the reader learned to read one, and the
  PDF reconstruction fills it in for every line and rule it lifts off a page;
  all of it was thrown away, so a converted page came back as a column of
  drawings in document order. Now `wp:anchor` with the position, the wrap, the
  stand-off, `behindDoc` and the z-order it names. Consecutive placed drawings
  ride ONE carrier paragraph — a floating drawing is placed by its anchor and
  not by where its paragraph lands, so a paragraph each is a paragraph of FLOW
  each: a one-page form of 355 placed rules ran to sixteen pages of empty lines
  with the artwork anchored to them, and now comes back as the form.

- **JBIG2 (ISO/IEC 14492), the coding a scanner stores a page of text in.**
  `/JBIG2Decode` passed through unread, so such a page came back not degraded
  but absent — a quarter of the pdf.js corpus scored a flat 1.000 against its
  own rendering. Implemented: the MQ arithmetic decoder (§E.3); generic regions
  (§6.2, templates 0–3 with their adaptive pixels, TPGDON, and MMR through the
  fax decoder); refinement regions (§6.3, both templates, TPGRON); the symbol
  dictionary and text region (§6.5, §6.4) — the point of the format, a
  dictionary of the glyph shapes on the page plus a list of where each one
  goes; pattern dictionaries and halftone regions (§6.7, §6.6, Gray-coded
  bitplanes); the Huffman path (Annex B, all fifteen standard tables, custom
  table segments, and the run-coded symbol IDs); and page composition (§7.4).
  83 of the suite's 96 files now come back right.

- **A font that names its glyphs is read by those names.** §9.6.6.1 — a simple
  font that ships no `/ToUnicode` still says what its codes are, in
  `/Encoding /Differences`. A PDF from TeX is nothing but this, and read as
  Latin-1 a paper's title came back as "!48 SUPPORT" where it reads "LaTeX
  support". The table is the practical part of the Adobe Glyph List, with the
  variant suffixes, the underscore-joined ligatures and the `uniXXXX` forms.

### Fixed

- **Colour in a named space is read as colour.** §8.6.8 — the interpreter had
  no case for `cs` at all, and `sc` with numbers did nothing whatsoever, so the
  fill kept whatever colour was standing, which at the top of a page is black.
  Every PDF a browser prints states its colour this way: one such page, white
  with a screenshot on it, came back a black rectangle. The space now resolves
  from the page's resources, and where it could not be read the operand COUNT
  decides — three numbers are RGB and four are CMYK on every device space there
  is. One number is left alone unless the space said what it means, since it is
  grey in a device space and the strength of a colorant in a Separation.

- **The package carries no picture the format cannot show.** §15.2.14 admits no
  JPEG 2000 image part, and no consumer of a `.docx` displays one; six of them
  went into one file and came back blank in Word and LibreOffice alike. They
  are dropped, and the loss says which picture and why instead of "image bytes
  missing".

- **A turned drawing reserves the area it actually reaches.** §20.4.2.3 —
  `wp:extent` is the shape's unrotated size and the turn's overhang belongs in
  `wp:effectExtent`, which was four zeroes for every drawing.

## 1.25.1

Word refused the documents Ream writes, saying only that it "experienced an
error trying to open the file". LibreOffice opened the same files, which is how
this went unseen: two values written where the schema admits no such value, and
Word neither ignores the attribute nor rounds it.

### Fixed

- **A measurement is written only where there is one.** A property computed
  rather than read can arrive `NaN`, and `NaN` is not a value
  ST_SignedTwipsMeasure admits — but `p.indentLeft !== DEFAULT.indentLeft` is
  true of it, so it went out as `w:left="NaN"`, with `w:jc w:val="undefined"`
  beside it. One reconstructed form carried 355 of each. This was not confined
  to the PDF path: half of a sixty-document `.docx` round-trip sample carried
  them too. A paragraph that cannot say how it is indented now says nothing and
  inherits, which is what an absent attribute means (§17.3.1.12).

- **A path is stated in whole units, however finely it was measured.**
  §20.1.10.16 — ST_Coordinate is a long, and a path lifted off a PDF is in
  points and lands between them: 1777 fractional coordinates on the same form.
  A path space is arbitrary — `a:path w`/`h` declare the coordinate system the
  shape's extent is mapped onto — so the path is restated in a space fine
  enough to land on whole units rather than rounded where it stands. A path
  already on whole units is written exactly as it was.

- **The loss a PDF reports says what is true of it.** It still claimed clipping
  paths are not reconstructed; they have been since 1.25.0. Only the bare `sh`
  shadings are not.

## 1.25.0

A release about reading PDF, and about a sixth thing to write.

Ream has read PDF since 1.18.0, but it read a PDF the way it reads a report:
words in order, and whatever the structure tree names. A form is not that
document. A drawing is not that document. Their rules, boxes, tints and
hatchings are placed absolutely, and a label an inch from the box it labels
says nothing at all. So the reader learned the page — the clipping, the
patterns, the alpha, the Type 3 glyphs that are drawings rather than letters,
the appearance an annotation carries, the way up the page is shown — and gained
a placed reading (`pdfLayout: 'positional'`) that stands every line where its
glyphs stand.

Measured against each file's own rendering across the nine comparable files of
the pdf.js corpus, the summed difference went 0.794 to 0.036. The three
documents that had the most wrong with them carry most of it:
`22060_A1_01_Plans.pdf` 0.353 to 0.008, `160F-2019.pdf` 0.207 to 0.001,
`Brotli-Prototype-FileA.pdf` 0.155 to 0.005.

The sixth writer is GitHub-Flavored Markdown — the narrowest medium Ream
writes, and so mostly a set of decisions about what a document still is once
its geometry is gone.

### Added

- **Markdown output — `convert('md')`.** A flow medium like HTML: no
  pagination, no layout engine, no fonts, zero I/O. Kept: headings from the
  outline level (falling back to a `Heading N` style id), bold, italic,
  strikethrough, ordered and bullet lists with the numbers the source states
  and CommonMark's nesting, GFM pipe tables with per-column alignment,
  hyperlinks through the same scheme allowlist the HTML writer uses, pictures,
  footnotes and endnotes as GFM footnotes, review comments as footnotes
  attributed to their author, bookmarks as inline anchors, and the text inside
  shapes. Underline and super/subscript survive as the inline html GFM parses.
  List markers are demounted — the readers materialize `1.` and `•` as leading
  runs, and those are dropped and the list rebuilt as markup. Everything
  markdown cannot say is reported rather than dropped in silence, and
  deduplicated, so two hundred centred paragraphs are one line in the report.
  Pictures inline as `data:` URIs by default; `{ images: 'link' }` names them
  under `./media/` for a caller that writes the bytes itself, `'drop'` omits
  them. Measured on 964 real documents across docx, xlsx, pptx and legacy
  `.doc`, every one parses back with a real GFM parser into the structures
  intended — 515 tables, 96 lists, 107 headings, 28 footnote references against
  exactly 28 definitions, and not one accidental code block.

- **A deck's slide boundaries can stay.** `{ pageBreaks: 'rule' }` writes the
  `---` thematic break where the `.pptx` and `.ppt` readers mark a slide, which
  is the only structure a deck has. Opt-in, because the same property means
  something else in a paginated document.

- **A workbook says which sheet each table came from.** Markdown has no pages
  to tell one sheet from the next by, so each opens with a heading carrying its
  tab name; `{ sheetNames: false }` gives the bare tables back.

- **A PDF can be read as a page, not only as a document.**
  `Ream.parse(bytes, { pdfLayout: 'positional' })` — every line stands where
  its glyphs stand, beside the artwork, with no reading order, no paragraphs
  and no tables. Use it for re-rendering a page; the default reflowable reading
  is unchanged.

- **A page's own artwork comes back with its words.** §8.5.4 clipping paths
  (`W` / `W*`), applied to paths and pictures alike; §8.7.3 tiling patterns,
  drawn as a picture where they fill a shape and read as a tint where they fill
  type, at the density the tile actually covers its cell; §11.6.4.4 `/ca` and
  the `gs` operator, so a band meant to be read through no longer erases the
  plan beneath it; §9.6.5 Type 3 glyphs, which are content streams and are now
  drawn as the artwork they are; §12.5.5 annotation appearance streams, so a
  form field draws itself; §14.11.1 `/Rotate`, so a page is read the way up it
  is shown; and §9.3.6 `Tr`, so stroked type carries its outline and the
  invisible modes an OCR layer uses are marked rather than painted.

- **A page is re-set in the faces the file carries.** §9.9 — an embedded font
  program is lifted out and handed to the output, so a rebuilt page is set in
  the type it was set in rather than a substitute.

- **The face a run was shown in comes back with it.** §9.8.1 — weight and slant
  from the `/FontDescriptor`, falling back to the name only for a standard-14
  font, which carries no descriptor to believe.

- **A stream filter the reader does not carry can be handed to it.**
  `Ream.parse(bytes, { filters })` takes a decoder per filter name (§7.4).
  Absent or throwing, the filter is reported unreadable BY NAME rather than
  producing an empty document in silence.

### Fixed

- **A simple font reads its codes one byte at a time.** §9.6 — only a composite
  Type0 font takes its code width from a CMap; the `codespacerange` of a
  `/ToUnicode` belongs to that CMap's own convention and says nothing about the
  font, and Distiller writes `<0000> <FFFF>` there whatever the font is. Read
  two bytes at a time, an Arial subset's strings came apart into pairs:
  "rémunérations brutes" arrived as "isr", and a whole certificate as rubble.
  Half the characters vanished rather than turning into wrong ones, which is
  why it survived so long — the output looked like a bad font, and nothing in
  the loss report said the text was never read.

- **A composite font with no `/ToUnicode` says what its glyphs are anyway.**
  §9.10.2 — with `Identity-H` a code IS a glyph index, and the embedded
  program's own `cmap` maps back. Read as nothing, every run in such a font
  decoded to the empty string and was dropped where it stood.

- **A table states its properties even when it has none.** §17.4 declares
  `w:tblPr` `minOccurs="1"`. We wrote it only when something went inside, and
  Word refuses to open such a file with no indication of what it objected to.
  It went unseen because a table read from a real document always carries
  something — one reconstructed from a PDF's glyph positions carries nothing,
  so `Ream.parse(pdf).convert('docx')` was producing the document Word turned
  away.

- **A reconstructed page ends where the source page did.** Placed, every mark
  is anchored to "the page", so with nothing between them all twenty-five pages
  of a source stacked onto the first.

- **A picture's own words paint with the picture, not with the page.** §19.3.1
  — a slide states the order its shapes paint in, and a picture's caption
  belongs to the drawing, over the shapes it draws under them. Sent to the
  page's text pass it was painted before every picture on the slide, so
  thirteen buttons each covered their own caption with their own face.

- **A run says where it ends, and a page says where it starts.** The reader
  guessed a run's width at half an em a character, which is what tells a word
  space from a table column; a `/MediaBox` that does not start at the origin
  moves every mark on the page. Both are read now, along with the `TJ` nudge
  that says where the next piece goes, the pen width the page states through
  the CTM, and a mark set above the line, which is a footnote reference and not
  part of the words it follows.

- **A run set down on the one before it was placed, not flowed.** The placed
  reading cut a baseline where a gap opened; the same argument runs the other
  way, and a run that starts before the one before it ended was stamped ON it.
  Flowed end to end, a word stamped three times came out half again as wide as
  the page sets it.

- **Arabic comes back the way round it was written.** A show operator paints
  left to right whatever the script, so the string a PDF holds for Arabic is in
  visual order — passed through and reversed again by the layout, every line
  came out mirrored.

- **White paint is invisible only over white.** A white mark over something
  already painted is what hides it, strokes included; over bare paper it is
  nothing. Both were being treated the same way.

- **A rebuilt table takes its columns from the page, and its text its size.**
  A heuristic line kept what it said and not how it looked, so every line came
  back at the 11pt default in black — placed, that is not a wrong shade but a
  wrong shape, and 7pt footnotes drawn at eleven climbed over each other.

- **A shape that turns turns its words with it**, unless it is mirrored, where
  the words stay level.

- **A page that runs past the reader's guard says so** rather than returning a
  truncated one in silence, and a filter nothing here can undo is reported by
  name.

- **Markdown's own five.** A delimiter that cannot flank is not a delimiter
  (CommonMark §6.2), so where no `**` can open or close, the `<strong>` /
  `<em>` / `<del>` GFM parses says the same thing and answers to no neighbour;
  a cell states its own padding and does not carry Word's spaces; a table draws
  what it holds, not the blank leading row a print range was cut with; an empty
  paragraph neither opens a bullet nor closes the list it stands in; and a hard
  break at the end of a block is dropped rather than left as a backslash.

## 1.24.0

A release about the diagrams. A SmartArt graphic keeps its own description —
the nodes, the layout that arranges them, the colours, the text style — beside
a drawing PowerPoint caches for readers that cannot run the layout. Ream read
the cache and dropped the rest, so a diagram saved without one was a hole in
the slide. The layout engine is now built: eleven algorithms, the colour and
style parts, and the text measurement that sizes a box to what it holds.

Measured against LibreOffice over the 2226 documents comparable both before and
after, the eleven corpora summed to 37.867 and now sum to 27.309. The pptx
regression corpus, which is where the diagrams are, went 14.688 to 6.324.

The rest is the gallery of preset shapes, WordArt's warps, and more of the
legacy work 1.23.0 began — including two metafile fixes every format shares.

### Added

- **A SmartArt diagram is laid out from its own parts.** `dgm:dataModel`,
  `dgm:layoutDef`, `dgm:colorsDef` and `dgm:styleDef` describe the graphic; a
  file that cached no drawing, or cached one a reader should not trust, used to
  render as nothing. Implemented: the `lin`, `composite`, `cycle`, `hierChild`
  and `hierRoot`, `snake`, `tx`, `sp` and `conn` algorithms, the `forEach` and
  `choose`/`if` axis walks the layouts are written in, the constraint solver
  that sizes and spaces the boxes, and the `presOf` paths that decide which of
  the model's points a shape shows. The colour list paints the boxes and their
  outlines, the style part their effects, and every run takes the point size
  its own level asks for.

- **The same diagrams in a `.docx`.** A Word document reaches its parts by the
  same relationships, and now lays them out the same way.

- **WordArt is bent through the curve its shape names.** §20.1.9.10
  `a:prstTxWarp` — thirty envelope presets and the two rings, each glyph placed
  on its own along the curve and stretched onto the shape's box.

- **Twelve more preset geometries**, the last of the gallery page that used to
  come out as plain rectangles, `halfFrame` and `bevel` among them.

- **Windows bitmaps.** BMP and the headerless DIB an Escher picture store keeps,
  in every depth from one bit to thirty-two, `BI_RLE4`/`BI_RLE8` and
  `BI_BITFIELDS` included — and the pattern fills that are made of them.

- **An EMF draws its pie, chord and arc records**, and honours the clip region
  a file states.

- **A `.ppt` draws the date, footer and slide number its deck states**
  (§2.4.15 `RT_HeadersFooters`), and keeps the space §2.9.32 sets around each
  paragraph.

- **A picture shows the part of itself the shape crops to, and drops the colour
  it is drawn without.** §2.3.23 — `cropFromTop`/`Bottom`/`Left`/`Right` cut the
  source down before it is fitted, and `pictureTransparent` names a colour that
  is not part of the drawing at all, which is how clip art older than the alpha
  channel states its ground. Neither was read: a globe that is a ninth of its
  own file's width came out as a white square with a speck in it, and a
  satellite stored on a red field came out as a red block.

- **A cell whose text is turned a quarter is drawn turned**, and a picture is
  clipped to the geometry it names for itself.

- **A slide's ActiveX controls are drawn** from the picture they cache, and
  text set to shrink is measured and shrunk to fit.

- **A drawing wider than its column band carries on across the next ones**,
  which is how a spreadsheet prints a picture that spans more than one page of
  columns.

### Fixed

- **A metafile keeps its lines thin, its figures whole, and its last blit
  blank.** Three faults in the EMF player, each of which every format shares. A
  blit with no source bitmap is the brush over a rectangle, but only for the
  raster operations that state a colour without reading the source or the
  destination — a picture ending in the plain `DSTCOPY` no-operation was
  painted white. A pen states its width in logical units, so the world
  transform scales it: a writer that shrinks the world by sixteen and asks for
  a sixteen-wide pen means one device unit, and at face value it drew every
  rule four points thick. And a `…To` record appended to an open figure was
  moving to the current point again, splitting one figure into three, which the
  even-odd rule then carved a wedge out of.

- **A WMF whose window runs upward is drawn the right way up.** §2.3.5.12 — a
  negative window extent turns that axis round, so the origin names the far
  corner. Read as the near one, a picture was laid out a full height above its
  box and hung off the top of the slide.

- **A `.ppt` paragraph keeps the style its own run states.** A
  StyleTextPropAtom's paragraph run counts CHARACTERS, not paragraphs, and one
  run routinely covers a whole placeholder. Read as one run per paragraph,
  every paragraph after the first fell through to the master's style — a body
  set flush left came out flush right because its master says so. The same
  exception's `leftMargin` and `indent` went unread, so no bullet ever hung.

- **A text box drawn on a slide is styled as one.** §2.13.33's text types skip
  3 — `other` is 4, not 3 — so a plain text box was taken for a body variant
  and inherited the outline's size, margins and spacing. The style it should
  take is stated once for the whole deck, in the document's own text info, and
  was never read at all.

- **A slide paints in the order its own shape tree gives**, which is what
  decides overlap; a pie labels its slices with what the chart asks to show;
  and a texture's grid of copies is centred on its shape.

- **A shadow falls under the picture its shape is filled with**, builds back up
  to the transparency a blur asks for, and keeps that alpha inside a picture
  too. A gradient stop away from the edge holds its colour there.

- **A run filled with a gradient takes its colour from one**, not from black; a
  gradient with no stops takes the gallery style's colours; a blip fill naming
  no mode papers the shape; and a shape-path gradient sweeps the way the shape
  runs.

- **A pattern fill that names no colour is the Automatic pair**, black on
  white, which §18.8.19 says an unstated pair means.

## 1.23.0

A release about the formats that came before the XML ones. `.ppt` and `.xls`
were read — every feature the specs list had been implemented — but no one had
ever compared one to a picture. Measured against LibreOffice, the twelve legacy
decks summed to 2.831 and the twelve legacy workbooks to 3.084; they now sum to
1.362 and 0.631. The deck that sat at a flat 1.000 sits at 0.076, and the one
whose slides overflowed onto eleven pages more than the reference prints now
paginates 30 for 30.

Two of the fixes are in the metafile reader, which every format shares.

### Added

- **A slide is drawn on the background it states.** A `.ppt` states its
  background as a shape like any other, marked `fBackground`: a solid colour, a
  shade, or a picture named by `fillBlip` — which is not the `pib` a picture
  SHAPE uses, and was the reason a photographic background read as nothing at
  all. A slide whose flags say `fMasterBackground` takes its master's, which is
  the only time the master's is consulted and the only version that is not a
  stale copy.

- **The decoration a master draws on the slides that follow it** — the rules,
  the logo, the footer band §2.4.24 `fMasterObjects` puts beneath what a slide
  draws itself. Its placeholders stay behind: they are prototypes, and drawn,
  every slide in a deck would carry "Click to edit Master title style".

- **A grouped shape lands where its group puts it.** Its rectangle is a
  ChildAnchor in the GROUP's coordinate space, resolved through the group's
  own FSPGR and client anchor. A `.ppt` table IS a group of cell rectangles, so
  this is what makes a table a table; the same correction lands in `.xls`,
  where forty of one sheet's forty-one shapes were grouped.

- **A picture fill, stretched or tiled**, including a blip carried INLINE as
  the property's own complex data — a deck with no picture stream at all, each
  table cell holding its own.

- **A metafile inside an Escher blip is unpacked** rather than walked past. A
  raster is its own bytes; a metafile sits behind an OfficeArtMetafileHeader
  and is deflated, so the signature scan missed every EMF and WMF in every
  `.ppt` and `.xls` there is. One slide whose whole content was one of them
  drew its shape's fill colour instead — a blue rectangle over a diagram.

- **A deck is set in the typefaces it names.** A run names its font by an index
  into the deck's font collection, which nothing read, so every `.ppt` rendered
  in whatever face the caller happened to hold. A substitute measures nothing
  like the Times a deck asks for, and one deck's body text ran off the bottom
  of every slide.

- **Bullets.** Stated as a character, almost always one from a symbol font, and
  translated out of it — untranslated, the circle every deck bullets with is
  the letter `l`. The paragraph decides whether it is bulleted and the master
  decides with what; where neither states the flag, a stated character is
  itself the statement, which is how a master names its outline levels.

- **WordArt is drawn as the word it is** — its text, size and face are shape
  properties, not a text box, and unread the shape was a coloured rectangle.
  The letters do not get their effects: no texture through the glyphs, no
  stretch to the frame.

- **A tiled picture repeats at the size the file asks for**: MS-ODRAW
  `fillWidth` / `fillHeight` in a `.ppt`, `a:tile @sx @sy` in DrawingML. Both
  default to the picture's own size, so a file that states neither renders
  exactly as before.

### Fixed

- **A slide's title and body come from where PowerPoint keeps them.** Not from
  the shape that draws them — from the document's own slide list, with the
  placeholder holding an OutlineTextRefAtom naming which text is its. Read the
  other way, a deck came out as one un-anchored heap of lines in the top-left
  corner, with the rectangles the file states going unused. The size was
  missing for the same reason: a run states none, because the master states it
  once per text type and indent level.

- **Text takes the colour the scheme names for it.** Half of what a themed deck
  states is a slot in its colour scheme, not an sRGB, and only the sRGB spelling
  was read — so a white-on-blue deck came out black on white. A master's slot
  resolves against the SLIDE's scheme, and a master lends its colour only to
  the text type that states it.

- **A `.xls` cell's fill is read from the bytes that hold it.** The pattern is
  the top six bits of the four bytes at offset 14 and the colours are the word
  at 18; both were read sixteen bits low, so every fill in every legacy
  workbook came back as black on black. The palette compounded it by returning
  eight hex digits where the style model holds six: silver reached the page as
  pink, and a red font as yellow.

- **A sheet's drawings are placed on the sheet's own grid.** They anchor to
  cells, and were sized against a made-up 48pt column and never positioned at
  all — on a sheet of 6.75pt columns each shape came out seven times too wide,
  and one engineering drawing flowed down eleven blank pages.

- **An object a WMF creates and the reader does not model still takes a handle
  slot.** A palette, a region, the two pattern brushes were passed over
  silently, so everything created after one landed a slot low and every
  selection picked its predecessor: a contour chart drew all 736 of its lines
  in the black pen its ten coloured ones had displaced.

- **A WMF that moves its window origin is read in one frame.** The origin names
  the frame the records AFTER it are drawn in, and a file may move it as often
  as it likes; the last one was applied to everything, so a drawing made under
  an earlier origin came out displaced by the difference. One slide's metafile
  moves its origin six times.

- **A CJK workbook measures its columns by a half-width digit.** The table of
  faces a column's width unit is taken from held only Latin ones, so every CJK
  file fell back to Excel's 7px where the digit is 8: a twelve-point PMingLiU
  workbook came out on forty-nine pages against the reference's seventy-eight.

- **A freeform's path, and a fill the shape says it does not use.** The vertex
  and segment arrays state their length without the six-byte header they carry,
  so a curve of twenty-one points read as a single line; and a shape states a
  fill colour whether or not it is filled, which §2.3.7.43's booleans decide.

## 1.22.0

A release about presentations. A deck was read but barely drawn: its slides
came out as the text on them, over white, with the design the deck states once
and every slide relies on left in the master. Measured against LibreOffice over
473 real decks, the pixel distance summed to 74.7 with 33 files rendering
almost nothing recognisable; it now sums to 22.1 with one, and 409 of the 472
comparable decks sit within a tenth of the reference.

### Added

- **A deck's own decoration reaches every slide.** The rules, bands, logos and
  panels a master and its layouts carry are drawn — under the slide's own
  content, where §19.3.1 puts them — and a slide or a layout that asks for
  none (`@showMasterSp`) gets none. The background comes with them: a solid
  fill, a theme reference (`p:bgRef` into the theme's background fill styles),
  a gradient or a picture, and a shape marked `useBgFill` is painted with the
  piece of it that lies under the shape.

- **A slide table stands where it is put and wears its style.** A slide table
  states almost nothing about how it looks: its `a:tblPr` names a style by GUID
  in `tableStyles.xml` and switches on the parts of it that apply — a header
  row, banded rows, a first column. Those are read and composed in the spec's
  order, with the cell's own `a:tcPr` over them: its fill, its `a:noFill`, its
  four rules and the row heights it asks for.

- **A slide is written in the style its deck states.** The presentation's
  `p:defaultTextStyle`, the master's three text families and each prototype's
  own list carry a slide's type: its sizes, its colours, its alignment and
  anchor, its bullets (character, colour and size, read out of the symbol face
  that states them) and `cap="all"`. A slide's own runs state only where they
  differ — including where they turn something OFF.

- **An embedded object shows the picture it keeps.** A `p:oleObj` is another
  document on a slide, and what the slide shows of it is the snapshot beside
  it: the modern spelling as a `p:pic`, the legacy one through the slide's VML
  drawing. A deck whose eighth slide is one embedded presentation is no longer
  a blank page.

- **A picture is painted the way the file recolours it.** `a:duotone` (through
  a luminosity soft mask, so a JPEG is never decoded), `a:clrChange` (one
  colour replaced or knocked out), `a:alphaModFix` (how opaque the picture is
  drawn) and `a:blipFill` on a chart's own frame, tiled at its natural size or
  stretched over it.

- **A gradient that fades out fades out.** Its stops' transparency is read as
  transparency, and in PDF the sweep is painted through a luminosity mask built
  from the same geometry — a shading carries no alpha of its own.

- **Twenty-five more preset shapes**, including the arrows, callouts, brackets
  and the flowchart family that slides are built from, plus the symbol fonts
  (Wingdings, Webdings, Symbol) whose letters are not letters.

### Fixed

- **Thirteen decks would not open at all.** A package was sniffed by scanning
  its bytes for a part name, and a deck that merely mentions `xl/workbook.xml`
  somewhere in a compressed stream was read as a workbook. The ZIP's own
  directory is asked instead.

- **A deck says for itself what `bg1` and `tx1` mean.** §19.3.1.6 `p:clrMap`
  maps the four background/text slots onto theme colours, and a layout or a
  slide may override it. Ignored, every deck whose master swaps light and dark
  came out inverted — dark text on dark paper.

- **The hue a theme multiplies.** §20.1.2.3.14 `a:hueMod` was not read at all,
  so the Ion theme's backdrop — one dark teal and a 108% hue — stayed teal
  where both references draw deep blue.

- **What stands behind the content paints before it.** The page paints by kind,
  every image and then every shape, so a slide's white backdrop landed on top
  of the photograph it stands on and a layout's card buried the picture the
  slide put on it. What a page puts behind now paints first, in its own order,
  and its text is set with the same emitter as the page's own — 112 documents
  in the Word corpus draw closer for that alone, the watermarks and header
  drawings most of all.

- **A text box applies the paragraph's indent**, which the page, the band and a
  table cell each already did. Slides' bullets stood in the margin with their
  text against them.

- **A SmartArt drawing is found where PowerPoint names it**, and each diagram
  on a slide gets its own: a deck with four of them drew the first one four
  times.

- **A picture fill's `a:fillRect` says where the picture goes**, not how far to
  zoom it, and a shape turned by `a:xfrm@rot` is turned.

## 1.21.0

### Added

- **A protected document is answerable for from outside.** 1.20.0 opens one
  with its password but kept the two things a caller needs to ask around it
  inside: `isEncryptedPackage(bytes)` says a file wants a password BEFORE the
  parse throws — so an interface can put up the prompt instead of an error —
  and `WrongPasswordError`, thrown all along, is now a class to catch by type
  rather than an `err.name` string to match. Both are on the package.

## 1.20.0

### Added

- **A password-protected document opens with its password.** An encrypted
  `.docx`/`.xlsx` is not a zip at all — ECMA-376 §2.3 puts the whole OPC
  package in the `EncryptedPackage` stream of an OLE container — so every
  reader declined it and the caller was told to re-save without a password.
  Pass the password to `Ream.parse` and it opens: both MS-OFFCRYPTO schemes
  are read, the standard one (AES-ECB under a key spun from 50 000 SHA-1
  rounds, Office 2007 and LibreOffice) and the agile one (an XML descriptor
  naming its own hash and cipher, the package cut into 4096-byte segments,
  Office 2010 and later). A wrong password is refused as a wrong password —
  each scheme carries a verifier — rather than yielding rubbish.

### Fixed

- **SHA-512 is sixteen times faster.** It was written in BigInt, which is the
  clear way to write it and forty times the cost of 32-bit pairs; an agile
  encrypted document spins the hash a hundred thousand times, so 3.7 seconds
  of key derivation became 0.23. The digests are checked against Node's for
  every message length around the block boundaries.

## 1.19.0

A second pass of the pixel ranking over all 1121 corpus documents, taken from
the top. Six changes, and what is left above 0.09 is either a recorded
difference of judgement or a font metric.

### Added

- **A tiled picture fill is laid, not stretched.** `@type="tile"` (VML) and
  `<a:tile>` (DrawingML) repeat the picture over the box at its own size —
  the pixels read at 96 dpi, the resolution Office measures a picture in.
  Read as nothing, a page papered with a texture fell back to its flat colour;
  read as a stretch, the texture became one blurred picture across the shape.
  A pattern fill is still not this: a two-colour tile at its own tiny scale,
  which stretched over a shape is a black slab.

### Fixed

- **A shade is a fraction of light, not of the byte.** `<a:shade>` and
  `<a:tint>` take their percentage on LINEAR values; taken on the gamma-encoded
  byte, every shade came out far too dark — the 51 % the Office theme builds
  its gradients from turned a medium red into a near-black maroon. Half of the
  Office accent blue is now 2F528F, the neighbourhood Word's own "darker"
  palette lives in.
- **A vertical merge is painted as the one cell it is.** Word writes the fill
  on the cell that OPENS a `<w:vMerge>` and nothing on the rows continuing it;
  painting only what is written left a white notch under every merged cell.
- **A floating table in a header stands at its anchor.** `<w:tblpPr>` was read
  everywhere but the band emitter, which walked the table's rows down the
  header's cursor — a banner pinned across the top of the page sat inside the
  margins and 78pt too low. It leaves the band's flow with that, so the band
  stops reserving room for it and the body starts where it should.
- **A measurement may name its unit** — `"85.05pt"`, `"1cm"` — wherever a count
  of twips is expected, not only in the page geometry: a document that writes
  its tab stops, indents and spacing that way lost every one of them, and with
  the tab stop went the dot leader hanging on it. A font size is read in ITS
  own unit (`<w:sz>` counts half-points), and an indent accepts the Strict
  `start`/`end` spelling of its sides.

## 1.18.0

What the pixel ranking said was left after 1.17.0, taken in order: the picture
formats a document may embed that nothing here could read, the drawings that
had nowhere to stand, and the places where a page breaks.

### Added

- **EMF and WMF are read and drawn.** The picture format Word writes for
  anything it draws itself — the preview of an embedded workbook, a legacy
  clipart, an ActiveX control's face, an equation — was carried through the
  package and never rendered: the box was reserved and left blank in forty
  corpus documents. Both formats are one device interface (a context with a
  pen, a brush, a font and a current point), so one reader vocabulary serves
  both: the state records, the window/viewport and world-transform mapping, and
  the drawing ones — lines, polygons, polylines, Béziers, rectangles, ellipses,
  path brackets, both text records, and the brush blits a WMF uses for every
  rule and panel. What needs a raster or a region — bitmap blits, gradients,
  flood fills, palettes — is named as a loss rather than drawn wrong. A picture
  draws in the flow, floating, in a header, inside a cell, and inline in a line
  of text, and turns with its drawing's own rotation.
- **TIFF.** A `.docx` embeds one as plainly as a PNG and PDF has no filter that
  carries one, so it is decoded to samples: both byte orders, WhiteIsZero /
  BlackIsZero / RGB / palette / CMYK, 1/2/4/8/16-bit, uncompressed, LZW,
  PackBits and Deflate, horizontal differencing, strips and tiles, and an
  ExtraSamples channel as the soft mask.
- **A drawing anchored inside a table cell** — a title over the first cell of a
  glossary, logos in the corner of a form, a page number in a footer table.
  Which box its position is measured in is `@layoutInCell` (VML
  `o:allowincell`), now read: by default the CELL is every box the anchor can
  name, and turned off the drawing reaches past the table to the paper.
- **Linked text boxes.** `wps:linkedTxbx`: the chain's first box holds the
  words and each box shows as much as its height allows, the rest carried on by
  `@seq` — not by document order, since a continuation may be written first.
- **Text on BOTH sides of a float.** Where a drawing leaves room either side,
  a line runs down one gap and continues in the other at the same baseline;
  `left`, `right` and `largest` keep to one side, as they say.
- **A picture's washout** (`@gain`/`@blacklevel`): contrast and brightness about
  mid grey, drawn as the flat veil that arithmetic is — exact for every wash a
  document can state, and it rewrites no pixels, which matters because a JPEG is
  embedded verbatim.
- **A transparent fill is transparent.** `<a:alpha>` and VML `@opacity` belong
  to the fill, not to its colour: composited over white, a translucent shape
  drawn over anything else was simply the wrong colour.

### Fixed

- **A table row breaks where the page ends** (§17.4.6). A row was split only
  when it was taller than a whole page, so one that merely outgrew the space
  left was drawn where it stood and ran off the bottom, over whatever followed.
  Under that, the chunk sizer measured lines and not the space between their
  paragraphs, so a cell reported 518pt where it drew 713 and everything past
  the first piece was silently dropped. A sheet row still moves whole: Excel
  and LibreOffice never break one.
- **A column of another width re-breaks what lands in it.** Every block is
  broken at the first column's measure, because nothing knows which column it
  will land in; a section of unequal columns set its wide column narrow and took
  two pages for one.
- **A frame that forbids text beside it** (`w:wrap="notBeside"`) stands where
  its `w:x` and `w:y` name and excludes the whole column for its height. Read as
  a top-and-bottom wrap it went back into the flow and lost its x; read as a
  square wrap it let text run up beside it, which is the one thing the mode
  forbids. A frame anchored to the TEXT stays in the flow — that is the only
  place it names.
- **A VML line stands where its ends put it.** `v:line` states `from` and `to`
  rather than a box, and its style carries no position for the anchor to read;
  a margin rule was drawn down the very edge of the paper.

### Internals

- The anchor arithmetic (§20.4.3.3/§20.4.3.4) moved out of the page assembler
  into two functions over an explicit frame, so a table cell resolves a
  drawing's position by exactly the same rules the body does, with its own
  boxes.
- LZW is one coder now (`core/lzw`), shared by the TIFF reader and the PDF one
  rather than kept in step as two copies.
- An image resource may carry a metafile picture instead of a prepared raster:
  a metafile has nothing to embed and takes no resource name.

## 1.17.0

The `.docx` half of the same sweep: every one of 1121 real Word documents opened
beside a reference conversion, the pages compared as pictures rather than as
text, and then ranked by how many pixels differ so the worst page was always the
next one to open. Nothing below was visible in a text dump.

### Added

- **The page background Word actually paints.** `<w:background w:color>` is only
  the flat fallback; the `<v:background>` beside it carries a gradient or a
  picture. Both render now — including the stops a VML gradient lists between
  its two named colours, the band an `@focus` puts the second colour in, the
  corner a radial sweep starts from, and the rectangular contours VML draws it
  with (a PDF calculator function, since no shading type describes them).
- **Shadows.** A shape's own `<a:outerShdw>`, the one a gallery style names
  through `<a:effectRef>`, and the one a picture carries on its `pic:spPr` —
  which rides the image so an inline picture gets it too. `blurRad` draws as a
  soft edge rather than a cut one.
- **A table inside a text box**, which is what a title page usually is: one box
  holding one table.
- **A gallery fill is the theme's whole fill** — a solid, a gradient, a picture —
  including the background fill styles an `<a:fillRef>` reaches past index 1000,
  where Word's cover pages live. A path gradient starts where its
  `<a:fillToRect>` says.
- **Drawings placed and sized as the document asks**: a keyword position
  (`<wp:align>`), an anchor or a relative size against a margin BAND rather than
  the text area, a share of the page, the room a rotation needs, and the
  distance text keeps from a float.
- **Numbering**: `chicago` reference marks, legal numbering in arabic, ideographs,
  a picture bullet at the size of the text beside it, an instance that redefines
  a level or starts it elsewhere, and a heading numbered by its style.
- **Text frames** (`w:framePr`) float where they say, at the height they state.
- **Legacy VML shapes and locked canvases** draw; so do pattern fills, arrowheads,
  underline styles, GIFs, and a shape written inside a table cell.
- **Sections**: a rule between columns, a column break, pages printed from the
  number the section names, and a table that reads right to left.
- **Charts** are drawn with the rules they state.

### Fixed

The style cascade

- **A table style ranks under the style a paragraph is written in** (§17.7.2), on
  the paragraph side and the run side both. Written on as if the document had
  stated them, a table style's spacing packed the headings of a styled cell
  together and its 8pt blue overwrote every colour and size the text named.
- **A paragraph that names no style is written in the default one**, and
  automatic spacing is a property of its own rather than a length that any
  literal beats.
- **A cell counts the space between its paragraphs once** — twice over, a 685pt
  cell measured 991pt and was split where no reader splits it.
- **A gallery shape lends its text the colour it names**, at the rank a theme
  colour holds: under every style the text itself names.

The page and its sections

- **A document that states no page size is on US Letter**, which is what both
  references use, not the library's own A4 fallback.
- **A measurement may name its unit** (`"28.35pt"`, `"1cm"`): a whole page
  geometry written that way had been read as nothing at all.
- **The body carries one section break, and it closes the body**; a section with
  no header of its own is not pushed down by a header it does not show.
- **A line stands as tall as what prints on it** — Word measures a line's spaces
  at the size of its text, not their own.

Drawings

- **A header's drawing keeps its size and its place in the stack**: an anchored
  picture may hang into the margins, and `@behindDoc` puts it behind everything
  in the band whatever order it was written in.
- **A paragraph that anchors a drawing keeps its own line** — the drawing leaves
  the flow, the paragraph mark does not.
- **A run that carries a picture is not an empty run**, so a break after one
  sends what follows to the next page instead of moving the picture.
- **A VML shape wraps text only where it says so**, keeps the z-order its style
  states, and a group nested in a group is scaled by both coordinate spaces.

Reading robustly

- **The main document part is whatever the package says it is** — a file naming
  it anything but `word/document.xml` had been refused outright.
- **A document of nested tables, several bodies, or Strict-namespace charts and
  diagrams is read** rather than partly dropped.

## 1.16.0

The end of a validation sweep that opened every one of 649 real `.xlsx`
documents beside a reference conversion and compared the two rendered pages.
Most of what follows was invisible in a text dump and obvious in a picture.

### Added

- **SmartArt in a spreadsheet.** A diagram is four parts of description — data,
  layout, quick style, colours — that a reader is meant to lay out itself. The
  producer also writes what it drew, as plain DrawingML under `dsp:`, and that
  is what renders: shapes at the frame's corner, each label in the rectangle
  the diagram sets aside for it. A file with no drawing fallback degrades to a
  graceful loss rather than an empty space.
- **Conditional formats carried in the 2009 extension.** ISO/IEC 29500 could not
  express everything Excel 2010 wanted, so the rest lives in `<extLst>` under
  `x14`: the range is a child `<xm:sqref>`, the formulas are `<xm:f>`, and the
  format is written inside the rule rather than pointing at the workbook's
  table. Nineteen corpus workbooks put rules there.
- **Printed row and column headings** (`<printOptions headings="1">`), repeated
  on every page and on every column band.
- **Charts**: a secondary value axis of its own, axis titles (including one read
  bottom-to-top), a legend key drawn per series type, data labels the author
  typed, and an axis drawn in the number format it declares.
- **Shape shadows** (`<a:effectRef>` and a direct `<a:outerShdw>`), and a shape's
  fill and outline width taken from the theme's style lists.
- **Superscript and subscript** draw off the baseline, and smaller.
- **Every PNG colour type**, interlaced or not.

### Fixed

Shapes and drawings

- **A turned shape draws turned.** `a:xfrm`'s rotation and flips were read
  nowhere, so an arrow pointing up and to the right lay flat across the page. A
  turned shape is also the one case where the anchor is not its box: Excel spans
  from/to across the ground the shape covers once rotated and keeps the shape's
  own size in `a:ext`.
- **A gallery shape finds its colour.** `<a:fillRef>` and `<a:lnRef>` each wrap
  one colour, and the reader took the reference's first *child* — which in a
  part saved with indentation is a newline. Such shapes drew with neither fill
  nor outline, which is to say not at all.
- **`absoluteAnchor`** names no cell: it gives the distance from the sheet's own
  corner in `<xdr:pos>`. Unread, every such shape piled into the corner.
- **A group draws the shapes inside it** — `xdr:grpSp` maps its children through
  `a:chOff`/`a:chExt` instead of being skipped.
- **Block-arrow geometry.** §20.1.9.18 measures both the shaft and the head
  against the *shorter* side of the box, not the direction the arrow points, so
  a tall thin arrow now has a compact head rather than a spike two thirds down
  the shaft.
- **`a:hueOff` / `a:satOff`** — hue is counted in sixtieth-thousandths of a
  degree, a different unit from every other transform in that family.

Reading robustly

- **An entity a DOCTYPE declares resolves** instead of printing its own spelling.
  Nested declarations are the billion-laughs bomb, so each expands once under a
  budget and a runaway one resolves to nothing.
- **A style behind `mc:AlternateContent` keeps its place.** Style collections are
  indexed by position, so a wrapper the reader skipped shifted every entry after
  it — a form lost its table borders, its title and its column alignment
  together.
- **A corrupt archive entry is refused by name**, not by the inflater's crash.
- The 2006 beta names a shared string `<sstItem>`; `_xHHHH_` escapes decode; an
  inline string written as a single formatted run is read.

The printed page

- **Fit-to-page overrides the breaks drawn into the sheet.** A manual break costs
  a page at every scale, so a sheet asking to fit on one page could never
  satisfy it and gave up scaling altogether.
- **A sheet that declares no row height takes the workbook's own.** The height is
  a line height, and a workbook naming Arial 10 gets 12.75pt where Calibri 11
  gets 15.
- **A line feed in a cell that does not wrap leaves nothing behind** — it is a
  control character with no width, not a space.
- The print scale reaches the header, the footer and the drawings; a column band
  with nothing in it is not printed; a band stops at its last row that draws
  something.

Conditional formats and number formats

- **A `cellIs` rule compares words**, not only numbers: `notEqual ""` is how a
  document asks to format every cell that holds something.
- A data bar fades away from the axis it grows out of; a colour scale keeps its
  gradient when a stop is a formula; a rule belongs to its cell, not to the
  columns its text borrowed.
- A format section may state a condition and then pick itself; a comma against
  the last placeholder scales the number; General spells an exponent Excel's way
  and gives up decimals in the document's unit.

Charts

- A line chart that asks for markers gets them; a scatter's points are the symbol
  the file names; a chart silent about its gap takes the schema's default rather
  than none; a ranked bar chart reads top-down; a series cycles the workbook's
  accents rather than a built-in palette.

## 1.15.4

Fixes a regression in 1.15.3 that could turn a spreadsheet into hundreds of
blank pages, and three more spreadsheet read gaps found by the same validation
sweep.

### Fixed

- **Blank pages from merged empty cells** (regression in 1.15.3). A sheet whose
  merges cover cells that hold nothing no longer paginates that emptiness: one
  corpus workbook of 50 000 such merges produced 1042 blank pages where it
  should produce one. The used range is built from cells that carry content,
  and a merge now extends it only when its origin does — a merge follows
  content, it does not create any. 1.15.3 made blank space paginate correctly,
  which was right, and exposed this.
- **Wide sheets were truncated.** A worksheet may use all 16 384 columns, and
  we capped the rendered grid at 1024 — a limit of ours, not the format's,
  which cut a two-row sheet spanning the full column space from 1639 pages to
  103. Memory is bounded by the total-cell budget instead, which such a sheet
  comes nowhere near.
- **Numeric cell references.** A producer that addresses cells as
  `"<column>_<row>"` instead of A1 no longer has its values packed
  consecutively — and so filed under the wrong column headings. The reading is
  only used where the file corroborates it (every reference inside a row must
  agree with that row); otherwise document order stands, as before.
- **ActiveX controls reached through `<control>`.** §18.3.1.19 `<control>`
  resolves to either a form control or an ActiveX one, and only the
  relationship target says which. Routing them all to the form-control path
  left a sheet of option buttons rendering as bare names, with their captions,
  states and group names unread beside them.

## 1.15.3

Spreadsheet rendering: the grid now lands where a spreadsheet puts it, and a
sheet that cannot be rendered in full says so instead of quietly shrinking.
Found by a validation sweep over 642 real `.xlsx` documents.

### Fixed

- **Column widths.** A `<col width>` is now honoured as written. Widths were
  treated as a hint and refitted to cell content — right for WordprocessingML,
  wrong for a spreadsheet, where it moved every column after the first. The
  width also regains the 5-pixel padding the measurement carries
  (ECMA-376 §18.3.1.13), and `<sheetFormatPr>`'s `defaultColWidth` /
  `baseColWidth` are read for columns no `<col>` covers.
- **Row heights.** `<sheetFormatPr defaultRowHeight>` is read; rows without an
  explicit `ht` take it, or Excel's 15pt when the sheet declares none. Row pitch
  was previously whatever leading the rendering font wanted, so a sheet asking
  for 30pt rows drew them at 13pt.
- **Page margins.** A sheet that declares no `<pageMargins>` now prints with
  Excel's defaults (0.7in sides, 0.75in top and bottom) rather than a word
  processor's inch, which shifted the whole grid.
- **Number alignment.** "General" alignment follows the value's type
  (§18.8.1): numbers and dates right, booleans and errors centred, text left.
  Columns of figures previously rendered flush left.
- **Cell padding.** Cell text is inset like a spreadsheet's — a couple of
  points at the sides, nothing above or below, where the row height is the box.
- **Print scale.** `<pageSetup scale>` now shrinks column widths along with
  fonts and row heights. A scaled sheet kept full-width columns and lost the
  overflow off the page edge.
- **Text overflow.** A cell without `wrapText` runs its text across the empty
  cells to its right on one line, as Excel and LibreOffice draw it, instead of
  wrapping it inside its own column. It stops at a neighbour that holds
  anything of its own — a value, a fill, a border, a sparkline.
- **Per-sheet page setup.** Each sheet prints on the paper and orientation it
  declares. A workbook mixing, say, A4 landscape and US Letter portrait was
  printed entirely on the first sheet's paper.
- **Blank rows paginate.** A sheet whose rows are mostly empty no longer piles
  them all onto page one: consumed space now breaks a page whether or not
  anything was drawn on it. Blank space is most of a spreadsheet.
- **Cell references.** A cell whose `r=` cannot be parsed is placed by document
  order — the fallback §18.3.1.4 already defines for an absent one — instead of
  being dropped. Files from at least one producer rendered blank.
- **Inline strings.** A cell typed `inlineStr` that writes its text into `<v>`
  instead of `<is>` renders that text rather than nothing.
- **Windows ZIP separators.** Packages whose entries use `\` instead of `/`
  now open; they were rejected outright as missing their root relationships.
  Affects `.docx`, `.xlsx` and `.pptx`, including format detection.
- **Zip64.** An entry declaring the 0xFFFFFFFF size sentinel is no longer read
  as a literal 4 GiB and refused by the archive-size guard.

### Changed

- **Spreadsheet conversions now report losses.** The xlsx reader always
  returned an empty loss report, while the print model quietly clipped
  pathological sheets — an over-wide grid, an exhausted per-sheet text budget,
  an oversized sparkline range. Those clips are now reported. Callers passing
  `strict: true` will see such a document throw where it previously converted
  silently; that is the point of the report, but it is a behaviour change.

### Security

- **Declared-extent amplification.** A 2.5 KB worksheet declaring
  `A1:XFE16777217` exhausted a 6 GB heap: the grid was bounded per dimension
  (1024 columns, 50 000 rows) but nothing bounded their product. The projected
  grid is now bounded by total cells, and the blank tail a bound leaves behind
  is trimmed rather than paginated.

## 1.15.2

A layout fix for CJK line wrapping.

### Fixed

- **CJK line wrapping.** Long Chinese / Japanese / kana text in a narrow container
  (a table cell, a narrow column) now wraps like Word instead of overflowing the
  edge. The line breaker only opened break opportunities at whitespace, so a
  space-less CJK run stayed one unbreakable box; it now breaks between adjacent
  ideographs (Unicode UAX #14) — keeping closing punctuation off the start of a
  line and openers off the end. Non-CJK layout is byte-identical.

## 1.15.1

Read-fidelity fixes across the binary and PDF readers, found by a cross-format
validation sweep against real third-party documents.

### Fixed

- **Legacy `.doc` / `.xls` / `.ppt` (CFB container).** Ignore the non-zero garbage
  some Office writers leave in the reserved high 4 bytes of a v3 stream-size field
  (MS-CFB §2.6.1) — affected files were wrongly rejected as exceeding the size
  limit. And resolve streams from the main document's storage, so an embedded OLE
  object's same-named `WordDocument` / `1Table` / `Workbook` no longer shadows the
  real one (a `.doc` that embeds an object could otherwise parse to nothing).
- **Read PDF.** Preserve the source page size: a reconstructed PDF re-renders at
  its real MediaBox size and orientation instead of a fixed A4 — an A3 page no
  longer splits across several A4 pages, and landscape / custom page sizes are
  kept.
- **Read `.pptx`.** Omit hidden slides (`p:sld@show="0"`) from the rendered deck,
  matching PowerPoint and LibreOffice; the omission is reported as a loss.
- **Read legacy `.doc`.** Read the section page size from the SEP (sprmSXaPage /
  sprmSYaPage), so an A4 or landscape document is no longer forced to US Letter.

## 1.15.0

Three new input formats — the legacy binary `.doc`, `.xls` and `.ppt` (Office
97–2003) — and the conditional-format expression formula engine. `Ream.parse` now
sniffs and reads **seven formats** in total.

### Added

- **Read legacy `.doc` (Word 97–2003).** The binary WordprocessingML format
  (OLE2/CFB) parses through a shared container reader into the same interlayer as
  `.docx`. Reads the document **text** (the piece table / CLX — 16-bit Unicode and
  8-bit Windows-1252 pieces), **run formatting** (bold / italic / underline / size
  from the CHPX), **paragraph formatting** (alignment, indents, spacing from the
  PAPX), **tables** (cells from the `0x07` mark, per-column widths, cell borders,
  vertical merges and background shading), **inline images** (the picture
  character's PICF in the `Data` stream), **fields** (resolved to their cached
  result), the section's **headers and footers** (the PlcfHdd stories) and **list
  items** (numbered or bulleted, in their resolved number format). Converts onward
  to PDF / SVG / HTML / DOCX / XLSX like any source.
- **Read legacy `.xls` (Excel 97–2003 / BIFF8).** Reads the grid (NUMBER / RK /
  MULRK / LABELSST / BOOLERR / FORMULA records) with full **styling** (fonts,
  fills, borders, number formats and the colour palette from the XF table),
  **embedded images** and **charts** (the Escher BLIP store; the BIFF chart
  substream), **drawing shapes and text boxes**, **cell hyperlinks** (HLINK), the
  **page-setup print model**, **defined names** (named ranges, print area, repeated
  titles), **cell comments**, **data validation**, **frozen panes**, **custom row
  heights** and **conditional formatting** — the classic `cellIs` / `expression`
  rules and the 2007 **colour-scale / data-bar / icon-set** extensions (CF12).
- **Read legacy `.ppt` (PowerPoint 97–2003).** Each slide becomes a page at the
  deck size. Reads the slide **text** with **run and paragraph formatting** (the
  StyleTextPropAtom), **embedded images** (the Pictures stream), **per-shape
  placement** (anchored text boxes and pictures at their slide rectangles) and
  **decorative autoshapes** — preset or exact freeform geometry, with fill / line
  colours resolved through the slide's colour scheme (literal, scheme- and
  system-relative).
- **Conditional-format expression formula engine (XLSX).** `<cfRule
  type="expression">` and `type="timePeriod">` now evaluate — closing the
  documented graceful loss from 1.14.0 — with a deterministic, no-recalculation
  engine over the workbook's cached values: ~140 functions (logic / info incl. the
  `IS*` family and `IFS` / `SWITCH` / `XOR`; math, trig and exponential; the `SUM` /
  `COUNT` / `MEDIAN` / `SUMPRODUCT` / `STDEV` / `VAR` / `PERCENTILE` aggregates and
  the `COUNTIF(S)` / `SUMIF(S)` / `AVERAGEIF(S)` predicates; text; date / time; the
  `MATCH` / `INDEX` / `VLOOKUP` / `HLOOKUP` lookups and `ROW` / `COLUMN`),
  sheet-qualified references (`Sheet2!A1`), defined names, inline array constants
  (`OR(A1={1,3,5})`) and the per-cell relative-reference shift. `timePeriod` and
  `TODAY()` / `NOW()` read an injected reference date (`options.now`), never the
  system clock. A construct beyond a deterministic per-cell predicate evaluates to
  an error and the rule simply does not paint — never a misrender.
- **ActiveX control visible state (XLSX).** An `<oleObject>` ActiveX form control
  renders its visible state — a check box / option button / toggle as checked or
  unchecked, a text / combo / list control with its value — resolved from the
  control's `ctrlProp` part and, for the MorphData control family, from the binary
  `.bin` stream (MS-OFORMS) when the caption / value is persisted only there.

### Changed

- The interlayer sniffs and reads **seven input formats** now (`.docx`, `.xlsx`,
  `.pptx`, `.pdf` and the legacy `.doc`, `.xls`, `.ppt`); the README and the docs
  site were rewritten to state the full read / write matrix.

## 1.14.0

### Added

- **Excel sheet pictures and shapes (XLSX).** Pictures (`xdr:pic`) and shapes /
  text boxes (`xdr:sp`) anchored to a worksheet's drawing render as blocks after
  the grid, anchor-ordered, the way charts already do. A picture keeps its bytes
  (re-encoded into the PDF image XObject / HTML data URI); a shape keeps its preset
  or custom geometry, fill, outline and text body, reusing the DrawingML shape
  readers (parsed a second time on the preserve-order tree, gated so chart- and
  picture-only drawings don't pay for it). Render-only.
- **Excel cell hyperlinks (XLSX).** A worksheet `<hyperlinks>` entry whose `r:id`
  resolves to an external URL turns every covered cell into a clickable link — a PDF
  `/Link` annotation and an HTML `<a>` (scheme-allowlisted). In-workbook
  (location-only) links carry no URL and are skipped. Render-only.
- **Excel header/footer text (XLSX).** `<headerFooter>` expands Excel's `&`-code
  mini-language into the page margins: `&L`/`&C`/`&R` regions, `&P`/`&N` page-number
  fields resolved per page, `&A` sheet name, `&B`/`&I` bold/italic; non-deterministic
  or unsupported codes (date/time/file/path, font/size/colour selections) are
  dropped. Each region becomes its own aligned paragraph.
- **Excel conditional-format rule types (XLSX).** Beyond `cellIs` / `colorScale` /
  `dataBar` / `iconSet`, the value- and text-driven families now resolve: `top10`
  (top/bottom N or N %), `aboveAverage` (mean, optionally shifted by N standard
  deviations), `duplicateValues` / `uniqueValues` (value frequency across the range —
  numbers by value, text case-insensitively) and the text tests (`containsText` /
  `notContainsText` / `beginsWith` / `endsWith`). They write back through
  `convert('xlsx')`. `expression` (needs a formula engine) and `timePeriod` (clock-
  relative — Ream's output is deterministic) stay a documented graceful loss.
- **Excel cell-format details (XLSX).** **In-cell rich text** — a shared string built
  from several `<r>` runs renders one run per `<r>`, each with its own bold / italic /
  underline / colour / size / super- or sub-script. **Wrapped text** (`wrapText`)
  keeps its full text and wraps to the cell, growing the row. **Non-solid fills**
  (gray / hatch patterns) blend foreground over background to a representative solid,
  and **gradient fills** are summarised to the mean of their stops. **Left indent**,
  **diagonal cell borders** (up / down strokes), **text rotation** (rotated / vertical
  cells render stacked top-to-bottom) and **shrink-to-fit** (the font scales down to
  the column width) all render; the alignment + border attributes round-trip.
- **Excel cell comments / notes (XLSX).** Legacy notes (`xl/comments`) and modern
  threaded comments (`xl/threadedComments`, authors resolved through `xl/persons`) are
  read and listed in a "Comments" section after the grid — a heading then one line per
  comment, `<cell> — <author>: <text>` — mirroring Excel's "print comments at end of
  sheet". The legacy VML note box is ignored; only the text + author surface.
  Render-only.
- **Excel form controls (XLSX).** Checkboxes, option buttons, spinners, scroll bars,
  list / drop-downs and buttons (the worksheet's `<controls>`, each resolved to its
  `ctrlProp` part for type and state) are listed in a "Form controls" section after
  the grid, each with a type-appropriate affordance and its state (`[x]` / `[ ]` for a
  checked box, `(o)` for an option button, the value for a spinner). ActiveX controls
  are OLE binaries and remain a graceful loss. Render-only.

## 1.13.0

### Added

- **Excel data validation (XLSX).** Worksheet `<dataValidations>` are read into the
  SpreadsheetML model. A `list` validation paints an in-cell dropdown affordance — a
  small button with a ▾ at the cell's right edge — on every cell of its range, in PDF
  (a gated shape pass reusing the conditional-format icon machinery) and HTML (a
  floated inline SVG). The constraint, its formulas and the input/error prompts write
  back through `convert('xlsx')`, so the SheetDoc stays a byte-stable round-trip
  fixpoint. `showDropDown` keeps ECMA's inverted sense ("1" hides the dropdown); x14
  cross-sheet list sources are a documented omission.
- **Excel slicers (XLSX).** Slicers (`xl/slicers` + `xl/slicerCaches`) are resolved in
  the reader and render as captioned button boxes after the grid, the way chart frames
  do. A native-table slicer fills its buttons from the referenced table column's
  distinct values and highlights the items the column's autofilter keeps; an OLAP/pivot
  slicer whose items live in a pivot cache degrades to a caption-only box. The panel
  reuses the existing table layout/emit path (a styled mini-table); style accents
  follow the table/pivot heuristic. Slicer parts are not written back (dropped on
  `convert('xlsx')`, like pivot tables).

## 1.12.0

### Added

- **SmartArt diagrams (DOCX + PPTX).** SmartArt renders from the diagram's
  pre-rendered DrawingML drawing (`diagrams/drawing#.xml`, `dsp:spTree`) as
  positioned shapes — reusing the existing DrawingML shape machinery rather than
  re-running Office's layout engine. Scheme colours resolve through the
  document/deck theme. A file that ships no drawing fallback degrades to a
  graceful loss (`shapes.smartArt`) instead of vanishing.
- **Word review comments (DOCX).** `w:commentReference` is read into the
  `FlowDoc.comments` map (author, date, initials and block content). PDF and
  HTML render a bracketed superscript marker in the text and a "Comments"
  section after the body; in PDF the marker is a clickable internal jump to its
  entry. Reply threads and resolved state are read from `commentsExtended.xml`
  (`w15:paraIdParent` / `w15:done`): HTML nests replies under their parent and
  flags resolved threads, and PDF indents replies and notes the parent. The
  commented range (`w:commentRangeStart/End`) is highlighted in HTML and PDF, and
  author identities resolve from `people.xml`. An opt-in `commentAnnotations`
  render option additionally emits each comment as a native PDF sticky-note
  annotation (interactive output only — suppressed under PDF/A and tagged output).
  Comments — threads and resolved flags included — write back through
  `convert('docx')`, surviving a read↔write round-trip.
- **Excel pivot tables (XLSX).** A pivot's cached output grid already rendered
  as data; on top of that Ream now applies the named pivot style
  (`pivotTableStyleInfo`) — banded rows and a styled header — and emphasises
  grand-total / subtotal rows and columns (parsed from `rowItems` / `colItems`).
  The pivot is not recomputed from its cache.

## 1.11.0

### Added

- **Renderer-compatibility `layoutProfile`.** `convert('pdf', { layoutProfile })`
  switches the line-height model, line breaking and default kerning to match a
  specific renderer, for closer visual parity:
  - `'libreoffice'` — line height from the font's hhea metrics; greedy
    (first-fit) line breaking.
  - `'word'` — line height from the OS/2 win metrics; greedy breaking; kerning
    off (Microsoft Word's default).
  - `'ream'` (the default) — Ream's own typesetter; output is unchanged.

  Validated against a LibreOffice golden render, `'libreoffice'` cuts the median
  baseline drift of flowing prose several-fold. The profile applies to DOCX/PPTX
  text; spreadsheet geometry follows the Excel row model regardless.

### Changed

- **Metric-compatible font substitutes.** The auto-substitution chain now maps
  each referenced family to an open font engineered to reproduce its advance
  widths, so text breaks into lines where the original would: Calibri → Carlito,
  Cambria → Caladea, Arial → Arimo (the sans default moves from Roboto to Arimo),
  alongside the existing Times New Roman → Tinos and Courier New → Cousine. These
  are the families LibreOffice substitutes, so a no-fonts conversion lands closer
  to the source layout.

## 1.10.0

### Added

- **PowerPoint (`.pptx`) input.** `Ream.parse` now reads PresentationML, so a
  deck converts onward to PDF, SVG, HTML or DOCX like any other source. Each
  slide becomes a page at the deck size; its shapes are read as positioned
  content:
  - **Text** — text boxes at their slide positions, with direct run formatting
    (size, bold/italic/underline, colour, font) and paragraph alignment, the
    vertical anchor, bullets (`•` and auto-numbered) and per-level indents.
  - **Placeholders** — title/body/number placeholders inherit their geometry and
    text styling from the slide layout and master (the PresentationML cascade).
  - **Pictures, shapes, tables and charts** — images, shapes with their geometry/
    fill/stroke/gradient, DrawingML tables and embedded charts all render.
  - **Theme, backgrounds and groups** — scheme colours resolve through the deck's
    theme; slide/master backgrounds paint behind the content; grouped shapes
    (`p:grpSp`) map through their child→slide transform.
  - **Hyperlinks** — a run's external link becomes a clickable PDF annotation /
    HTML `<a>`.

  Not yet read: text autofit shrink, picture/blip backgrounds, picture
  placeholders, alpha/roman list numbering, and SmartArt — each degrades
  gracefully rather than failing.

## 1.8.0

### Added

- **PDF form-XObject text.** Reading a PDF now recurses into the Form XObjects a
  page paints (a bare `/Name Do`), so text drawn inside a reusable form — which
  page-level interpretation missed — is recovered on both the tagged and
  heuristic paths.
- **Encrypted PDF with a user password.** A PDF locked with a real user password
  opens via `Ream.parse(bytes, { password })` (AES-256/R6 plus the legacy
  RC4/AES handlers); the empty-string default still opens the common
  permissions-only encryption.
- **PDF stroked vector graphics.** Lines, rules, dividers and shape outlines come
  back as line shapes carrying their stroke colour and width, alongside the
  filled paths already lifted.
- **LZW-encoded images.** Reading decodes `/LZWDecode` rasters — the TIFF/GIF-era
  codec, with `/EarlyChange` and a layered PNG/TIFF predictor — so legacy and
  scanned PDFs keep their pictures.
- **CCITT fax images.** Reading decodes `/CCITTFaxDecode` Group 4 (and Group 3
  one-dimensional) bilevel scans — the dominant encoding of fax-scanned PDFs —
  with a from-scratch ITU-T T.4 / T.6 codec.
- **Gradient fills are first-class.** A DrawingML `a:gradFill` parses into real
  colour stops and a direction (no longer averaged to a flat colour), renders
  faithfully to SVG, HTML and PDF (an axial/radial shading pattern), and
  round-trips through `convert('docx')`. Reading a PDF lifts a shading-pattern
  gradient back out into a gradient-filled shape.
- **Two-column PDF reconstruction.** An untagged two-column page is split at its
  central gutter and read column-by-column instead of interleaving the columns.
  The detection is conservative, so single-column and title pages are unaffected.

## 1.7.0

### Added

- **PDF raster images.** Reading a PDF now lifts its raster images back out —
  JPEG verbatim, everything else decoded and re-encoded as PNG (DeviceGray / RGB
  / CMYK, Indexed, ICCBased, with soft-mask transparency) — and places them in
  reading order, so `Ream.parse(pdf).convert('html' | 'docx')` carries the
  pictures instead of dropping them. A tagged `/Figure` keeps its alt text.
- **Compressed PDF input.** Reading handles modern PDFs whose cross-reference is
  a stream (`/Type /XRef`) and whose objects are packed into object streams
  (`/Type /ObjStm`) — previously those objects were unreachable, so
  heavily-compressed files lost most of their content.
- **Encrypted PDF input.** A PDF encrypted with the empty user password (the
  common permissions-only case) is read transparently — RC4, AES-128 and AES-256
  (R6) — with the cryptographic primitives implemented from scratch so the
  synchronous reader needs no asynchronous WebCrypto.
- **PDF hyperlinks** are recovered: a `/Link` annotation's URI is re-attached to
  the text beneath its rectangle, so a parsed PDF's links survive onward to the
  HTML `<a>` / docx hyperlink.
- **PDF filled vector graphics** are lifted out of untagged pages as shapes —
  filled rectangles and paths with their colour — interleaved with the text and
  images by position. Stroked / shaded art (lines, gradients, clips) is not read.
- **docx footnotes and endnotes** write back: a parsed note's reference and body
  are re-emitted, completing the note round-trip.
- **docx charts and OfficeMath** write back, so a `.docx` with an embedded chart
  or a mathematical equation round-trips through `convert('docx')` intact.
- **xlsx embedded charts** write back — the last piece of the spreadsheet grid
  surface that did not survive a read → write loop.
- **Excel fit-to-width pagination.** A sheet set to fit _N_ pages wide
  (`fitToWidth=N`) now scales its columns and paginates them across those pages,
  instead of being squeezed onto one page where it overflowed.

## 1.6.0

### Added

- **PDF input.** `Ream.parse` now also reads **PDF**, reconstructing a document
  tree from the page content. A tagged PDF — including the ones Ream writes — is
  rebuilt from its structure tree: headings, paragraphs, tables, list items and
  reading order. An untagged PDF is reconstructed heuristically from glyph
  positions (lines by baseline, paragraphs by spacing, headings by relative font
  size), which is approximate. PDF text is recovered through each font's
  `/ToUnicode` map. The result is an ordinary document tree, so a PDF converts
  onward like any other source — `Ream.parse(pdf).convert('html')` or
  `convert('docx')`. Images, vector graphics and encrypted PDFs are not read and
  are reported as losses. Ream is now a universal document engine: DOCX / XLSX /
  PDF in, PDF / SVG / HTML / DOCX / XLSX out.
- **Excel wide-sheet pagination.** A worksheet wider than the printable page now
  paginates across columns — all rows of the left columns first, then the next
  band ("down, then over") — honouring manual column breaks and repeating the
  print titles on every band, instead of being squeezed onto one page width.
- **Excel frozen panes** round-trip through the writer and become sticky header
  rows / columns in HTML output. They have no effect on PDF — in Excel, freezing
  is a view setting that does not print (the printed repeat is the print titles).
- **Conditional-format icon sets** — the symbols (check / exclamation / cross),
  ratings (a signal-bar meter) and quarters (a clock pie) families now draw
  faithfully instead of as plain circles.

## 1.5.0

### Added

- **Excel conditional formatting** — `cellIs` rules become per-cell highlights
  (dxf fill/font), `colorScale` a 2- or 3-stop gradient interpolated across the
  range's value extent, `dataBar` an in-cell bar (with a zero axis so a range
  spanning negatives draws them the other way, in red), and `iconSet` a per-cell
  glyph chosen by value bucket — traffic lights, arrows, flags, signs and the
  grey families. Rendered in PDF and HTML.
- **Sparklines** — the per-cell line / column / win-loss mini charts from the
  worksheet `extLst` render as vector graphics inside their host cell, including
  data ranges on another sheet and blank cells kept as gaps.
- **Excel tables** (`xl/tables`) — banded rows and a styled header row, with the
  header / band colours and white header text resolved from the named table
  style (`TableStyleMedium2`, …) against the workbook theme accents.
- **xlsx output (`convert('xlsx')`)** — Ream now writes SpreadsheetML as well as
  reading it. Unlike the docx writer it consumes the native grid tree, so the
  round-trip is lossless on the grid surface: cells, shared strings, the full
  style table, merges, the print model (margins, page setup, fit-to-page, print
  options, breaks), conditional formatting, sparklines and tables all survive a
  read → write → read loop byte-stably. Across the real-world xlsx corpus every
  readable workbook round-trips to a full grid-content identity; embedded charts
  are reported as losses, not yet written.

### Fixed

- Workbooks whose relationship parts (`.rels`) put the OPC namespace on a prefix
  (`<ns0:Relationship>`) instead of the default now read correctly — previously
  the relationships parsed to nothing, so such a file resolved to zero sheets.

## 1.4.0

### Added

- **docx output (`convert('docx')`)** — Ream now writes WordprocessingML as
  well as reading it. The parsed document re-serializes to a valid `.docx`:
  runs and paragraphs with their resolved formatting, page breaks, numbered
  lists, hyperlinks and bookmarks, tables (grid spans, borders, shading,
  nesting), images of every embedded format, DrawingML shapes (preset and
  custom geometry, fill, line, text), headers and footers, and multi-section
  page geometry. Use it to normalize, sanitize or edit a document in the
  browser and save it back, or for a docx → docx round-trip. The round-trip is
  semantic rather than byte-exact (direct formatting in place of named styles);
  across a 1100-document corpus every file re-writes without failure, 1099 of
  them to a full content identity. Footnotes, charts and OfficeMath are
  reported as losses, not yet written.
- **Legacy VML images now render** — the reader recovers pictures stored the
  old way (`<w:pict>` / `<w:object>` with `<v:imagedata>`): ActiveX and OLE
  object previews, and images from documents last saved by an older Word. They
  now appear in every output — PDF, SVG, HTML and docx.

## 1.3.0

### Added

- **Charts on xlsx sheets** — the worksheet's drawing part now loads:
  chart frames anchored to cell ranges render after their sheet's grid,
  sized from the anchor's column/row tracks. Custom chart colour themes
  (`colorsN.xml`) apply to series in both Word and Excel documents.
- **Float text wrapping** — side-wrapped anchored drawings (`wrapSquare`/
  `tight`/`through`) now claim an exclusion area: paragraph lines beside the
  float narrow to the wider side (Knuth-Plass re-breaks the paragraph with
  per-line widths) and resume full width below it.
- **Tagged lists: Lbl elements** — list-item markers ("1.", "•") get their
  own `Lbl` structure element, so assistive technology announces the label
  separately from the item body.
- **PDF encryption (AES-256)** — `encrypt: { userPassword, ownerPassword?,
  permissions? }` produces an ISO 32000-2 R6 encrypted PDF via WebCrypto
  (async conversion path only). PDF/A and encryption are mutually exclusive
  by standard; PDF/UA keeps the accessibility-extraction permission on.


### Changed

- **OOXML Strict (ISO 29500) packages** now load: relationship types are
  matched by name against both the Transitional (`schemas.openxmlformats.org`)
  and Strict (`purl.oclc.org`) namespaces.
- **Block-level content controls** (`w:sdt`) unwrap their content into the
  document flow instead of dropping it.
- **Password-protected (encrypted) OOXML** files now fail with a clear message
  identifying the file as an OLE compound file, instead of a cryptic ZIP error.

## 1.2.0

### Added

- **Bookmarks and internal links** — `w:bookmarkStart` + `w:hyperlink
  @anchor` become real GoTo links: PDF annotations with named destinations
  (`/Names /Dests`, only referenced names), tagged `Link` structure, HTML
  `id` anchors with `#`-fragment links.
- **PDF/UA-1** — `pdfUA: true` produces ISO 14289-1-conformant output
  (veraPDF-validated, alone and combined with PDF/A-2a in one file): tagged
  structure, `pdfuaid` XMP identification, alternate descriptions on link
  annotations, unique IDs on footnote Note elements, an always-present
  document title.
- **Multi-column sections** — `w:cols` lays content out column by column
  (equal-width with a shared gutter, or explicit per-column widths);
  headers, footers and footnotes keep the full page width.
- **Floating drawings** — `wp:anchor` placement: wrap-none drawings
  (watermarks, stamps, text boxes; including `behindDoc`) render at their
  anchored page/margin/paragraph-relative position without disturbing the
  text flow. Side-wrapping modes stay in flow (v1).
- **HTML writer: charts and shapes render as inline SVG** — bar/line/pie/
  area/scatter charts emit the same geometry scene as the PDF path (labels
  as native `<text>` with anchors, so the browser's fonts do the rendering);
  shape geometry (preset + custom, fills, strokes, dash patterns, rotation/
  flips) emits as `<path>` with the exact transform matrix the PDF layout
  computes, and text boxes overlay their content inside the body insets with
  the source vertical anchor. Charts and shapes are no longer reported as
  dropped losses for HTML output.
- **Footnotes and endnotes** — `w:footnoteReference`/`w:endnoteReference`
  render superscript numbers; footnote content lands at the bottom of the
  referencing page behind Word's short separator rule (the line and its note
  always travel together), endnotes flow after the body. Tagged PDFs wrap
  each note in a `Note` structure element (veraPDF-validated); the HTML
  writer renders anchored references with a notes section and backlinks.
- **PAGE / NUMPAGES fields** — page-number fields in headers and footers now
  render the real page number and total (both the `fldSimple` and the
  `fldChar` complex-field syntax). Bands containing fields re-lay out per
  page after pagination; other field instructions keep their cached result
  exactly as before, and documents without fields are byte-identical.
- **Table styles** — `w:tblStyle` referenced styles now render: the base
  layer (grid borders, default cell margins) plus `w:tblStylePr` conditional
  regions (first/last row and column, row/column banding, corner cells) gated
  by `w:tblLook` (modern attributes and the legacy bitmask). Resolved in the
  reader, so PDF, SVG and HTML all pick it up; tables without a style are
  byte-identical to before.
- **Hyperlinks** — `w:hyperlink` external targets now become clickable: PDF
  output gets `/Link` annotations (one rect per rendered line, merged into
  each page's `/Annots`; in tagged/PDF-A mode the annotation is enclosed in a
  `Link` structure element with `OBJR` + `/StructParent`, veraPDF-validated),
  and HTML output wraps the text in `<a href>`. Targets pass a scheme
  allowlist (`http`/`https`/`mailto`) — anything else renders as plain text
  with a degraded-`hyperlinks` loss; documents without links are
  byte-identical to before.

## 1.1.0

### Added

- **HTML writer** — `doc.convert('html')` renders the parsed document as a
  single self-contained flowed HTML file (headings, run styling, tables with
  spans/borders/shading, images as `data:` URIs, list markers, RTL). A flow
  medium needs no pagination and no fonts, so the conversion performs zero
  I/O; chart/shape geometry, inline math and headers/footers are reported in
  the loss report. Also exposed as `htmlWriter`/`writeHtml` and
  `createConverter` `to: 'html'`.

### Changed

- **Page model frozen** (`@experimental` API): `PageItem` page-frame
  coordinates are now **top-left / y-down** (CSS/SVG convention) and branded
  as `Pt`; the PDF emitter converts into PDF's y-up frame at emission. PDF
  output is byte-identical; SVG output changes coordinates only, not
  geometry.
- `LaidOutDocument` narrowed to the page model proper (`pages`, `resources`,
  `fontResources`, `imageResources`); the PDF-only state rides on
  `layoutStyledDocument(...).pdf`. The internal `DrawCommand` alias is gone —
  the schema name is `PageItem`.

## 1.0.0

The interlayer release — and the first stable major. Documents parse once
into a format-neutral tree (**FlowDoc**) and convert to any target from
there; the public face of the library is the `Ream` class.

### Added

- **`Ream`** — the object API: `Ream.parse(bytes)` (format sniffed) →
  `doc.convert('pdf' | 'svg', options)`, with `doc.flow` (the parsed tree),
  `doc.format`, `doc.losses`, and `doc.convertWithReport()` returning
  `{ bytes, losses }`. Conversion output is byte-identical to the per-format
  converters.
- **Intermediate representation (`@experimental`)** — `DocumentReader` /
  `DocumentWriter` interfaces, `docxReader`/`xlsxReader`, the
  `createConverter` facade, branded `Pt` units, a content-addressed
  `ResourceStore`, a `Feature` registry, and a loss protocol
  (`Loss`, `ConversionLossError`, `strict` mode).
- **SVG writer** — `doc.convert('svg')` renders the laid-out pages as a
  stacked-page SVG preview (no PDF involved); the third adapter, written
  purely against the page model.
- **Font provider chain** — `callerFontProvider` / `embeddedDocFontProvider` /
  `localFontProvider` (Chromium Local Font Access, with the OS/2 `fsType`
  licensing gate: embedding-restricted fonts are never used) /
  `remoteFontProvider`, composable via `fontProviders: [...]`; a remote or
  local winner is reported as a `substituted` loss.
- A cross-revision **byte gate** test suite: PDF output of fixed fixtures is
  snapshot-hashed, so pure refactorings are provably byte-identical.

### Changed

- `src/` reorganized into format modules: `core/` (format-agnostic), `word/`,
  `excel/`, `pdf/`, `svg/`. The public `reamkit/document-model` subpath is
  unchanged.
- The PDF renderer is split into layout and emit phases
  (`styled-page-emitter`); image embedding is split into pure
  `prepareImage` + `addImage` (PNG is no longer decoded twice per
  conversion).
- README and the docs site are rewritten around the `Ream` API, with an
  Examples page (PDF/A, signatures, providers, strict mode, recipes).

### Removed (breaking)

- The one-shot `convertDocxToPdf` / `convertXlsxToPdf` (+`Sync`) functions
  and their option types are no longer exported — use
  `Ream.parse(bytes).convert('pdf', options)`. Custom pipelines and
  bundle-size-sensitive consumers build on the `@experimental`
  reader/writer interfaces instead.

### Fixed

- `remoteFontProvider` lost the boldItalic→bold/italic degradation: a
  bold-italic run against a partial CDN set fell back to regular even when
  bold was available.
- Images in headers/footers resolved through the MAIN document's
  relationships (OPC ids are per-part): a colliding rId rendered the wrong
  picture, a non-colliding one dropped. Each header/footer part now resolves
  through its own `.rels`.
- `signPdf` located its placeholder by scanning for the first bare
  `/ByteRange` — an embedded attachment could hijack the signature bytes. The
  scan now matches the full fixed-width placeholder.

## 0.1.0-alpha.0

First tagged alpha. DOCX/XLSX → PDF, implemented directly from the ECMA-376 and
ISO 32000 / 19005 specifications — no third-party converter, PDF writer, or
layout engine. Browser-first; the caller supplies fonts.

- **WordprocessingML** — text, styles, tables (§17.4 border-conflict resolution,
  shading, vMerge/gridSpan, nested tables), lists, multi-section layout,
  headers/footers, inline/floating images, tracked changes.
- **SpreadsheetML** — grids, number formats, dates, and the print model
  (gridlines, print area, fit-to-page, repeated titles, page breaks).
- **Fonts/typography** — Type0 + CIDFontType2 embedding with subsetting,
  Knuth–Plass line breaking, Liang hyphenation, OpenType ligatures/kerning,
  BiDi (UAX #9), Arabic cursive joining.
- **Graphics** — DrawingML shapes, charts, and OMML math.
- **PDF** — PDF/A-1/2/3 (a/b/u), veraPDF-validated; digital signatures
  (PKCS#7 detached, ECDSA); object streams; JPEG2000.
- **Tooling** — aligned to `@tanstack/config` (Vite build, ESLint, publint +
  are-the-types-wrong); MIT-licensed; tag-triggered npm release workflow.
