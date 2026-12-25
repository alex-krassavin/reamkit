---
title: Scope & limitations
description: 'What Ream reads and writes today — DOCX, XLSX, PPTX, PDF and the legacy .doc, .xls and .ppt — feature by feature, and where its edges are.'
---

The conversion core is broad and spec-driven, but ECMA-376 is vast and Ream does
not implement all of it — this page is an honest map of what works and what
doesn't yet.

## Implemented

**Input** — Ream parses **Word (`.docx` and legacy `.doc`)**, **Excel (`.xlsx`
and legacy `.xls`)**, **PowerPoint (`.pptx` and legacy `.ppt`)** and **PDF**, sniffed
from the bytes. The legacy binary `.doc` / `.xls` / `.ppt` (the OLE2/CFB formats) are
read through a shared container reader — see WordprocessingML / SpreadsheetML /
PresentationML below. A **PowerPoint** deck becomes
one page per slide at the deck size, its shapes read as positioned content: text
boxes (run formatting and letter spacing, alignment, vertical anchor, bullets,
indents, and boxes that don't wrap), the text
style the deck states once, layout/master placeholders and the decoration they
carry, backgrounds (solid, gradient, picture or theme reference), pictures with
their recolouring, frame and shadow, shapes (geometry/fill/stroke/gradient, and the shadow all of
these cast), DrawingML tables with the style they name, embedded charts and objects, theme colours through the
deck's colour map, grouped shapes and run hyperlinks; text set to shrink stands
at the size PowerPoint settled on, and is fitted to its box again only in a font
stood in for by one of other widths; and a SmartArt is laid out from its own
parts whether or not the file cached a drawing. Not read (a graceful loss):
alpha/roman list numbering.
PDF input handles classic and modern compressed files
(cross-reference streams, object streams) and encrypted files (RC4 / AES; the
user or owner password is passed to `Ream.parse`, defaulting to the empty
permissions-only case, and one that opens the file as neither is refused with
`WrongPasswordError`). A **tagged** PDF (including the ones Ream writes) is rebuilt from
its structure tree — headings, paragraphs, tables, list items, reading order,
the elements a document names for itself followed through its `/RoleMap` to the
standard ones they stand for, and an inline element (a span, a link, a formula
set in a line, MathML) read as a stretch of its parent's line rather than a
block of its own (§14.8); an
**untagged** PDF is reconstructed heuristically from glyph positions (lines by
baseline, paragraphs by spacing and by the indent the page set them with,
headings by relative font size, a word the line broke in half put back together,
and the page read for its own gutters: as many columns of PROSE as it was set
in — a page of labels with figures against the right margin breaks a dozen lines
at the same x and is not two columns, so it is read across and each label keeps
its figure — blocks set SIDE BY SIDE, each at a leading of its own, set as the
borderless table a writer sets them in and each read down on its own (an
invoice's stack of dates and numbers beside the address it bills; blocks whose
lines share their baselines stay one text, read across on its stops), a page
RULED into a grid rebuilt as a table with its measured columns and rows, a gap
written as a TAB with the stop the page set the piece after it at, where no
word space could make it or where it lands on a stop the lines around it share,
consecutive lines standing on the SAME stops rebuilt as a table of their own,
with a column whose figures end together set against its right edge, a line
drawn between two blocks given to the block it separates as that paragraph's
border, a rule typed out of hyphens left on the line of its own it was written
on, a band repeated at the top or bottom of every sheet as a running head or
foot with its regions and its page number as a field, and a bracketed block of
rows and columns as an OfficeMath matrix), which is approximate. A page in
columns is read down them: a gutter is the white between two columns, not where
most of a ragged column's lines end; a JUSTIFIED column, flush on both sides, is
prose as surely as a ragged one; and a column a few ems wide beside a gap the
page's lines run across is a table's. A page that turns to its next column short
of the foot breaks there, and a last page set in balanced columns ends their
section on that page. A line set wholly in a typewriter face is CODE, a listing
kept line for line with its comments on the stops the page set them at; a row of
four cells and more is a TABLE's, read whole where it reaches across the gutter,
the line over it its heading, a rule across it the border of the row under it and
a rule drawn down it the division between two of its columns; a drawing and the
words set on it — boxes and arrows, a bar chart — are one FIGURE, set as an
inline group in its column; a line that opens with a bullet or a hanging label
opens a list item, and an INDEX's entries hang, each a paragraph with the lines
that carry it on. A box filled behind a single line — a heading on a dark bar —
is that paragraph's shading. A running band's numeral that changes from page to
page is the page's NUMBER, counted in the numerals the page prints: front matter
in roman starts a section of its own, a book that leaves its blank pages out is
counted all the same, and a book that signs its even and odd pages at opposite
edges gets a foot to each side (§17.10.1). A page whose words run down its sheet
comes back as a section set that way (§17.6.20 `tbRl`). The margins are
measured to the page's INK — a blank is
not ink, and a picture is: a sheet whose one line of text sits over a picture
wider than that line keeps a measure the picture still fits. Text comes
back via each font's `/ToUnicode` map (a range of it judged code by code,
§9.10.3), or — where a composite font ships none — from the reverse `cmap` of
the program it embeds (§9.10.2), or — where a SIMPLE
font ships none, which is every PDF from TeX — from the glyph NAMES its
`/Encoding /Differences` states (§9.6.6.1) over the base encoding the font
declares (Annex D.2 Standard, WinAnsi and MacRoman, or a symbolic font's own
built-in one — ZapfDingbats is a font of PICTURES and is read as pictures,
Annex D.6), and a code the differences leave `.notdef` is no character at all.
The names TeX gives its Greek and its mathematics — `alpha`, `epsilon1`,
`asteriskmath` — are read like any other, and so are the Cyrillic names of the
Adobe Glyph List — `afii10017`, `schwacyrillic`, `kadescendercyrillic` — every
Turkic letter among them. A Latin schwa among Cyrillic letters, which is how
Word, Excel and PowerPoint for Mac export a Kazakh ә set in Arial, Times New
Roman or Courier New, is read as the Cyrillic one; a word of the Latin alphabet
keeps its ə. An accent TeX strikes over a letter
it has no glyph for is composed with that letter: "naïve", not "na¨ıve". A word
space is read where the page STEPS one as wide as most of its face's space as
well as where it draws one, a dot stepped on after a word is the rest of an
ellipsis, and a dash closed up to its word takes no space where a line breaks.
A ligature comes back as the letters it joins — "ﬁrst" is `first` to a search
and to an edit — and a composite font the file names but does not embed, with
`Identity-H` and no `/ToUnicode`, is read in the glyph order of the face it
names where that is one of the Microsoft core faces (§9.7.4 — Arial, Times New
Roman, Verdana and their like keep the Macintosh standard order for their first
258 glyphs). A face that cannot be addressed by character at all — a TrueType
program with no usable `cmap` (§9.6.6.4) — is not guessed at: its codes are
glyph indices, the text is marked unrecoverable and the glyphs are DRAWN from
their outlines, a word at a time, as are the glyphs of a font that names them
after nothing a reader knows (CFF charstrings run as the programs they are,
`glyf` outlines and their composites, `post` names over the Macintosh standard
order). Punctuation a font names no character for — a producer that maps every
mark to U+0000 leaves an invoice with no hyphen, colon or bracket in its text —
is read off the SHAPE the page draws, where that shape says one thing: a flat
bar at the middle of the lower case is a dash, two stacked dots a colon, one
small mark on the baseline a full stop or a comma. The
predefined CMaps a file names instead of embedding are known (§9.7.5.2),
including the vertical ones that advance the pen down the page. A run names its
face's FAMILY — `Inter` for `Inter-SemiBold`, without the producer's debris (a
`,Bold`, a `-Identity-H`, a serial number) — with the kind of face it is, so a
program that lacks it substitutes one of the same kind. The weight and slant
come from the `/FontDescriptor`, and where it states no weight from the header
of the program itself; a face's own name outweighs the flags that contradict it
(a `-Light` face is not bold for a ForceBold hint), and a family the
substitution tables know decides whether it is a serif, a sans or a typewriter
face. The embedded font programs themselves are carried into the output, so a
rebuilt page is set in the type it was set in. Written to `.docx`, each face the
page drew with is rebuilt as TrueType — the outline of every character it drew,
at the advance the page set it at, with its kerning pairs (GPOS `kern`) and the
ligatures the page drew (GSUB `liga`) — and embedded where its licence (OS/2
`fsType`) lets it, and a word space TeX shrank to fit a line is written as narrow
as TeX set it (§17.3.2.43 `w:w`): a re-set line breaks where the page broke it,
on a machine that has none of the document's fonts.
**Raster images, hyperlinks and vector artwork** are lifted back out too (JPEG
verbatim but for a baseline CMYK one, which every viewer reads in Adobe's
inverted convention and which is decoded instead, Adobe's YCCK included, and
given back in the colours its inks paint; other images re-encoded as PNG with
soft-mask
alpha — including JBIG2, the bilevel coding a scanner stores a page of text in
(ISO/IEC 14492:
generic, refinement, symbol-dictionary, text and halftone regions, arithmetic
and Huffman, and a dictionary whose symbols are REFINEMENTS of the ones it
already holds), and CCITT Group 3 two-dimensional, where every line begins with
the bit that says how it is coded — `/Link` URIs re-attached to the text,
filled paths, stroked lines — dashed in the page's own pattern and capped as it
caps them (§8.4.3.6 `d`, §8.4.3.3 `J`) — and shading-pattern gradients turned
into shapes), colour set through a named space (§8.6.8 `cs` / `sc`, which is how
every PDF a browser prints states it) — including the CIE
spaces `CalGray` (§8.6.5.6), `CalRGB` (§8.6.5.7, gamma and matrix into XYZ,
adapted onto D65 by Bradford) and `Lab` (§8.6.5.8), an `/ICCBased` stream
decoded through the profile it carries (§8.6.5.5), and a `Separation` or
`DeviceN` run through its own tint transform (§8.6.6.4/§8.6.6.5) — for an
IMAGE as much as for a fill — which needs
all four kinds of PDF function (§7.10: sampled, exponential, stitching, and the
type-4 PostScript calculator) — along with clipping
paths (§8.5.4 `W` / `W*`, applied to paths and pictures alike, and carried into
a turned picture's OWN axes), stencil image masks (§8.9.6.2, painted in the
page's non-stroking colour), colour-key masks (§8.9.6.4 — the samples a `/Mask`
array names left unpainted, held against the samples before any `/Decode`),
images written into the content stream (§8.9.7 `BI` … `EI`), tiling patterns
(§8.7.3 — read as the pattern's colour at the strength its tile covers where
they fill type, and where they fill a shape with a tile drawn in lines and dots,
a hatch or a grid, which comes back as the tone it gives the page rather than as
the hatch itself; a tile that holds a picture is lifted as that picture; an
uncoloured pattern, §8.7.3.3, takes the colour `scn` gives it), constant alpha
(§11.6.4.4 — a fill's `/ca` and a stroke's `/CA` through the `gs` operator),
Type 3 glyphs (§9.6.5 — content streams, drawn as the artwork they are in every
reading: such a font has no program and no face, so its codes are never re-set
in a substitute, which would draw the letter a second time),
annotation appearance streams (§12.5.5, so a form field draws itself — inside
its `/BBox`, which is its clip, and what it writes, a button's caption or a
field's value, stands where the annotation stands, over the box it is written
on, rather than being read into the page's lines; a form that asks for its
appearances rebuilt, §12.7.2
`/NeedAppearances`, shows its fields' values rather than the stale text of the
old appearance), the text
render modes (§9.3.6 `Tr` — stroked type keeps its outline, and the invisible
modes an OCR layer uses are marked rather than painted), the box a viewer shows
(§14.11.2 `/CropBox` — which sizes the page AND clips the marks outside it; a
media box with no area is the Letter sheet a page that states none gets) and
the page's own `/Rotate` (§14.11.1). A file's optional content is honoured
(§8.11 — the layers its default configuration turns off stay off, on `/OC … BDC`
marked content and on an XObject's own `/OC`, through an `/OCMD`'s policies).
An annotation the file gives no `/AP` is drawn from its own properties (§12.5.5
— Ink, Line, Square, Circle, Polygon, PolyLine, a text field's `/V` set in its
`/DA`, a free-text note's `/Contents` set in its `/DA` (§12.5.6.6), and the text
markups' `QuadPoints` applied to the words they cover). The
built-in metrics of the 14 standard fonts (§9.6.2.2) stand in where a file
embeds neither the face nor a `/Widths` array. A gradient the page paints with
a bare `sh` is read as the shape it covers (§8.7.4.5, function-based type 1
included), in the colour space the shading dictionary states; an axial one runs
the way its matrix carries it onto the page, and a shape it fills shows the part
of its axis the shape covers (§8.7.4.5.3) rather than the whole axis squeezed
across it; text filled with
one comes back in its colours rather than in black, and the loss report says
where the gradient's shape was flattened to a single colour.

**Output** — `convert('pdf')`, `convert('svg')` (a page-stack preview),
`convert('html')` (flowed, needs no fonts) — a workbook's HTML is Excel's window and
its SVG a picture of each sheet, whole (SpreadsheetML below) — `convert('md')` (GitHub-Flavored
Markdown), `convert('docx')` (write WordprocessingML back out) and
`convert('xlsx')` (write SpreadsheetML back out — spreadsheet input only). The writers are for normalization, sanitization,
in-browser editing, and round-tripping. The docx round-trip is semantic, not
byte-exact — text, tables, images, lists, links, headers/footers,
multi-section geometry, footnotes/endnotes (with the separator paragraphs
their band opens with, §17.11.11), charts and OfficeMath all write
back, and so do a paragraph's tab stops (§17.3.1.38) and its own rules
(§17.3.1.24 `w:pBdr`), and the page-number fields a running foot is written with
(§17.16.19 `w:fldSimple` — `PAGE` and `NUMPAGES`, so the second sheet does not
say it is the first). So do a paragraph's shading (§17.3.1.31 `w:shd`) and how
far its rules stand off it, its widow control and whether it keeps with the next
paragraph or keeps its lines together (§17.3.1.44, §17.3.1.14–15); a run's width
and character spacing (§17.3.2.43 `w:w`, §17.3.2.35 `w:spacing`), its kerning and
its ligatures (`w:kern`, `w14:ligatures`); a line break, as `w:br` rather than a
newline inside the text; a line spaced in lines, in the 240ths `w:lineRule="auto"`
counts; a table's indent (§17.4.65 `w:tblInd`); a drawing group (`wpg:wgp`); and a
section's page-number numerals (§17.6.12 `w:pgNumType`) and the way its lines run
(§17.6.20 `w:textDirection`). The document's settings write back too — headers of
its own for the even pages, a gutter at the head, `doNotExpandShiftReturn` and the
compatibility mode (§17.15.1) — and the styles part states the defaults the
writer leaves out, which Word would otherwise take from its own Normal template;
a document that leaves them to that template itself is written without them.
A list whose items sit together (§17.3.1.9 `w:contextualSpacing`) stays so: the
paragraphs of such a document name their styles, which the rule goes by. So do a
run's complex-script bold, slant and size (§17.3.2.2 `w:bCs`, `w:iCs`, `w:szCs`),
the document grid and the paragraphs that stand off it (§17.6.5, §17.3.1.32), a
tab to the middle or the far edge of the column (§17.3.3.15 `w:ptab`), a list
level's own tab stops and run properties, a symbol by its font and code
(§17.3.3.30 `w:sym`), a form checkbox as its field and the document's language.
So do a floating table's position (§17.4.57 `w:tblpPr`) and the cells a row skips
at its start (`w:gridBefore`), page borders, line numbering, the gutter, the rule
between columns, the page's background, picture bullets, an equation's own size,
the fonts, size and languages of the document's defaults, the font and size of
its default paragraph style, what its font table says of each font and the
document's title, author and dates; and of a drawing its place, its share of the
page, the picture, gradient or shadow it is painted with, the ends of its line,
the box its text goes on in, the curve its WordArt is bent through, and its place
in a line of text. What Word has nothing for is reported as a loss: a spreadsheet cell's
data bar, icon and sparkline, letters stacked in a cell, and a picture fill
repeated at a stated size; so are a font the document embeds, named and not
embedded, and a picture whose bytes are missing. Not written, and nothing you
would see: the names of a table's style and of its look.
A picture keeps how it is drawn into its frame — its crop
(§20.1.8.55 `a:srcRect`), its turn and mirror (§20.1.7.6 `a:xfrm`) and its
opacity (`a:alphaModFix`) — so a cropped picture read from Word and saved again
no longer comes back whole and squeezed into the frame its crop was sized for; a
fill and a line keep the opacity they are painted at (§20.1.2.3.1 `a:alpha`),
and a line its own dash pattern (§20.1.8.21 `a:custDash`). A run names its
font's family, and the font table says what kind of face that is (§17.8.3), so
a reader that lacks the family substitutes one of the same kind. A section
states where it must OPEN as well as where it begins: a
`w:type` of `oddPage` or `evenPage` (§17.6.22) survives the round trip and is
laid out as Word lays it out, printing the blank sheet it implies — charged to
the section that ends, not the one that starts. A drawing that states where on
the page it belongs is written back as
the `wp:anchor` that puts it there (§20.4.2.3) rather than flattened into the
text flow. No image part the format cannot show goes into the package: JPEG
2000 is not among the parts §15.2.14 admits, and is dropped with a loss that
names it rather than written as a hole. A page of a PDF, a deck or a sheet with a
side over 22 inches, the longest Word makes, is written 22 inches long there: what
stands on it keeps its size and place, what lies past the edge is off the paper, and
the loss names both sizes. A slide's table is written as a floating one on its own slide's page, with its columns' widths fixed. The xlsx round-trip preserves the grid — cells, styles,
merges, the print model, conditional formatting, sparklines, tables and embedded
charts — and is byte-stable across a read↔write loop. A chart is written back into the
cells it was anchored to (`xdr:twoCellAnchor`, `editAs` and all), or into those under
it where only its place in points is known, and a sheet keeps its default column width
and row height, so the two line up whatever program opens them. The formats of whole
columns and rows are written with them. So are the workbook's theme, its headers and
footers, whether notes and headings are printed, what it says of itself (title, author,
dates), its own table styles and a sheet that is nothing but a chart. Formulas are
written beside their results, those of an `.xls` too, with the way the workbook is worked
out and the other workbooks they read; a formula the file does not spell out (a data
table's, or one of an `.xls` that reads another workbook) is reported and its cell keeps
the result. Hyperlinks, the fonts inside a text and data validation are written as well; a link
whose address would run something (`javascript:`) leaves its words, and is reported. A
written workbook starts nothing: links to other programs (DDE, OLE), functions that ask
one (`RTD`, `CALL`) and macros are never written. A formula that needs one of them leaves
its result, a defined name leads nowhere, a conditional format or a validation is left
out, and all of it is reported. Functions that read the web when Excel works them out
(`WEBSERVICE`, `IMAGE`) and links (`HYPERLINK`) are the author's own and stay.
An `.xlsx` that is written again opens on the sheet it opened on, keeps its very hidden
sheets, its cell styles by name (an `.xls` too), its own properties and the data it carries for other
programs. A cell that was changed does not live on elsewhere in the file: charts, the
column names of tables and the texts follow the cells, and what Ream cannot read goes
back only while every cell is what it was. Filters, the order a range was sorted in, scenarios
and what a table says of its columns (totals, the formula a column is filled with) go back too,
but for what repeats a cell that has changed. A chart nobody changed goes back as the file had
it, with its colours by the theme and the look Excel offers for it; one that was changed is
written from what Ream draws, and what it lacks then is reported. What is protected stays protected, in an `.xls` that is written as `.xlsx` too:
the workbook, its sheets, their cells and the ranges left open, by the passwords they had,
of which a file holds only a hash. Pictures stand where they stood, held by the same cells,
with the part of them that is shown, their turn, their words and their link, and those of an
`.xls` as well. Of an embedded object only the picture is written. Comments keep their fonts,
their boxes and whether they are shown; a conversation is written as a comment that names who
said what, and reported. Shapes are written with their words, held by the same cells and
grouped as they were, a diagram as the shapes it is drawn with; the macros they run, the cells
their words come from, and effects Ream does not draw are left out and reported. Controls are
not written; each sheet reports how many of them it lost. What else a workbook has that Ream neither
reads nor writes (pivot tables, connections to data, maps to XML) is reported by name.

**Words no reader sees** — a page laid out for PDF or SVG can hold words that do
not show: under a shape or a picture drawn over them, past the edge of the paper
or the slide, or cut off by a text box or a table row of a fixed height. The PDF
keeps them in its text layer, where a search finds them, and each such page is
reported as a loss (`covered text`, `text off the page`, `text box`, `table row`)
that counts the words and quotes the first line, also where Word or PowerPoint
hides the same words: Ream cannot tell whether the author meant it. `strict`
refuses such a document. A spreadsheet's cells are the exception: text that a
fixed row height or a filled neighbour cuts off, as Excel cuts it, is not
reported. The PDF's text layer has it all, and so have Markdown, HTML and `.xlsx`.

**Stream filters the reader does not implement (§7.4)** — a filter it cannot
undo leaves that stream unread, and when the unread one is the cross-reference
the whole document is missing. Rather than carry a decoder for every filter
anyone might write, `Ream.parse(bytes, { filters })` takes one from the caller:

```ts
import brotliPromise from 'brotli-dec-wasm'; // ~200 KB wasm, browsers and workers
const brotli = await brotliPromise;
Ream.parse(pdf, { filters: { BrotliDecode: (b) => brotli.decompress(b) } });
```

On a server the runtime already carries one, so `brotliDecompressSync` from
`node:zlib` goes in the same slot. Brotli is RFC 7932's context-modelled
Huffman scheme over a 122 KB static dictionary, and a filter almost nothing
produces does not belong in every browser bundle — which is why this is a hook
rather than a dependency. Absent, or throwing, the filter is reported
unreadable by name rather than producing an empty document silently. FlateDecode, LZW, RunLength, ASCII85,
ASCIIHex, CCITT, DCT, JPX and JBIG2 need nothing supplied.

**The two PDF readings** — a
conversion cannot have both readings at once: words that move cannot agree with
rules that do not, so anchored artwork over reflowed text lines up with none of
it. The FILE decides which it gets. A paper is mostly LINES with a rule or two
between them and is read as a re-flowable document — paragraphs and tables in
reading order, from the structure tree where the file has one, and where it has
none, in the columns of PROSE the page was set in, with its running head and
foot kept out of the body, its blocks set side by side read down each on its
own, its ruled grids, its rows-on-the-same-stops and its tables across the
columns rebuilt as tables, its listings kept line for line, its figures kept
with their labels, and the lines it drew between blocks given to the paragraphs
they separate; what a form
field or a button writes still stands where the page placed it, over the box it
is written on.
A form or a
drawing is mostly MARKS (one form sets 28 numbered rows in 355 ruled boxes) and
is read as a page: every line stands where its glyphs stand, beside the artwork,
with no reading order, no paragraphs and no tables. The marks are counted
against the baselines on the MEDIAN page, so one plan folded into a report does
not make the report a plan; the reader records which reading it took and why.
There is no option to override it. A caller holding a `Uint8Array` cannot know
whether it is a paper or a form, so asking it to choose only moved the guess
outward — and left the choice the library actually makes untested, because
everything that measured it pinned the other one. Markdown, which places
nothing, reads a page kept only for its table's rules — or for letters the file
names no character for — as the document it is without them: a ruled estimate
comes back as its rows, its sums whole.

**Markdown (`convert('md')`)** — GitHub-Flavored Markdown, a flow medium like
HTML: no pagination, no layout, no fonts, zero I/O. It keeps what a document
*says* and drops how it *looks*. Kept: headings (Word's built-in Heading styles
known by their name, as Word knows them, and `w:outlineLvl`, falling back to a
`Heading N` / `Title` style id), bold, italic, strikethrough, ordered
and bullet lists with their real numbers and nesting (one that begins again right under
another is marked `1)` for `1.`, or it would be read as going on), tables as GFM pipe tables
with per-column alignment, hyperlinks (through the same scheme allowlist the
HTML writer uses), pictures, footnotes and endnotes as GFM footnotes, review
comments as footnotes attributed to their author, bookmarks as inline anchors,
and the text inside shapes. A spreadsheet opens each sheet with a heading
carrying its tab name — markdown has no pages to tell one sheet from the next
by, so `{ sheetNames: false }` is there for the bare tables — and every cell
whole and in its own column, however narrow the column a page cuts it to. Underline and super/subscript survive as `<u>` /
`<sup>` / `<sub>`, which GFM parses as inline html.

Dropped, each reported once in the loss report rather than silently: alignment,
indents, colour, font family and size, tab stops, page and column breaks,
headers and footers, charts, shape geometry, and math. A page break can be kept
instead — `{ pageBreaks: 'rule' }` writes the `---` thematic break a slide deck
wants, since the `.pptx` and `.ppt` readers mark each slide boundary with one
and it is the only structure a deck has. Merged cells flatten —
markdown's table is a plain grid — and a nested table flattens into the cell
that holds it. Pictures are inlined as `data:` URIs by default; pass
`{ images: 'link' }` to reference them under `./media/` and write the bytes
yourself, or `{ images: 'drop' }` to omit them.

**Password-protected Office documents (ECMA-376 §2.3, MS-OFFCRYPTO)**
- An encrypted `.docx` / `.xlsx` / `.pptx` is not a zip at all: the whole OPC
  package is ciphertext inside an OLE container. Given the password
  (`Ream.parse(bytes, { password })`, or `password` beside `to` in
  `createConverter().convert`) it is decrypted and read like any other
  document. Both schemes in the wild are supported — the **standard** one
  (Office 2007 and LibreOffice: AES-ECB under a key spun from 50 000 SHA-1
  rounds) and the **agile** one (Office 2010 and later: an XML descriptor
  naming its own hash and cipher, the package cut into 4096-byte segments with
  an IV each). `isEncryptedPackage(bytes)` says a file wants a password before
  the parse does, and each scheme carries a verifier, so a **wrong password is
  refused** (`WrongPasswordError`) rather than yielding rubbish. Decryption
  only — Ream never writes an encrypted package.
- A `.xls`, `.doc` or `.ppt` is encrypted in place, and opens with its password the
  same way: all three ciphers of the binary formats, the **XOR** one of Office 95,
  the **RC4** one with its 40-bit key (Office 97 and 2000, and LibreOffice), and the
  RC4 of the **CryptoAPI** (Office 2002 and later). A `.doc` of Word 95 does not.
- What Excel and PowerPoint lock with a password of their own, so that nobody is kept
  from reading it, opens without one, as it does there.

**WordprocessingML (§17)**
- Text, runs and the full style cascade (`docDefaults` → styles → direct formatting).
- Tables — auto / fixed layout, §17.4 border-conflict resolution, cell shading,
  vertical merge (over the end of a page too) and grid span, nested tables, **table styles** (`w:tblStyle` with
  conditional formats: banding, first/last row/column). A table's own
  `w:tblBorders` overrides its style one side at a time. Columns are laid out
  from the cells' widths (`w:tcW`) and the table's own (`w:tblW`) as Word lays
  them out, not from the grid it last saved (`w:tblGrid`); a width may be
  written as a percentage (`"100%"`) or with a unit (`"2in"`). A table's own
  cell margins beat its style's, side by side. A default paragraph style that says
  left and 12pt gives way to a table style's alignment and size, or to the document
  defaults', up to compatibility mode 14 or where the document says so
  (`overrideTableStyleFontSizeAndJustification`), as in Word. A table stands where
  Word stands it: its rules at the column's edge in compatibility mode 15, its
  cells' text there up to mode 14, where it or its style states an indent. One of
  an automatic width ends at the column's other edge, one in a cell takes the outer
  table's layout, and one read from right to left (`w:bidiVisual`) begins at the
  right. A table in a text box
  paints its shading and rules over the box's fill. A row of exact height keeps
  it on every page and is never split; what it has no room for is cut off, and
  reported. A row that holds a table breaks inside it. A floating table
  (§17.4.57 `w:tblpPr`) that does not fit is broken over pages from its place, as
  Word breaks it; in a section of several columns, where Word loses what runs past
  the foot, it is laid out in the flow instead. An "at least" row breaks only where its
  minimum fits, and its border takes room on top of that height, as in Word.
  In compatibility mode 15 a row the page breaks leaves no paragraph under
  widow control a lone line on either side, moving whole where it must; up
  to mode 14 it breaks line by line, as Word does. Heading rows (`w:tblHeader`)
  repeat on every page, with room left for them over a row that runs on, and in
  mode 15 stay with the row after them. A table in a section of
  columns runs on into the next column at that column's left.
  Automatic text colour turns white over a dark background, as Word turns it:
  the run's, the paragraph's or the cell's shading, or the text box's fill, at
  Rec. 601 luma below 59.77 of 255 (a gradient's is its mean colour's); under `'libreoffice'` at a linear luminance
  below 88, the page's own colour counting too.
- Lists and numbering (`abstractNum`, level overrides, lists that link to a list
  style), multi-level. A bullet set in a symbol face — Symbol, Wingdings — is the
  character the face draws; a level starts again where `w:lvlRestart` says
  (§17.9.11), and where that names the level just before it, itself or a deeper
  one, Word prints no number and Ream keeps it; items that ask for contextual spacing (§17.3.1.9 `w:contextualSpacing`) stand
  line to line in the body, a table cell, a header or a footnote alike; and the
  tab after a marker, like any tab past a paragraph's own stops, falls on the
  document's grid (§17.15.1.25 `w:defaultTabStop`).
- Sections — per-section page size and orientation, headers and footers (a
  pair for the even and the odd pages, `w:evenAndOddHeaders`, and a first page
  of its own), **multi-column layout** (`w:cols`), and **lines that run down the
  sheet** (§17.6.20 `w:textDirection` `tbRl` / `btLr` — the text turned a
  quarter, the header and footer left across the sheet, as Word sets them; East
  Asian letters, which Word stands upright there, as in such a cell or box, lie on
  their side with the others, and that is reported as a loss). A
  continuous section goes on under the one before it, whose columns it evens
  out; up to compatibility mode 14 it starts a new page where that page holds a
  footnote, as in Word. The page they share has the header, footer and margins
  of the section it began in. A `nextColumn` section with as many columns as
  the one before it, two or more, on the same paper, begins in the next
  column in every mode, and any other on a new page; under
  `layoutProfile: 'libreoffice'` each begins on a new page.
- **Hidden text** (§17.3.2.41 `w:vanish`, stated or by a style) is left out of
  the PDF, its text layer, SVG, HTML and Markdown: runs, whole paragraphs with
  their spacing and numbers, and table rows that say they are hidden
  (§17.4.20). As in Word, a list still counts a hidden item, a note whose
  reference is hidden is still printed, and a paragraph whose mark alone is
  hidden runs on into the next. Converted to `.docx`, a document keeps its
  hidden text, still hidden.
- **Hyperlinks** — external (clickable PDF annotations, an `<a>` in HTML and SVG)
  and internal: bookmarks become named destinations / `#`-anchors. In PDF, HTML, SVG and
  Markdown a link leads to `http:`, `https:` and `mailto:` addresses only. One to a file
  (`file:`, or a path beside the document) and one that would run something
  (`javascript:`) keep their words and are reported, so `strict` stops at them. A written `.docx` keeps
  a link to a file as well, and none that would run something. A PDF link's
  address is written as the 7-bit ASCII URI §12.6.4.7 asks for: an IDNA host and
  percent-encoded UTF-8. Its description reads as written, in any script and in
  right-to-left order.
- **Fields** — `PAGE`, `NUMPAGES`, `SECTIONPAGES` and `SECTION` print the real
  numbers wherever they stand: a header or footer, the text, a table, a text box
  or a note. A page's number is in the numerals its section names (§17.6.12
  `w:pgNumType w:fmt` — front matter in roman, a body that starts again at 1) or
  in those a switch asks for (`\* roman`, `\* Ordinal`, `\# 000`). A locked field
  (`w:fldLock`) keeps its stored result in the text. Any other field, `PAGEREF`
  among them, prints the result stored for it.
- **Laid out the way Word sets it** — each rule measured in Word for Mac. A line
  stands as tall as Word sets its faces: the face's hhea line, or its typo line
  where it asks for that, the tallest ascent and the deepest descent on the line
  taken apart, a list marker adding its ascent, a picture standing on the
  baseline. A line of exact height stands its baseline four fifths of the way
  down, whatever its faces. Two paragraphs stand the larger of their spacings apart, not the
  sum, and a space before is dropped at the head of a page or column where Word
  drops it; automatic spacing is 14pt in every compatibility mode, whether the
  paragraph asks for it or its style, and none between the items of a list. Under
  `w:doNotUseHTMLParagraphAutoSpacing` the two spacings add up and the stated one stands
  for an automatic one. A paragraph's
  first and last lines never stand alone (§17.3.1.44 widow control), a heading
  goes to the next page with what it heads (`w:keepNext`), and a paragraph asked
  to stay whole does (`w:keepLines`). A table's horizontal borders take the room
  they are wide, and a Word 2010 table (compatibility mode 14 and earlier) stands
  out by its first cell's margin and reaches past the right one by its last
  cell's. Each page sets its body below the header and
  above the footer it shows, and a page break typed on a line of its own stays
  on the page it ends.
- **Footnotes and endnotes** — notes at the bottom of the page their reference
  stands on, in the text or a table cell (a row a page breaks takes its notes
  with each piece), behind the document's own separator paragraphs (Word's
  rule when the settings name none). A note with no room left under its line
  goes on to the next page, under the continuation separator, as Word carries
  it — under the separator itself in compatibility mode 15, as Word 2013 on
  does; endnotes after the body, behind the endnotes' own separator paragraph
  (kept with the first note) and the continuation separator on each page
  they go on to — over the first column only, and in mode 15 taking none of
  the page's room, so the notes run below the margin by its height. A note
  carried on that fills a page leaves the text none of it, and the line whose
  note goes on ends the body there, in a table cell too, where the row breaks
  under it. In a section of columns the notes stand as the document's
  Word sets them: under each column, at its width, up to compatibility mode
  14; in one band across the foot of the page, under every column, set in
  columns of their own (`w15:footnoteColumns`) and balanced, in mode 15,
  where a note the page cannot hold whole takes the rest of it below the
  least body that keeps its line, and the endnotes stand apart under the
  body's balanced columns.
- **Text effects** — the fill of a run's letters (`w14:textFill`), over its text
  colour, with its transparency, and the line round them (`w14:textOutline`), as
  Word prints them; letters may have the line alone. A gradient is drawn in its
  mean colour and a dashed line solid. Glow, shadow, reflection and 3-D are not
  drawn.
- **Review comments** (`w:commentReference`) — a bracketed superscript marker in the
  text and a "Comments" section after the body with each comment's author, date and
  content (PDF and HTML). Reply threads and resolved state come from
  `commentsExtended.xml` (replies nest under their parent, resolved threads are
  flagged); the commented range (`w:commentRangeStart/End`) is highlighted; author
  identities resolve from `people.xml`. As an opt-in, comments can also be emitted as
  native PDF sticky-note annotations (`commentAnnotations`, interactive output only).
- **SmartArt** — the diagram's own parts (`data`, `layout`, `colors`,
  `quickStyle`) are laid out by the same engine the deck reader uses, so a
  document that cached no drawing renders rather than degrading; where a
  pre-rendered drawing (`diagrams/drawing#.xml`) is present it is used directly.
  A picture put into a node is drawn in it either way, and its words take their
  look from the diagram alone, not from the document's defaults.
- Inline and floating images (PNG / JPEG / JPEG2000 / GIF / **TIFF** / **BMP** —
  baseline TIFF 6.0 and Windows bitmaps are decoded to samples, since PDF has no
  filter that carries either; a BMP is read at every depth from one bit to
  thirty-two, run-length and bit-field forms included),
  including **legacy VML pictures** (`<w:pict>` / `<w:object>` — ActiveX and
  OLE-object previews, images from older Word); floating drawings
  (`wp:anchor`) render outside the text flow — wrap-none (incl. `behindDoc`,
  which Word reads beside no other wrap) for watermarks/stamps/text boxes, and
  side wrapping (`square`/`tight`/`through`) where the body text flows around
  the exclusion area, on **both sides** of it where the drawing leaves room and
  between two of them, each line holding what its indents and the drawings'
  stand-off leave, the lines before the drawing's own paragraph included. A line
  whose first word fits in no room beside them goes below; up to compatibility
  mode 14 the word is cut in the one room beside a square drawing, as in Word. Text
  wrapped **above and below** a drawing (`topAndBottom`) leaves it the lines it
  would touch, wherever across the column it stands. In compatibility mode 15 a
  drawing the text wraps around, placed from its paragraph or line, stays between
  the page's top and bottom margins; one with text at its sides that would stand
  over earlier lines for that goes to the next page with its paragraph, as in
  Word (in LibreOffice, only where those lines have no room beside it). A line
  break that clears drawings (`w:br w:clear`) goes on below them, or in the next
  room that reaches the edge it names. A
  drawing anchored to a paragraph that breaks to a new page goes with it. A drawing
  that is **turned**, or whose effects reach past its edges (`wp:effectExtent`),
  is aligned, held on the page and wrapped around by the box Word gives it, which
  in a `.docx` depends on the compatibility mode. Text that **hugs** a drawing
  (`tight`, `through`) goes along its outline, line by line, and into the gaps of
  one it goes `through`: the outline the file states (`wp:wrapPolygon`), as in
  Word, or, under `'libreoffice'`, the one the shape draws. A drawing
  **in front of the text** hides what stands under its fill, as in Word: body text,
  tables, notes, frames and the header; a header's own drawing stays under the
  body's text. A clear fill shows the words through it. The hidden words stay in the
  PDF, and whole in Markdown, HTML and .docx; those that can no longer be read are
  reported as a loss. The text of the page goes round what is anchored in its
  **header or footer** as well, wherever on the page that stands; the text of the
  header goes round it from compatibility mode 15 on, and runs under it before, as
  in Word (in LibreOffice, round frames and floating tables only). Drawings and
  floating tables that **may not overlap** (`allowOverlap="0"`, `w:tblOverlap`,
  `o:allowoverlap`) stand beside or under each other, where Word sets them. A drawing
  **anchored inside
  a table cell** is placed against the cell (or against the page, where
  `layoutInCell` is off and the document is of Word 2010 or before), on the page its
  paragraph is on where the row breaks. The cell's text goes round it, and the row is
  tall enough to hold it. A picture, a chart, a shape or a group alone in its
  paragraph there is as tall a line of the cell, and goes to the next page whole. A
  picture's **washout**
  and any other brightness and contrast (`@gain`/`@blacklevel`, `a:lum`) change
  its colours in PDF, SVG and HTML by the rule Word prints them by; for a JPEG in PDF/A-2
  and -3, and for a JPEG 2000, a white or black veil stands in. Its two tones, its greys, its
  black and white and its opacity (`a:duotone`, `a:grayscl`, `a:biLevel`, `a:alphaModFix`, VML's
  `@grayscale` and `@bilevel`, and those of a `.doc`) are drawn in every one of the three; one colour
  changed for another (`a:clrChange`) only in an EMF or WMF, and told of in a photograph. HTML shows the picture
  cropped, turned, mirrored, coloured and as see-through as it is in the file. A crop
  that goes past the picture's edge leaves that part of its frame free, in DrawingML, in VML
  and in a `.doc`. A picture that
  fills a shape stands in it in HTML too, stretched, cropped or repeated. A turned shape
  takes the room it reaches over in HTML, and its words turn with it, run down or up, or stay
  upright, as the file says; words that do not wrap make their box as long as they are. What HTML and
  Markdown leave out is told of, once for each kind: in Markdown an EMF or WMF picture
  and one that fills a shape, one behind the pages, and one of a format no browser shows or whose
  bytes the file does not hold; so is a JPEG 2000, which they and SVG keep as it is. A TIFF
  is a PNG in all three.
  A header's or footer's drawing is placed as a body drawing is, against what
  its anchor names: the page, the margin, or the inside or outside margin by
  the sheet's parity.
- **WordArt and text watermarks** — of the old kind (VML `v:textpath`, which
  Word's own Design > Watermark still writes) and of DrawingML
  (`a:prstTxWarp`): the letters stretched until they fill the shape, one line or
  several at one scale, in the shape's place, behind the text or in front, turned
  and mirrored, in every type of header, with the fill, the opacity and the
  outline the shape states. An old one's gradient is drawn in its mean colour,
  and a picture its letters are filled with in black, as Word prints them. An old
  shape type is bent as the DrawingML preset of its name. On an arch, a circle or
  a button (`textArchUp` and its like, `o:spt` 144 to 147) the letters keep their
  shape and stand along the path: a .docx's as Word sets them, made smaller until
  they fit in the box, an old one's as large as fills the path. The `Pour` forms
  (`o:spt` 148 to 151) are set straight.
- **Metafiles** — EMF (MS-EMF) and WMF (MS-WMF), the format Word writes for
  anything it draws itself: an embedded workbook's preview, a legacy clipart,
  an ActiveX control's face, an equation. The records are played through their
  own device context — pen, brush, font, current point, window/viewport and
  world transform — and what an EMF's frame takes in fills the picture's box, whatever
  part of it is drawn on. They are drawn as paths and text: lines, polygons, polylines,
  Béziers, rectangles, ellipses, path brackets, brush blits and both text
  records, and the bitmaps blitted into them — a mask alone as its AND leaves it,
  and the mask-then-picture pairs (AND with OR, or AND with XOR as an icon is
  drawn) as one picture with the mask's transparency. Its words are set in the font the
  metafile names, or its substitute, as far apart as its records say and as wide as the
  picture is stretched, and the signs of a formula MathType sets in faces of its own (MT
  Extra, MT Symbol, Fences) are the signs, not the letters at their codes. In the flow,
  floating, in a header, inside a cell, or inline in a line of text. HTML holds one as an
  `<svg>` of the same drawing, its words as text and its alternative text with it, and one
  shown many times is written once; there one that fills a shape is left out, and told of.
- **Drawings in a line of text**: a shape, a group, a chart or a diagram inserted in
  line stands in the line as a picture does, between the words and tabs beside it, as
  tall as Word makes that line, raised or lowered with its run and clear of the room
  its shadow or glow asks for.
- **Text boxes chained** with `wps:linkedTxbx`: what overruns one box continues
  in the next of its chain. Any other box **cuts text it has no room for**, as Word
  does, between its top and bottom insets and at its sides. The words stay in the
  PDF behind the cut, and in Markdown, HTML and .docx they stand whole; lines that
  can no longer be read are reported as a loss. Text in a font that Ream has
  neither a face nor a metric twin for is left whole, since the letters that stand
  in may take more room than the font's own. A box that does not wrap its text is as
  wide as its longest line. A box sized as a share of the page or its margins takes
  that size, and a locked canvas is drawn as one picture, its words at the scale of
  its shapes and apart from the document's styles. Shapes inside a text box are
  written to `.docx` as such a canvas, the form Word keeps them in, and its other
  drawings stand in its lines. A legacy VML box keeps its
  insets, its anchor, its vertical text and the size it is fitted to, its gradient
  runs as Word prints it, and its shape type is drawn by the values it is adjusted to,
  whether the document defines the type or names it by its number alone.
- Tracked changes (`w:ins` / `w:del`), read as accepted: what was inserted is text
  like any other, what was deleted is left out, a table row too, and nothing is
  reported. A paragraph whose mark was deleted runs into the next one, whose
  properties the two have, as Word joins them: a list counts no item that is gone,
  and a section whose break was deleted is part of the next.
- Reads both **Transitional and Strict** (ISO 29500) packages; block-level
  content controls (`w:sdt`) flow through.
- **Legacy `.doc`** (Word 97–2003, and Word 6.0/95) — the binary `WordDocument` stream inside the
  OLE2/CFB container is read for its **text and formatting**: the FIB locates the
  piece table (the CLX), whose pieces — 16-bit Unicode or 8-bit Windows-1252
  ("compressed") — are stitched back into the document text and split into
  paragraphs, while the CHPX and PAPX runs (located through the `PlcfBteChpx` /
  `PlcfBtePapx` bin tables and decoded from their sprms) carry **bold / italic /
  underline / font size / font / colour / highlight / shading** onto each run and **alignment / indentation /
  spacing before and after, automatic and contextual too / line spacing (a multiple of a line, at least or exactly a height) /
  keeps / tab stops** onto each paragraph, over what their **styles** give them (the
  STSH: paragraph and character styles along their bases, down to the default
  fonts the document names; the fonts by name from the `SttbfFfn`, slot by slot).
  **Page, column and line breaks** and a paragraph set to start a page break where
  Word breaks them. **Sections** come from the `PlcfSed`: each starts where it says
  — a new page, an odd or even one, the next column or the page in hand — on its
  own paper size, inside its own margins and gutter, in its own columns with the
  rule between them, its lines level or down the sheet. **Tables** are reconstructed too — the in-table paragraphs
  (marked by the `fInTable` / `fTtp` PAPX flags, cells delimited by the `0x07`
  cell mark, a cell holding as many paragraphs as come before its mark) become a
  row-and-cell grid laid on the cell edges of every row, so a cell that spans
  columns in one row only keeps its span, with **per-cell borders, horizontal and
  vertical merges, vertical alignment and turned text** (the table definition's `TC80` array),
  **per-cell background shading** (`sprmTDefTableShd`'s `cvBack` fill), **repeated
  header rows**, rows that may not break and **row heights**, the cell padding and
  the table's indent — and **inline images**
  are extracted (the
  picture character's CHPX points at a PICF in the `Data` stream; its BLIP — a
  raster, or an EMF/WMF metafile unpacked from its deflated header — is pulled out
  and sized from the PICF), as are **floating pictures** (the `PlcfSpa` anchors
  joined to the OfficeArt drawing: a raster or a metafile placed and wrapped as
  the anchor says), **autoshapes** (their shape type drawn as Office draws it, by
  the values it is adjusted to, or a freeform's own path; a solid, picture or shaded fill, the last mixed
  and folded as Word prints it, the outline
  with its dashes and arrowheads, turned and mirrored, white and a black
  three-quarter-point line where the shape leaves them unsaid) and **text boxes**
  (the story their `lTxid` names among the text boxes' text, set in by the box's
  insets, a chain of linked boxes running one into the next), with **groups**
  laying their members, a chart among them, out in the group's own coordinates, turned and mirrored as one piece. **Fields** resolve to their cached
  result — the field code (`REF`, `DATE`, …) is dropped and the stored result text
  kept — but for `PAGE`, `NUMPAGES`, `SECTIONPAGES` and `SECTION`, which count the
  pages, restarting and in the numerals each section asks for. Each section's
  **headers and footers** are lifted from the `PlcfHdd` stories — a first page's
  own, even pages' own, and "same as previous" taken from the section before.
  **Footnotes and endnotes** come from their stories (`PlcffndRef` / `PlcffndTxt`,
  `PlcfendRef` / `PlcfendTxt`): each reference where the text makes it, a note
  with a mark of its own printing the mark and taking no number, as Word numbers
  them, in the numerals the section names (`sprmSNfcFtnRef` / `sprmSNfcEdnRef`;
  else 1, 2, 3 and i, ii, iii), under the separator the file keeps for them.
  **List items** (`sprmPIlfo` / `sprmPIlvl`) render with their resolved **number
  format** — a real "1." / "a)" / "iii." or the bullet glyph, from the `LST` /
  `LVL` / `LFO` tables — ended by the tab, space or nothing their level asks for,
  set in the paragraph mark's font with the level's own over it, and indented
  where the level puts them (its indents over the style's, the paragraph's own
  over both); a markdown list nests by their levels.
  **Tracked changes** are read as accepted, as in a `.docx`: deleted text
  (`sprmCFRMarkDel`), deleted paragraph marks and deleted table rows are left out.
  So an old `.doc` renders to PDF/SVG/HTML and re-writes to `.docx`. Its WordArt
  and its text and picture watermarks are drawn as a `.docx`'s are. Comments, a shape's
  shadow and 3-D, a path built from shape formulas and Mac PICT pictures
  are not read (re-save as `.docx` for full fidelity) — the
  drawn objects left out are counted in the loss report. A **Word 6.0 / Word 95**
  `.doc`, the binary format before Word 97, is read the same way — its one-byte
  sprms, eight-bit text in the code page of each run's font (a Cyrillic word in
  Windows-1251 beside a Latin one), styles, tables, inline pictures, sections and
  headers — but for its drawing objects, its automatic paragraph numbering and
  its footnotes and endnotes, which the loss report names.
  The shared CFB reader
  (`src/core/ole`) is the same keystone `.xls` uses.

**SpreadsheetML (§18)**
- Grids, shared strings, number formats and dates (incl. the 1904 date system).
- **Measured against Excel itself** — its own PDF of a probe workbook built for each
  question, and the absolute positions it writes beside every anchored drawing.
  Columns are counted in the Normal font's digit as Excel counts it: a Chinese,
  Japanese or Korean face's is a pixel more than its half-width figure (宋体 12 is
  9px). A column no `<col>` covers and no `defaultColWidth` sets is `baseColWidth`
  digits and padding, rounded up to Excel's step of eight pixels (Calibri's 64px). A
  colour's `tint` is worked as Excel works it, in the Windows HLS model, on a theme,
  `rgb` or indexed colour alike; a workbook with no theme part takes the Office 2023
  colours Excel starts from. A number is shown as Excel shows it: General fits the
  column's room to at most 15 significant digits, rounded or in scientific notation,
  and fills the cell with `#` when no way of writing it fits; a format gets as many
  places as it asks, the digits past a double's fifteen written as zeros. A custom
  format is laid out as Excel lays it out, read back cell by cell from Excel for Mac:
  the minus sign stands before the whole cell, text between digit placeholders keeps
  its place, and the decimal point is always written. A fill (`*x`) fills the cell,
  and `?` and `_x` blanks hold the room of what they stand for. A text cell shows
  through its format's text section, and a value no section admits is `#`. Text a
  column is too narrow for is cut by the cell's box, not shortened: the page holds
  the whole of it under a clip, as Excel's own PDF does, and shows its start, its
  middle or its end as the cell is aligned left, centred or right.
- **On a screen — HTML and SVG — a workbook is what Excel's window shows**, not its
  printed pages: every visible tab, an empty one too; one grid a sheet, all of its
  columns at full size; no print area, repeated titles, page breaks, printed headings
  or centring; text running on across the row; the drawings over the cells where they
  are anchored; the window's gridlines where `showGridLines` asks for them, on every
  edge no border claims and no fill covers; every noted cell flagged with Excel's
  red corner, purple for a threaded comment. HTML makes each tab a
  `<section data-sheet>` under its name, with its rows as high as the sheet says, a text
  with no room in one cut at whole lines, and shows a note on hover; SVG draws each
  sheet whole on a page as large as what is on it, every glyph from its face's own
  outline with the words laid over it unseen for search and selection. PDF is the
  printed pages, by the print model below.
- **Sheets that read from the right** (`rightToLeft`) — the grid, each cell's left
  and right borders and the drawings turn round as Excel turns them (a right arrow
  still points right), and on paper the sheet meets the right margin. A cell's text
  keeps the side its alignment names, and General aligns text by its first strong
  character on any sheet.
- **Legacy `.xls`** (BIFF8, Excel 97–2003) — the binary `Workbook` stream inside the
  OLE2/CFB container is read into the same grid model, so an old `.xls` renders to
  PDF/SVG/HTML and even re-writes to `.xlsx`. Cell values, structure (sheets, shared
  strings, merges, column widths, custom row heights, frozen panes, groups of rows and
  columns, a tab's colour, the zoom, the 1904 flag),
  **styling** — fonts, fills,
  borders, number formats and alignment from the FONT/FORMAT/XF records, with colours
  resolved through the BIFF colour palette, those of a cell that holds nothing and of
  a whole row or column included — **embedded pictures** (from the
  Office-Drawing/Escher BLIP store, metafiles included), **embedded charts** (the
  BIFF chart substream, plotted from the worksheet cells its AI records reference, with
  the shapes and pictures drawn over them)
  and **drawing shapes** (autoshapes + text boxes, from the Escher shape records and
  their TXO text) are read — drawn by their shape type and the values it is adjusted to,
  or by a freeform's own path, filled and lined in the shape's own words or in the
  workbook's defaults, with their words in the workbook's fonts, as many lines as the box has
  room for (the rest are in the text of a PDF alone), turned and mirrored as the file
  says, each placed and
  sized on the sheet's own columns and rows, since a `.xls` drawing anchors to cells,
  and a grouped shape through the group that anchors it. The loss report names, sheet by
  sheet, what is not drawn: form controls, a picture whose
  image cannot be read, a ground with a pattern, a freeform whose path
  cannot be read — plus **cell hyperlinks** (the HLINK record's URL moniker), the **page-setup
  print model** (orientation, scale, fit-to-page, margins, gridlines, centering,
  header/footer and manual page breaks), **defined names** (ranges, constants and
  formulas, the print area and repeated titles, from the NAME records; a name that
  points into another workbook is left out), **cell comments** (the
  Note record's author + the text-box text; the box of one that is shown is on paper only
  where the page setup prints notes), **data validation** (the rule type,
  its ranges and formulas, and a `list` rule's in-cell dropdown) and **conditional
  formatting** — the rules that compare a cell or work out a formula, with the font,
  rules, number format and fill a match takes, and what Excel 2007 added in records of
  its own: colour scales, data bars, icon sets, top and bottom tens, averages,
  duplicates, and the colours of the theme. The loss report counts the rules it cannot
  read and says why.
- The print model — gridline suppression, print area, fit-to-page scaling, repeated
  print titles, manual page breaks, horizontal/vertical centering, and **column-band
  pagination**: a sheet wider than the page (and not fit-to-width) splits across
  pages, all rows of the left columns first, then the next band ("down, then over"),
  honouring manual column breaks — instead of being squeezed onto one page width. The
  title columns of a sheet stand before each later band, as its title rows over each page.
  A row that grows with its text grows to 409.5 points, as in Excel, and shows the lines
  that fit.
  Printed row and column headings shrink with a sheet the print scale fits; a chart
  sheet prints landscape unless it says otherwise, its chart filling the page.
  A workbook with a password to open is refused with an error that says so.
- **Text wider than its cell** — in PDF, SVG and HTML it runs on over the empty cells
  beside it, to the side its alignment points (both sides where it is centred), over
  their fills and without the upright rules it crosses, and stops at the first cell
  that holds something, as in Excel; where a cell's text wraps, a word too long for it
  is broken; `centerContinuous` centres a text across the
  empty cells that say the same. A number too wide shows as `#`. A PDF's page cuts
  such a text, and a merged cell, at its edge, and the next page goes on with it, as
  in Excel; past the last used column it makes as many more pages as the text needs,
  except on a sheet fitted to its pages. On a page or in an SVG such a text ends with
  its 1024th letter, as in Excel, and the rest is reported as a loss. Words that run
  into the print area from a cell beside it are printed as far as they come. `fill`
  alignment shows the text once instead of repeating it.
  In `.docx` output the cells a text runs over are joined where they have no fill or
  rules of their own.
- **Frozen panes** round-trip through the writer and become sticky header rows /
  columns in HTML output. They do not affect PDF — in Excel freezing is a view
  setting that does not print (the printed repeat is the print titles above).
- **Conditional formatting** — the highlight rules: `cellIs` (compare to a constant, a
  cell or any other formula, the way `=A1>B1` compares: text is more than a number),
  `top10` (top/bottom N or N %), `aboveAverage` (mean, optionally shifted by N
  standard deviations), `duplicateValues` / `uniqueValues` (value frequency across
  the range, numbers by value and text case-insensitively) and the text tests
  (`containsText` / `notContainsText` / `beginsWith` / `endsWith`); plus the
  visual encodings `colorScale` (2/3-stop gradients), `dataBar` (in-cell bars, with
  the axis, border and colours below zero Office 2010 gave them) and `iconSet` — all
  twenty sets, drawn in Ream's own shapes: traffic lights, arrows, signs, symbols,
  flags, ratings, quarters, stars, triangles and boxes, and icons picked one by one.
  The cross-cell rules resolve against the
  range's value extent. Also `expression` — an arbitrary formula evaluated per cell
  by a built-in formula engine against the workbook's cached values (no
  recalculation): over 180 functions (logic / info incl. `IFS`/`SWITCH`/`XOR` and the
  `IS*` family; the math, trig and exponential set; the `SUM`/`COUNT`/`MEDIAN`/
  `SUMPRODUCT`/`STDEV`/`VAR`/`PERCENTILE` aggregates and the `COUNTIF(S)`/`SUMIF(S)`/
  `AVERAGEIF(S)`/`MINIFS`/`MAXIFS` predicates; text incl. `TEXT`; date / time incl. working
  days; loans; the `MATCH`/`INDEX`/`VLOOKUP`/`HLOOKUP`/`XLOOKUP` lookups, `ROW`/`COLUMN`,
  `OFFSET` and `INDIRECT`), sheet-qualified references (`Sheet2!A1`),
  whole columns and rows (`A:A`), defined names, inline array constants (`OR(A1={1,3,5})`), conditions
  over ranges in `SUMPRODUCT` and the per-cell relative-reference shift. The results are Excel's: a number
  is rounded and compared at its fifteen digits, and the days of early 1900 are counted as Excel counts
  them. A construct genuinely beyond a deterministic per-cell
  predicate — a 3-D reference, one to another workbook, a dynamic-array / `LAMBDA` idiom, or a
  function that is not there (`RAND`, `AGGREGATE`) — evaluates to an error, so
  the rule does not paint rather than misrender, and is reported as a loss that names
  the construct. The rules about blanks and errors are read as the formula they carry.
  And `timePeriod` (today / this-week / last-month … windows). Both stay deterministic:
  `timePeriod` and `TODAY()`/`NOW()` read an explicit reference date you pass as `now`
  (never the system clock); without one those clock-relative rules don't paint and are
  reported, so `strict` refuses such a workbook until you pass `now`. So it is with the
  date and the time a header or footer prints (`&D`, `&T`, in UTC), and with the workbook's
  name (`&F`), which is the `fileName` you pass. Where
  several rules hold for a cell their formats are put together, and what two of them name
  is the first one's; a rule that says "stop if true" keeps the later ones from the cell,
  as in Excel. A data bar or icon applies on top. Rules the 2009 extension carries in `<extLst>` (`x14:cfRule` —
  a child `<xm:sqref>`, `<xm:f>` formulas and an inline `<x14:dxf>`) are read
  beside the ones the base schema declares. A cell with a format and no value is
  blank to a formula, and counts for nothing in a scale, a bar, an icon set, an
  average or a top ten; `cellIs` compares it as 0 with a number and as `""` with text.
- **Formulas** — a cell shows the result its file stores. A program that writes formulas
  without calculating them stores 0 or nothing; such an `.xlsx` (one that asks for
  `fullCalcOnLoad`, that names no version of Excel's calculation, or a cell without a
  result) is worked out as it is read, with the engine described above, and its charts,
  Markdown and written `.xlsx` have the results too. A formula the engine cannot work out keeps
  what is stored and is reported (`formulas`), never guessed; `TODAY()` takes `now`.
- **Sparklines** — per-cell line / column / win-loss mini charts, including
  cross-sheet data ranges and blank-cell gaps.
- **Excel tables** (`xl/tables`) — drawn in the style they name: the sixty styles Excel
  builds in (TableStyleLight1…21, Medium1…28, Dark1…11, from the standard's own
  `presetTableStyles.xml`) and the ones a workbook defines in `<tableStyles>`. Each
  region is laid over the table in §18.8.41's order — the whole table, column and
  row stripes, last and first columns, header and total rows, their corner cells —
  with its fill, weight, colour and rules; stripes run through the data rows only.
  The cell's own formatting stays on top, and its text takes the table's colour only
  where its font names its colour as the Normal style does. **Structured references**
  (`Table[Column]`, `[#All]`, `[#Data]`, `[#Headers]`, `[#Totals]`, `[@Column]`,
  column ranges) evaluate in conditional formatting — a rule's formula, a colour
  scale's, data bar's or icon set's stops — and so does a defined name that is
  itself a formula.
- **Pivot tables** (`xl/pivotTables`) — Excel caches the pivot's output cells in the
  sheet, so the grid renders as data; on top of that Ream applies the named pivot
  style (`pivotTableStyleInfo`) — banded rows and a styled header — and emphasises
  grand-total / subtotal rows. The pivot is not recomputed from its cache.
- **Data validation** (`<dataValidations>`) — a `list` validation paints an in-cell
  dropdown affordance (a small button + ▾ at the cell's right edge) on every cell of
  its range, in PDF and HTML; the constraint, its formulas and the input/error
  prompts round-trip through `convert('xlsx')`.
- **Slicers** (`xl/slicers` + `xl/slicerCaches`) — a slicer panel renders as a
  captioned button box after the grid (the way chart frames do). A native-table
  slicer fills its buttons from the referenced table column's distinct values and
  highlights the items the column's autofilter keeps; an OLAP/pivot slicer whose
  items live in a pivot cache degrades to a caption-only box.
- Charts, **pictures and shapes** anchored to the sheet (the worksheet drawing part)
  stand where they are anchored, over the cells — a picture keeps its bytes and shows the
  part of it its crop leaves (`a:srcRect`; in an .xls its `cropFrom*` properties), and
  leaves the frame free where that goes past the picture's edge; what an `.xlsx` says it
  shows (`descr`) is its text for who does not see it, and its link (`a:hlinkClick`) is
  followed by a click on it; one the file only names, outside of itself, is reported; a shape
  its preset/custom geometry, fill, outline, text body and `a:xfrm` rotation/flips
  (reusing the DrawingML shape readers); a line, an arrow or a connector (`xdr:cxnSp`)
  its path and its arrowheads. One that is hidden is left out. All three anchor kinds place a drawing:
  `twoCellAnchor`, `oneCellAnchor` and `absoluteAnchor`, counted in the grid's own
  column unit, a hidden row or column taking no room; a group (`xdr:grpSp`) maps its
  children, charts and pictures as well as shapes, through the group's own coordinate space,
  and turns and mirrors them with itself. On paper each page shows the
  part of every drawing over its own rows and columns, cut off where they end — a
  chart across a page break prints in two pieces, a drawing in the print titles
  repeats, nothing outside the print area prints, and the rows a drawing reaches
  print, with the page breaks among them, whether or not their cells hold anything.
  A drawing marked `fPrintsWithSheet="0"` shows on a screen only.
- **SmartArt** — the pre-rendered drawing (`diagrams/drawing#.xml`, the `dsp:`
  namespace) the file caches, with each label in the rectangle the diagram sets
  aside for it and the pictures its nodes are filled with. A sheet's diagram
  without one is not laid out, and is reported.
- **Cell hyperlinks** (`<hyperlinks>`) — an external `r:id` resolves to a URL and the
  covered cell becomes a clickable link (PDF `/Link` annotation, an `<a>` in HTML and SVG).
- **Header/footer text** (`<headerFooter>`) — Excel's `&`-code mini-language (`&L`/`&C`/
  `&R` regions, `&P`/`&N` page-number fields resolved per page, `&A` sheet name,
  `&B`/`&I` bold/italic, `&"Font,Style"` the face, its style named in any language of
  Excel's) renders in the page margins; what names no font is in the workbook's Normal
  one.
- **Cell formatting details** — **in-cell rich text** (a text built from several
  `<r>` runs renders one document-model run per run, each with its own
  bold / italic / one line under it or two / colour / size / super- or sub-script); **text in a
  symbol font** (a Wingdings `ü` is the tick it draws, and Symbol's `a` is α, in
  every output); **hidden zeros** (`showZeros="0"`: a cell of nought is blank); **wrapped
  text** (`wrapText` cells keep their full text and wrap to the cell, growing the
  row); **indent** (`indent` — three spaces of the Normal font a level, from the side
  the cell is aligned to); **non-solid pattern fills** (gray / hatch
  patterns blend foreground over background to a representative solid) and
  **gradient fills** (summarised to the mean of their stops); **diagonal cell
  borders** (up / down strokes across the cell); **text rotation** (`textRotation`,
  PDF, SVG and HTML: 1 to 90 degrees up, 91 to 180 down, and 255, letter under letter,
  placed, wrapped and cut as Excel does, with a cell that has a ground or a rule leaning
  with its text; a number too long for its row shows `#`. HTML sets text that wraps on
  one line where it slants or its row states no height, and cuts a number where the page
  shows `#`. A Word table turns a cell by a quarter only, other text is level there); and
  **shrink-to-fit** (`shrinkToFit` scales the cell's font down to its column width).
- **Cell comments / notes** — legacy notes (`xl/comments`) and modern threaded
  comments (`xl/threadedComments`, authors resolved through `xl/persons`) are read.
  A note the sheet shows (its VML shape visible) is drawn where Excel draws it: in its
  `x:Anchor` box, the comment's runs in their own faces, VML's hard shadow and a line
  to the cell's corner. It shows the lines its box has room for, and the first always; the
  rest are in the text of a PDF alone. A window always shows them; paper follows the page setup's
  `cellComments` — nothing by default (reported as a loss), the shown notes in place
  under `asDisplayed`, and under `atEnd` all of them on a page of their own after the
  sheet, as Excel lists them: `Cell:` with the reference, `Comment:` with the text.
- **Form controls** — checkboxes, option buttons, spinners, scroll bars, list /
  drop-downs and buttons (the worksheet's `<controls>`, each resolved to its
  `ctrlProp` part for type + state) are drawn in place, where their anchor or their
  VML shape puts them — a shape inside a `<v:group>` through the group's own
  coordinate space, a box given in points alone on the rows Excel counted it by.
  One the file gives no geometry is listed in a "Form controls" section after the
  grid, with a type-appropriate affordance and its state (`[x]` / `[ ]` for a
  checked box, `(o)` for an option button, the value for a spinner).
- **ActiveX controls** — the embedded OLE controls (`<oleObjects>` → `xl/activeX`)
  are drawn in place from the VML shape that shares their id, and otherwise listed in
  an "ActiveX controls" section the same way: the `progId` gives the
  control type and the `<ax:ocxPr>` property bag its visible state (caption,
  checked/value, group). A control persisted only to its binary `.bin`
  (MS-OFORMS) renders as its type without the caption — reading that property bag
  from the OLE/CFB stream is the remaining piece.
- **Embedded objects** — a file embedded in a sheet or linked to it (`<oleObject>`)
  shows the picture its program left of it, an icon with a caption or a page of the
  file, on the cells the object names and among the sheet's drawings, with the ground
  and the line its shape states. One the workbook keeps no picture of, or a picture
  that cannot be read, is reported as a loss. A hidden one is left out, and one that
  does not print is drawn in a window only.

**PresentationML (§19)**
- Each slide is a page at the deck size (`p:sldSz`); shapes are floating content
  positioned from their `a:xfrm`, turned and mirrored by its `@rot`/`@flip`. The words
  turn with their box, half a turn more in one flipped top to bottom, and by the
  turn of their own it gives them (`a:bodyPr rot`); mirrored words there are none.
  They are set in the text area of the shape's own preset — inside an ellipse, in the
  lower half of a triangle, along an arrow's shaft — as on a sheet, in a `.ppt` and in Word;
  a line too wide for it runs out on both sides when centred. Text in **columns**
  (`numCol`, `spcCol`, the shape's or its layout's) fills each to the foot of the box
  before the next, in a sheet's text box too; a `.docx` made of it states them, and a
  loss says that Word sets a text box in one.
- Text boxes (`p:sp`) — runs (size, bold/italic/underline stated either way,
  colour, latin font, `cap`), paragraph alignment, the body vertical anchor,
  bullets and per-level indents. Raised and lowered text (`baseline`) stands as far
  off the line as the run says. A line is 1.2 times as high as its words' size and
  stands on the baseline PowerPoint gives it, by the face; one spaced wider or in points
  has a quarter of its height under it. A symbol font's characters, by `a:sym` or in the
  run's own font, are read as what they show (Wingdings' arrows, Symbol's Greek);
  a shape on a sheet and a legacy `.ppt` have both as well.
- **The style a deck states once** — the presentation's `p:defaultTextStyle`, the
  master's three text families (`p:txStyles`) and each prototype's own
  `a:lstStyle`, in that order, under the slide's own runs. Placeholders inherit
  their geometry, fill and outline from the layout → master prototype as well, and
  where their words stand: the insets, the anchor, the direction (a "Vertical Text"
  layout is set down the page), the turn, the wrap and the columns.
- **Slide numbers** — on the slide and in a text box of its layout or master, counted
  from the deck's first number, the hidden slides among them. A date is the one saved.
- **Bullets** — a literal `a:buChar` (read out of the symbol face `a:buFont`
  names, so a Wingdings `l` is the circle it draws), a picture (`a:buBlip`, the
  slide's, its layout's or its master's), an automatic number (`a:buAutoNum`), or none; with the
  colour and size the level gives them (`a:buClr`, `a:buSzPct`/`a:buSzPts`). A number is written in
  any of PowerPoint's 41 ways — letters, Roman numerals, circles, the numerals of East Asia, Arabic,
  Hebrew, Thai and Hindi — and counted as PowerPoint counts: from its `startAt`, past the lines of
  the levels below, and afresh after a line of its own level without one. Markdown writes it in
  digits, and reports that. The words begin the hanging indent's length
  after it, or right behind it where there is none; a first line never begins outside
  the text area.
- **Spacing** — the space before a box's first paragraph and the one after its last are left
  out, on the page and in HTML, unless the box asks for them (`spcFirstLastPara`).
- **Tabs** — to the paragraph's own stops (`a:tabLst`: left, centre, right, decimal),
  then to every multiple of `defTabSz`, an inch where nothing states it, counted from
  the text area's edge.
- **The deck's decoration** — the shapes a master and its layouts carry are drawn
  under the slide's own content, unless the slide or the layout turns them off
  (`@showMasterSp`).
- **Backgrounds** (`p:bg`) — a solid fill, a gradient, a picture, or a theme
  reference (`p:bgRef` into `a:bgFillStyleLst`); a shape marked `useBgFill` is
  painted with the piece of the background that lies under it. In HTML
  each slide, of a `.ppt` too, is a `<section class="slide">` with its background behind
  its words, as far down as they go.
- Pictures (`p:pic`) with the recolouring the file asks for (`a:duotone`, `a:biLevel`,
  `a:grayscl`, `a:lum`, `a:clrChange`, `a:alphaModFix`), the fill behind them, the line
  round them, their shadow and the outline they are cut to, their own or their layout's.
  A crop (`a:srcRect`) cuts an EMF or a WMF as it does a photograph, and one that goes
  past the picture's edge leaves that room free. HTML has the frame, the crop, the
  shadow and the colours, all but one the file changes for another (`a:clrChange`), which a
  photograph keeps in every format and is told of. A `.docx` has the frame on the picture
  itself. Shapes with geometry/fill/stroke/gradient, and embedded charts (`c:chart`).
- **Connectors and lines** (`p:cxnSp`) — read as the shapes they are, a
  horizontal or vertical line with them; an outline that states only its width
  takes its colour from the layout or master shape that states one, and with
  none to take draws nothing. The line its style names in the theme gives its width, its
  dashes, its caps and its kind. A double line, or one of a thick and a thin or of three (`@cmpd`), is
  drawn as the lines it is, but for a broken one, and in HTML round a picture only a double one. The arrowheads, diamonds and dots a line ends in
  are as large as Office draws them, here and in every other format.
- **Shadows** — a shape's own, else the one its style names in the theme
  (`a:effectRef`), else its layout or master shape's; that of letters, which stands the nearer
  the smaller they are, as in Excel, and of the words of a shape with no fill, but for one
  that is skewed in HTML. A glow, a reflection, a
  soft edge, an inner shadow, a bevel and a 3-D camera are not drawn: each is
  reported as a loss, in a `.docx` and an `.xlsx` as well. Only words that a camera
  turns without looking at them from the side (`a:scene3d` in `a:bodyPr`) are turned.
- **Letters** — their own fill, of one colour or of a sweep of them (`a:gradFill`),
  see-through or none at all, the line round them (`a:ln`) and the one through them.
  A sweep runs whole over each line of letters, and over the shape of WordArt, in
  PDF, SVG and HTML; a `.docx` has the colour at its middle. Under the `libreoffice`
  profile letters outside WordArt are of one colour, as LibreOffice draws them.
- **What is drawn otherwise than the deck asks** is reported as a loss, once a kind
  and with the first slide that has it: the glow of the words themselves, the effects of a group as a whole,
  letters one under another, a look from the side, letters of several sizes aligned
  by anything but their baseline, a hatch, a broken
  line of two or one in a gradient, another hue for a picture, a mirrored EMF or WMF and the
  shadow of one, a picture repeated in its frame, a picture the
  deck only links to, a picture, a bevel or a diagonal in a cell, and a graphic of a kind
  Ream does not know, such as a sunburst or a map chart. What changes nothing on the
  page, a glow of no size or in a clear colour, is not.
- **WordArt** (`a:prstTxWarp`) — the text bent through the preset curve its body
  names and stretched onto the shape's box: thirty envelope presets and the two
  rings, each glyph placed on its own along the curve. Along an arch, a circle or
  a button's three lines the letters keep their size and shape; converted old
  WordArt (`fromWordArt`) fills its path. The `Pour` forms are set straight.
- **Tables** (`a:tbl`) — the style the table names in `tableStyles.xml` with the
  parts it switches on (header row, banding, first/last column), composed under
  the cell's own `a:tcPr` fill, `a:noFill` and four rules; row heights from
  `a:tr@h`. A sweep of colours (`a:gradFill`) runs over the cell, or over the whole
  table where the style's ground (`a:tblBg`) or the table itself has it. HTML draws a
  cell's own, and gives the colour it comes to for one over the table; a `.docx` has
  that colour for both.
- **Embedded objects** (`p:oleObj`) — the snapshot the producer wrote beside the
  object, in either the modern (`p:pic`) or the legacy (VML drawing) spelling.
- **SmartArt** — the pre-rendered drawing (`dsp:spTree`) where the deck caches
  one, and otherwise the diagram laid out from its own parts: eleven algorithms
  (`lin`, `composite`, `cycle`, `hierChild`/`hierRoot`, `snake`, `tx`, `sp`,
  `conn` among them), the `forEach`/`choose` axis walks the layouts are written
  in, the constraint solver that sizes and spaces the boxes, and the colour and
  style parts that paint them. Each label stands in the rectangle the diagram
  sets aside for it, turned as that rectangle is, in the theme's face its style
  names, and a picture put into a node is drawn in it.
- **Hebrew, Arabic, Thai and Indic text** in the face its run names for it (`a:cs`),
  or in the one the theme names for that script, beside the run's Latin letters in
  theirs. The same holds in the shapes of a sheet.
- **Theme** colours (`a:clrScheme`) through the deck's own colour map
  (`p:clrMap`, and a layout's or slide's override), and groups (`p:grpSp`)
  mapped through their child transform, turned and mirrored as one piece.
- **Links on words** (`a:hlinkClick`, `a:hlinkMouseOver`, the InteractiveInfo records of a `.ppt`), in tables too:
  the words stand in the theme's link colour (the seventh of a `.ppt`'s scheme) with a line under them, the bullet or
  number before them does not, and an address becomes a clickable PDF annotation, or an `<a>` in HTML and SVG. A jump to another
  slide leads to it; one to a hidden slide or to the end of the show leads nowhere, and neither does an action that
  starts a program, a macro or a film.
- **Links on shapes and pictures** of a slide, by the same rules: a click anywhere on the shape follows it. A link on a
  chart, a table or a diagram as a whole is left out and reported as a loss.
- **Hidden slides** of a `.pptx` and a `.ppt` are left out and told of, and count in the numbers of the others.
- **Legacy `.ppt`** (PowerPoint 97–2003) — the binary `PowerPoint Document` stream
  inside the OLE2/CFB container, reached through the Current User → UserEditAtom →
  PersistDirectoryAtom indirection. Each slide becomes one page at the deck size
  (the DocumentAtom slide size, in master units).

  A slide's **title and body come from the document's own slide list**, not from the
  shape that draws them: the placeholder holds an `OutlineTextRefAtom` naming which
  of the slide's texts is its, so each lands in the rectangle the file states for it.
  Their **size, weight, slant, underline, colour, typeface and bullet come from the master** — the
  `TextMasterStyleAtom` for that text type and indent level — because a run usually
  states none of them; a run that does states only where it differs. The space around a
  paragraph, a distance or a share of its line, and the bullet's own colour come from there
  too, and a centred title or subtitle takes from the plain title and body whatever its own
  style leaves out. A colour may be
  a literal sRGB or a slot in the slide's colour scheme, and the typeface is an index
  into the deck's font collection, so a deck set in Times is measured in Times. A
  bullet is a character, translated out of the symbol face that states it, and it
  **hangs** on the margins the paragraph or its master states — the body indent and the
  first-line indent; a **picture bullet** (PowerPoint 2000 and later) is drawn, the paragraph's
  own or its master's; lines the deck numbers automatically are numbered as a `.pptx`'s are. A **tab** goes to the stops
  the text's own ruler, its paragraph or its master states, and a line break inside a paragraph
  breaks the line. A **slide number, a date or
  a footer** in any text shows the slide's number, counted from the one the deck starts at,
  and the words the deck states. A date that follows the day the deck is opened is told from
  the `now` you pass (never the system clock), where its text is US English; otherwise it is
  left empty and reported. The master's own three boxes for them show where the deck says so, and not on a
  title slide when it says that.

  The slide is drawn on **the background it states** — a solid colour, a shade, or a
  picture — or on its master's, when its flags say to follow it, and under **the
  decoration the master carries**: the rules, the logo, the footer band, with the
  master's own placeholders left behind as the prototypes they are.

  Shapes are placed by their slide anchor; a **grouped** shape by the ChildAnchor its
  group resolves, which is what makes a `.ppt` table — a group of cell rectangles —
  read as one, and turned and mirrored with its group. Each carries its fill: a literal or scheme colour, one made of
  another colour of the shape, a **shade** — along a line or out of a point, folded where the file says, its two
  colours mixed along Office's own curve — or a **picture, stretched or tiled**, including a picture stored inline on the shape
  rather than in the deck's picture stream. An autoshape is drawn by its **shape type** and
  the values it is adjusted to — arrows, braces, connectors, flowchart symbols,
  callouts — **turned and mirrored** as its anchor and flags say, a shade still
  running across the slide the way the file states it. Its words turn with it, and by the
  quarters the file turns them by themselves, or in lines that run down. Most types are a DrawingML preset
  under other numbers; those that are not, the trapezoid on its short side among them, have
  outlines of their own, and an arc is the piece of its circle the shape states. **Lines, arrows and outlines** have
  the colour, the width, the dashes, the caps and the arrowheads the shape states, and
  a shape that says nothing of its fill or its line has the format's own: white, and a
  black line of three quarters of a point. What a slide holds is painted in the order
  the file has it in. A freeform carries its **exact custom
  geometry** (the `pVertices` / `pSegmentInfo` arrays), and a piece of **WordArt** is
  drawn as the word it is rather than as the rectangle its shape type would give.
  Letters with a shadow cast the one PowerPoint gives them in a `.pptx`.
  A picture has the fill behind it and the line round it that its shape states, shows
  the part of itself the shape **crops** to, and drops the colour the shape names as **transparent** — how clip art older than the alpha channel
  says a rectangle of ground is not part of the drawing. A **metafile** picture
  (EMF / WMF, deflated inside its Escher blip) is replayed like any other, and a
  headerless **DIB** blip is read as the bitmap it is. Only a palette-relative
  colour degrades gracefully.

**Graphics & math**
- DrawingML shapes (preset and custom geometry, gradients, group shapes, theme colors),
  and connectors, elbow and curved, inside their box or round it. All 187 preset shapes
  are drawn, with their adjustments and their text area, as Excel prints them; a shape of
  a name that is none of them is drawn as its box and reported. A custom geometry is
  drawn by its own formulas at the size the shape has, in all its paths, each in the shade
  of the fill it asks for, with its text in the rectangle it names. Two colours of a
  gradient are mixed as Word, Excel and PowerPoint mix them, brighter halfway than the
  mean of the two, in PDF, SVG and HTML alike, and a slanted one goes by the proportions
  of its shape where the file says so; `layoutProfile: 'libreoffice'` mixes them evenly and
  takes every angle as it stands, as LibreOffice does.
- Hidden objects: a shape, a picture, a chart or a group that its author hid
  (`hidden="1"`, VML's `visibility:hidden`, a legacy file's `fHidden`) is left out,
  a group with all it holds, in all six Office formats. A `.docx` drawing that stands
  in the line keeps its room: a picture or a chart is shown there, hidden or not, and
  a group is left blank, as Word prints them.
- Drawings are painted in their order, words included: a later shape, picture or
  chart covers the words of an earlier one.
- Charts — bar/column, line, stock, pie/doughnut, pie of pie, bar of pie, area, scatter, bubble, radar, stacked. A value axis Excel
  is left to scale takes Excel's ends and step; the category axis lies where it
  crosses (`crosses`, `crossesAt`) with its labels where `tickLblPos` puts them, a
  reversed one keeps its values at its start, and the labels of a crowded one are
  turned before any is left out; an axis in dates (`c:dateAx`) spaces its points by
  date, in the base unit the file states; a radar chart's lines, markers or areas run
  round the circle, the first category at the top, its spokes ruled where Excel rules
  them and its long names wrapped and cut as there; tick marks and minor gridlines are drawn as
  stated, and so are a stock or line chart's high-low lines and up/down bars, a line or area chart's
  drop lines and the series lines between a stacked chart's bars; a trend line of each kind runs through
  its series, on past it where the chart says so, with its equation and its R², and error bars stand at the points; areas, bars, lines and points in one
  plot are each drawn as what they are, over the axes they name, stacked and spaced as their own group says, a second value axis
  where it crosses its own categories, and outside the first where both are on one side; a smoothed line
  bends as Excel bends it; no step cuts the value axis into more than 500 intervals, and its labels are
  General in nine characters, as Excel writes them; a logarithmic axis (`c:logBase`) runs between whole powers, crossed at 1; an axis whose values stand in reverse order runs backwards; categories on several
  levels (`c:multiLvlStrCache`) are labelled in rows; a long title wraps; system
  colours (`sysClr`) are read and transformed. The parts of a chart — its frame, plot and
  walls, its bars, areas, slices, bubbles and markers, and their keys in the legend — are
  filled as shapes are: with a gradient, a picture stretched or tiled, a colour one sees
  through, or nothing.
- **3-D charts in three dimensions.** A 3-D bar or column chart stands as boxes, cylinders, cones or pyramids in a
  box of walls and a floor, seen as its view (`c:view3D`) turns and tilts it, at right
  angles or in perspective: each bar `depthPercent` of its width deep, its top and side shaded
  as Excel shades them, the gridlines round the walls, the walls and floor filled and ruled as the
  chart says. A 3-D line chart's series are ribbons and an area chart's are slabs; they and the
  columns of a "3-D Column" chart stand one behind another, the series named along an axis of
  their own. One with a data table or with grouped categories is drawn without that depth,
  and the loss report says so. A 3-D pie is a tilted disc, its slices standing out by their
  `c:explosion`. Each rule was measured on Excel's own PDF. A doughnut has a ring for
  each of its series, round a hole as large as `c:holeSize` says.
- **A chart's data table** (`c:dTable`, and an `.xls` chart's) stands under its plot, its
  categories in its head and a row a series, with the rules and the keys the file asks for.
- **A chart as Excel sets it.** A workbook's chart text is in the theme's face at
  10pt in its text colour, its titles bold and the chart's own a fifth larger where the chart states a size, under the chart's and each element's own
  `c:txPr`; a chart that brought its own theme along (`a:themeOverride`), or its own
  colour map, is in its colours, faces and lines, in a document or a deck as well;
  data labels, an `.xls` chart's too, say what their switches ask, or what their author typed, with the key of the legend beside them where it is shown, in
  the text style of their series or their own, and stand where Excel sets them or
  where they were moved to, tied back where the chart asks for it: a pie's in
  its slices or, where they are too narrow, round it in their order, in lines of a fifth of the chart; a bar's past its end, a point's at its side; bars are as wide as `gapWidth` and
  `c:overlap` leave them, and below zero in the fill `c:invertIfNegative` turns theirs to, white under a black rule where nothing is stated; gridlines are drawn only where an axis has them, a deleted
  axis not at all; a plot its author sized fills that box, and a title or a legend
  its author placed (`c:manualLayout`) stands there, an axis title turned or level
  as stated. A title or a legend stands on the box it states, filled, ruled and with its
  shadow, and over the plot where the chart says so (`c:overlay`); the corners of a chart's frame are
  rounded where they are in Excel (`c:roundedCorners`); a legend leaves out the
  entries its author deleted and sets the others in the text they state. What a chart
  does not say is read as Excel reads it: as on in a file of today, as off in one that
  Office 2007 wrote.
- OfficeMath — fractions (stacked, slanted and on the line), scripts, radicals, n-ary
  operators, functions, limits, brackets of every kind, matrices, equation arrays and
  their points of alignment, accents, braces and arrows over a text, frames and phantoms,
  the mathematical alphabets. A formula in a line of text and one on a line of its own are
  set as Word sets each, at Word's sizes and spacing, and a long one goes on in the next
  line, an inch in where there is room for it. The letters come from the font that stands in for Cambria Math. A formula in the
  text of a slide, of a shape on a sheet or of a SmartArt node is set the same way; where
  PowerPoint keeps a picture of the shape, it is that picture that is drawn.

**Typography**

- Type0 + CIDFontType2 embedding with subsetting.
- Knuth–Plass line breaking, Liang hyphenation (en / ru). A paragraph whose every
  breaking leaves a line with nothing to stretch breaks first-fit, as PowerPoint and
  Word set it. That covers CJK text in a narrow box, or a long word alone in a cell.
  A run of text no line can hold, whether one word or many pieces glued together (a
  word and the note references after it), goes to a line of its own and breaks
  between characters, a reference mark counting as one. On a slide every word wider
  than its line is cut so, and in a diagram none is: its text is set smaller. In a
  stand-in for a font Ream does not have, a word may first run a tenth past its line.
- OpenType ligatures and kerning (GSUB/GPOS), mark positioning. The text of a Word
  document (`w:kern`, a `.doc`'s `sprmCHpsKern`) and of a slide (`a:rPr@kern`) is
  kerned where the file asks for it, stated or inherited, and from the size it names,
  over blanks and, in a Word document, over the border of two runs that differ in
  colour or underline. A `.ppt` never asks. `layoutProfile: 'libreoffice'` kerns
  what LibreOffice does: every slide, and a Word document's run whatever size it
  names. A Word document's ligatures are drawn where a run asks for the standard ones
  (`w14:ligatures`) and the document is one of Word 2013 or later, as in Word, and under `'libreoffice'` always, as there; those that
  Arabic, Thai or a script of India is written with are drawn in any case, and other
  documents have their faces' as before. The HTML says the same to the browser. The other
  forms a run may ask its font for (old-style or proportional figures, stylistic sets,
  contextual alternates: `w14:numForm`, `w14:numSpacing`, `w14:stylisticSets`,
  `w14:cntxtAlts`) are not drawn: a written `.docx` keeps them, and a loss tells of them
  where a font Word comes with would draw a character of the text otherwise. Each
  glyph of a slide is as wide as PowerPoint sets it, a whole number of eighths of a
  point, so that lines break where its do; not in the HTML, which a browser sets, nor
  under `'libreoffice'`, which does not round.
- BiDi (UAX #9), Arabic cursive joining.
- **The scripts of India, shaped.** Devanagari, Bengali, Gurmukhi, Gujarati, Odia,
  Tamil, Telugu, Kannada and Malayalam go through a restatement of HarfBuzz's Indic
  shaper — syllables, reordering, conjuncts, the reph, vowel signs drawn on both
  sides, marks set by their anchors — checked glyph by glyph against hb-shape. A
  PDF's text layer reads them as written: `/ToUnicode` names each glyph by the
  letters it was made from, and each word carries `/ActualText`. A syllable cut by
  runs is shaped whole, each glyph in its own run's colour; a difference in
  weight, size or face inside one goes to the run it begins in. WordArt bends them
  shaped too.
- **A face for the writing system the document is in.** The curated substitutes are
  Latin, so text in Han, Kana, Hangul, Arabic, Hebrew, Thai, the scripts of India
  or the geometric symbol block reaches a Noto face for that script instead of a
  row of notdef boxes —
  chosen per CHARACTER, fetched only for the scripts a document actually holds, and
  in one weight rather than four. The same Han character is drawn differently in
  Japanese, Korean and Chinese, so each run's ideographs take the face of the run's
  own language. The language comes from `w:lang`, a `.pptx` run's `lang`, or a
  spreadsheet font's `charset`. Where a run names none, its neighbours decide. A character no face on hand can draw is reported
  as a `text` loss, so `strict: true` refuses it rather than printing a box.
- **The Turkic letters of Cyrillic.** Kazakh, Tatar, Bashkir, Chuvash, Uzbek,
  Azerbaijani, Sakha, Altai and Khakas — ә ғ қ ң ө ұ ү һ і and the rest — are drawn
  at the widths of the faces the substitutes stand in for, and read back as
  written: where a face draws two letters with one glyph (the Latin and the
  Cyrillic schwa), `/ToUnicode` names it after the one the page drew. Caladea,
  Cambria's substitute, and Gelasio, Georgia's, have no Cyrillic and no Greek; a run in
  Cambria or Georgia borrows them from Noto Serif, set in each style to the width of the
  font it names, fetched only when the document holds such a letter.
- **Combining marks.** A letter and a mark written apart — a decomposed й, ӑ or ӧ —
  are drawn as the composed letter where the face has it; a mark with none, the
  stress on а́, is set on its letter by the face's own anchors, in the face that
  draws the letter.
- **Each character in the font its slot names** (§17.3.2.26): ASCII in `w:ascii`,
  East Asian text in `w:eastAsia`, complex script in `w:cs`, everything else —
  Cyrillic, Greek, accented Latin — in `w:hAnsi`, each slot inherited on its own
  through the styles and defaults.
- **The font a document brings with it** is used ahead of any substitute — a
  `.docx` font-table part (de-obfuscated against the GUID in its name) or a `.pptx`
  `p:embeddedFontLst` face. A `w:rFonts` that names a **theme** slot rather than a
  family (`asciiTheme="minorHAnsi"`) resolves through the theme's major / minor
  fonts, and a **narrow** family is measured at the narrow advance widths rather
  than the regular ones.
- **The fonts installed on the machine.** A `fontProviders` chain is asked for
  each family the document names and each writing system its text holds, as the
  automatic path chooses: `localFontProvider` sets a family in the font of that
  name where the machine has it (Chromium's Local Font Access; a font whose
  licence forbids embedding is never used), and `remoteFontProvider` in its open
  substitute where it does not. A face drawn by name that has no bold or italic of
  its own is given a synthetic one, as a substitute is.
- **Renderer-compatibility `layoutProfile`** (`'word'` / `'libreoffice'`) — matches how a
  target renderer measures text, breaks it into lines and stacks the lines; with the
  metric-compatible open substitutes (Carlito / Caladea / Gelasio / Comic Relief / Arimo / Tinos / Cousine) this
  tracks the target closely **without its private font metrics**. Verdana, Garamond, Century
  Schoolbook, Gill Sans MT and other faces no open one is as wide as are set in Arimo or Tinos
  at one width factor a style, which leaves a word 3 to 6 % off, so a line may still break a
  word earlier or later there; a font you supply is not scaled. Under the default
  profile a document Word sets — a `.docx` or a `.doc` — stands its lines as Word
  does, from a table of the line Word gives each family it is known for; `'word'`
  stands every document's lines that way, and `'libreoffice'` takes each line from
  the face in hand. A chart's legend and title take the room Excel gives them, but for
  `'libreoffice'`, where a legend lists every entry however many there are.

**PDF / compliance**
- PDF/A-1, -2, -3 at levels a / b / u — all formally **veraPDF-validated**.
- **PDF/A-1 has no transparency.** What a document has see-through is mixed with the
  colour under it, where that is one colour. Over several, or over words or a picture,
  a see-through fill, shadow or picture is drawn as a screen of fine dots, and a
  see-through line or word in the colour it has there on the whole; the loss report
  names the pages. A JPEG 2000 picture, which that part does not allow, is left out
  and reported. PDF/A-2 and -3 keep both as they are.
- A character no font has is drawn as the font's own box. In PDF/A and PDF/UA the box stands
  for U+FFFD, the replacement character, and the words keep the character itself beside it
  (`ActualText`), so a search and a copy still find it. Under `layoutProfile: 'word'` they
  read U+FFFD, as in the PDF Word makes.
- **PDF/UA-1** (ISO 14289-1) — veraPDF-validated, alone or combined with PDF/A-2a
  in a single file.
- Tagged PDF — logical structure tree, headings, tables, lists (with `Lbl`
  markers), figures with alt text, links with alternate descriptions, footnote
  `Note` elements, `/Lang`, pagination artifacts. A heading in a table cell is
  its own H1–H6 element under the cell.
- **Document outline** (§12.3.3) — the bookmarks panel, on by default. It lists:
  - a Word document's headings at every outline level from 1 to 9, `.docx` and
    `.doc` alike, with Word's built-in Heading styles known by their name;
  - a workbook's printed sheets;
  - a deck's slides by their titles;
  - a source PDF's own bookmarks, including those that open a web address.

  Each entry jumps to the top of its first line and keeps the reader's zoom.
  Titles are PDF text strings, so any script reads as written. In tagged output
  each entry names its heading's structure element (`/SE`). `outline: false`
  writes none; `{ maxLevel: 3 }` keeps levels 1–3; `{ openPanel: true }` opens
  the reader's panel with the document.
- **Encryption** — AES-256 (ISO 32000-2 R6) via WebCrypto, with permission flags.
- Digital signatures — PKCS#7 detached, ECDSA; object streams; JPEG2000 images.

## Not yet

- **Byte-for-byte visual reproduction of another renderer.** `layoutProfile` plus the
  metric-compatible substitutes get a target tool's page geometry close — without its
  private font metrics — but _pixel-identical_ output is a non-goal: that would need the
  exact same font file and the renderer's internal glyph rounding.
- **A few format edge cases degrade gracefully** — re-save the original in its modern
  format for byte-exact fidelity, but each is a _missing detail, never a wrong one_:
  a legacy `.ppt` shape's
  **palette-relative colour** (literal, scheme- and system-relative colours resolve),
  a rare **freeform with an ellipse given by its angles** (it falls back to the path's
  preset bounds) or **WordArt's effects** (the word, its size, its face and its fill
  colour are drawn, centred in its box; the curve it is bent through, a texture
  through its glyphs and a shadow are not — a `.pptx`'s WordArt is bent through
  its curve); in a legacy `.xls`, an **Excel table's** banded style and an autofilter's
  criteria (the cells and the rows a filter hides are read; the loss is told of the
  sheets that have one, so an `.xls` without passes `strict`); and an ActiveX **CommandButton / Label** whose caption is persisted
  only to a binary `.bin` (the MorphData control family — check box / option / toggle
  / text / combo / list — and every property-bag control _are_ read, with their
  caption and value).
- **Parts of charts.** A data table under a surface
  is left out, and so is a data label that shows its legend key and nothing else; shapes drawn over a chart are drawn, but not written
  back into a `.docx` or an `.xlsx`; 3-D bubbles are drawn as discs. A pattern that fills a part of a chart is its even tone, and so is a gradient along
  a line or over a band of a surface; a picture is not stacked up a bar nor put on the sides of a
  3-D one, and is left out of a chart written back. The shadows of a chart's frame, plot, series,
  points and markers are drawn; those of its words, its axes, a 3-D chart's parts and an `.xls`
  chart's parts are not, nor is a glow, a bevel or another effect. A surface beside another kind of chart in one
  plot is left out. The loss report names each.
- **Inside a metafile**, a gradient fill and a flood fill are not drawn;
  everything else the file draws is — the arcs, pies and chords, the clipping
  region it limits its records to, and the rasters it blits. The loss report does
  not name such an omission yet.
- **A `.pptx` embedded font packed with MicroType Express.** PowerPoint wraps an
  embedded face in an EOT container and, unlike Word's, it is compressed with a
  codec of its own; the deck renders in a substitute and says so rather than
  silently dropping the family.
- **Where a section's lines run down the sheet, a table and an inline picture
  turn with them**, where Word sets a table flat in the corner of the sheet and
  keeps an inline picture upright in its line. A PDF page whose words run UP its
  sheet, or stand on their heads, has no section to be set in that way — Word and
  LibreOffice lay a section's text across the sheet or down it — and is set
  across it, with a loss that says so.
- **A book's running foot names no chapter.** Read from a PDF, each side's foot
  says what most of that side's pages say and the page's number; the chapter a
  page is in, named differently in every chapter, is left out rather than set
  once and printed on every page. LibreOffice also seats a book's left and right
  pages by the number its first page carries, and may sign a page with the other
  side's foot where Word, which takes each page's own number, does not.
## Validation

Development is corpus-driven: documents are converted, compared against a LibreOffice
"golden" render (structural text diff + rasterized visual diff), and PDF/A output is
gated through veraPDF. A PDF read back as `.docx` is set beside its source page on a
bench of some four hundred files, and the documents a change is for are opened in
Word and in LibreOffice and counted page for page against the source; a rule of
Word's layout is measured in Word before it is written. Untrusted corpus files run
inside a locked-down Docker sandbox. CodeQL's `security-extended` queries scan every
change; the expressions that read a document's own text were checked for
backtracking a crafted file could make quadratic, and replaced where they had it,
and a chart part's own counts are held to as many points as a sheet has rows.
