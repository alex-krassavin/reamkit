# Legacy `.doc` files written by Microsoft Word

Word 97–2003 binary documents saved by Microsoft Word, used by
`tests/doc-word-files.test.ts`. Their content is made-up test data (a sample
contract in Russian and Kazakh); they carry no real names or figures.

- `F10-word-images.doc` — an inline PNG, a JPEG floating at the right of the
  column with square wrapping, a table whose total row spans four of its five
  columns, a 60-row table whose header row repeats, a landscape section whose
  table states its row properties in the Data stream (sprmPHugePapx), and red
  text.
- `F11-word-merged-cells.doc` — a variant of the same document without the
  pictures: a merged cell holding two paragraphs, a total row
  declaring five cells over two cell marks, cells centred vertically, and red
  text. Word reports this file as damaged and repairs it on opening.
- `F13-word-number-formats.doc` — Word's own `.doc` of a `.docx` with a list
  in every number format Word writes to a `.doc` (MSONFC 0–59 and none), each
  item started at 1, 2, 28, 1234 or 0.
- `F14-word-number-codes.doc` — Word's own `.doc` of fourteen lists numbered
  "(%1)", each level's `nfc` byte then patched in place (same length, the
  container untouched) to a code Word does not write from a `.docx`: 40, its own
  formats 60–68, the codes of no format 69, 100 and 254, and none (255).
- `F15-word-list-overrides.doc` — Word's own `.doc` of four LFOs over one list:
  the third starts it again at 5 and the fourth redefines its level as "(%1)"
  in capital Roman numerals.
- `F16-word-band-lists.doc` — Word's own `.doc` of a `.docx` with list items
  in the body and in every band of its first section (even, default and
  first-page header and footer), and a second section with a header of its own.
  Word numbers the bands' items in one count of their own: even header 1,
  header 2–3, even footer 4, footer 5, first-page header 6, first-page footer
  7, the second section's header 8.
- `F17-word-complex-script.doc` — Word's own `.doc` of four runs, each naming
  Courier New for ASCII and Tahoma for complex script: ten Arabic letters under
  `w:rtl`, ten Thai under `w:cs`, ten Arabic under neither, ten Hebrew under
  both. Word writes them as sprmCFBiDi and sprmCFComplexScripts; in Word for
  Mac only the unmarked Arabic is set in Courier New.
- `F18-word-languages.doc` — Word's own `.doc` of a `.docx` with a list in
  words (`cardinalText`) and one in ordinal words (`ordinalText`), over marks in
  Russian, German and no language, and one item Russian only through its
  paragraph style. Word for Mac prints Один, Два, Drei, Four, Пять and Первый,
  Zweite, Третий, from the `.doc` as from the `.docx`.
- `F19-word-notes.doc` — Word's own `.doc` of a `.docx` with four footnotes
  and two endnotes: one footnote marked "*" (a mark of its own), one referred
  to from a table cell, one of two paragraphs with a bold word, one holding a
  numbered list, and an endnote with a list item. Word for Mac prints the
  references Alpha1 beta* gamma, Cell2, Deltai epsilon3 zetaii, and the notes
  1, *, 2, 3 and i, ii. Used by `tests/doc-word-files.test.ts` and
  `tests/footnotes.test.ts`.
- `F20-word-table-borders.doc` — Word's own `.doc` of a `.docx` with five
  3-column tables: one with no borders; one with green 2.25 pt top and bottom
  and grey rules between its rows, nothing else; one with every edge, whose
  cells take some away (`w:val="nil"`) on one side or both, and one cell an
  orange (FFC000) 3 pt bottom; one with borders of cells only; and one whose
  last two rows state no table borders (a `w:tblPrEx`), the first of them a
  1 pt bottom to each cell. Word writes the table's borders as
  sprmTTableBorders80 and sprmTTableBorders, a cell's as its TC80 (all zero
  where it states none, type 0 where it takes one away) with the exact colours
  in sprmTCellTopColor … sprmTCellRightColor, and the rows of no borders as
  brcNil. Word for Mac prints no grid where none is stated, and an edge one
  cell takes away drawn by the cell across it.
- `F21-word-border-styles.doc` — Word's own `.doc` of a `.docx` whose table
  boxes a cell in each of the 25 line patterns Word draws in a cell (`single`
  through `inset`), at `w:sz` 4 and 12, a spacer row between patterns. Word
  writes each as the [MS-DOC] brcType of the same pattern in the cell's TC80
  (single 1, thick 2, double 3, dotted 6 … threeDEngrave 25), except `outset`
  and `inset`: 18 and 17 in the TC80, with 26 and 27 in sprmTCellBrcType.
- `F22-word-font-table.doc` — Word's own `.doc` of a `.docx` whose rows are
  ten letters ("abcdefghij", "WWWWWiiiii") at 20 pt in one font each, then
  " X<row>" in Courier New: faces Word has, and names it lacks with font-table
  entries of every family, PANOSE, pitch, alternate name and charset. Word
  writes the face it set a font it lacks in as that font's alternate name
  (Calibri, Cambria, Yu Gothic, …). Twelve FFNs were then patched in place —
  the last letter of the name made a `J`, so Word had not met it that
  session, and the alternate name dropped or overwritten (Georgia, Verdana,
  Zzzzzzz) or the family changed. Word for Mac set each where the X stands:
  an alternate name it has, else Cambria for a roman family and Calibri for
  any other. Used by `tests/doc-word-files.test.ts`.
- `word-list-strings.json` — what Word for Mac prints as the number of every
  list item of F13–F15 (`list string`, read by AppleScript).

F13–F22 carry no text but our probes' own — format names, counters, labels,
letters and notes; the name Word wrote in their summary information as author
was overwritten in place.

## Written by LibreOffice

- `F12-lo-shapes.doc` — our own probe (a `.docx` of one paragraph anchoring a
  text box, a red rectangle with a blue outline, a green ellipse and a blue
  line, each placed against the page), saved as `.doc` by LibreOffice. It
  writes the text box as two shapes, a rectangle and a text box over it, every
  position against the page with `posrelh` and `posrelv` of 1 — which Word
  reads as the page too — and the ellipse as a freeform whose path is built
  from formulas, which the reader reports as not drawn. Used by
  `tests/doc-reader.test.ts`.
- `F23-lo-watermarks.doc` — our own probe (a `.docx` of nine sections whose
  headers hold a text watermark each, one a picture's: in the first, even and
  odd header, turned, mirrored, with an opacity, with an outline and no fill),
  saved as `.doc` by LibreOffice. Used by `tests/doc-reader.test.ts`.
- `F24-lo-front-drawings.doc` — our own probe (a `.docx` of two pages: two filled
  boxes over the text, the upper one first in the file, and one behind it),
  saved as `.doc` by LibreOffice. Used by `tests/front-drawings.test.ts`.
- `F25-lo-turned-pictures.doc` — our own probe (a `.docx` of two pages: a picture
  turned by 75°, aligned left, and one the text wraps around), saved as `.doc` by
  LibreOffice. Used by `tests/turned-drawings.test.ts`.
