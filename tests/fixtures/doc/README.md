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

## Written by LibreOffice

- `F12-lo-shapes.doc` — our own probe (a `.docx` of one paragraph anchoring a
  text box, a red rectangle with a blue outline, a green ellipse and a blue
  line, each placed against the page), saved as `.doc` by LibreOffice. It
  writes the text box as two shapes, a rectangle and a text box over it, every
  position against the page with `posrelh` and `posrelv` of 1 — which Word
  reads as the page too — and the ellipse as a freeform whose path is built
  from formulas, which the reader reports as not drawn. Used by
  `tests/doc-reader.test.ts`.
