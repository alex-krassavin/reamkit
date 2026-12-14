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
