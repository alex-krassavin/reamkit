# Sheets of `.xls` files written by Microsoft Excel

The records of one sheet each that say how wide its columns and how high its rows
are and what is drawn on it, cut out of a `.xls` that Excel for Mac saved from a
workbook of our own, and deflated. Nothing else of the files is kept: no globals,
no cells, no printer data. The drawings are made-up test shapes. Used by
`tests/xls-drawing-places.test.ts`.

- `width.bin` — a sheet with a default column width of its own and 25 shapes:
  mirrored, turned, in a group, in a scaled, a turned and a mirrored group, and in
  groups within a group. Five hold words, whose text objects part the drawing.
- `rows.bin` — the same shapes on a sheet whose default row is 24 pt high, with a
  higher row, a hidden one and two columns of other widths.
- `charts.bin` — four charts in two groups, with shapes between and after them.
  Excel goes on with the drawing after a chart in CONTINUE records.
