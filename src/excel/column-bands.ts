// E-SHEET SE1 — wide-sheet column-band pagination. When a sheet is wider than the
// printable page (and no print scaling is fitting it onto the page), Excel does
// NOT squeeze it — it paginates ACROSS columns: band 1 holds the leftmost columns
// that fit, band 2 the next, and so on, each band printing all of its rows before
// the next ("down, then over"). Ream emits one FlowDoc table per band; the generic
// layout paginates each band vertically and a page break separates the bands.

import type {
  BodyElement,
  Border,
  CellBorders,
  CellCut,
  CellProperties,
  TableCell,
  TableOverlay,
  TableProperties,
  TableReach,
  TableRow,
} from '@/core/document-model';

import type { Pt } from '@/core/ir';
import { pt, twipsToPt } from '@/core/ir';

/** §18.3.1.70 — the width of the row-number column, in twips. */
export const HEADING_COL_TWIPS = 460;

/** The A1-style letters of an absolute column index (0 → A, 26 → AA). */
function columnLetters(index: number): string {
  let n = index;
  let out = '';
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

/**
 * §18.3.1.70 — how the printed headings stand: the sheet's print scale shrinks
 * them with it, as it shrinks everything else on the page.
 */
export interface HeadingBand {
  /** How tall the letters row stands — exactly, so a drawing anchored to the
   *  grid can be moved down by just as much. */
  readonly lettersPt?: number;
  /** The row-number column's width, in twips; {@link HEADING_COL_TWIPS} unscaled. */
  readonly colTwips?: number;
  /** The size the letters and numbers are set in; the sheet's default unscaled. */
  readonly fontPt?: number;
  /** The width of the boxes' lines; 0.5pt unscaled. */
  readonly lineWidthPt?: number;
}

/**
 * Wrap a grid in its printed row and column headings (§18.3.1.70 `headings`):
 * the column letters across the top, the row numbers down the left, each in a
 * thin box, the way the sheet looks on screen. A banded sheet gets its own
 * letters per band, which is what both references print.
 *
 * @param rows       The band's rows.
 * @param widths     The band's column widths in twips.
 * @param columns    The absolute index of each of those columns — a hidden
 *   one between them is skipped, and so is its letter.
 * @param rowNumbers The absolute 1-based row number of each row.
 * @param band       How the headings stand, at the print scale.
 * @returns The rows and widths with the heading band added.
 */
export function withHeadingBand(
  rows: ReadonlyArray<TableRow>,
  widths: ReadonlyArray<number>,
  columns: ReadonlyArray<number>,
  rowNumbers: ReadonlyArray<number>,
  band: HeadingBand = {},
): { rows: Array<TableRow>; widths: Array<number> } {
  const { lettersPt, colTwips = HEADING_COL_TWIPS, fontPt, lineWidthPt = 0.5 } = band;
  const border = { style: 'single' as const, width: lineWidthPt as Pt, colorHex: '808080' };
  const borders = { top: border, bottom: border, left: border, right: border };
  const head = (text: string): TableCell => ({
    properties: { borders, verticalAlign: 'center' as const },
    content: [
      {
        kind: 'paragraph' as const,
        paragraph: {
          properties: { alignment: 'center' as const },
          runs: [{ text, properties: fontPt !== undefined ? { fontSizePt: pt(fontPt) } : {} }],
        },
      },
    ],
  });
  const letters: Array<TableCell> = [head('')];
  for (let i = 0; i < widths.length; i++) letters.push(head(columnLetters(columns[i] ?? i)));
  // The letters repeat at the top of every page, the way both references print
  // them — which is what a table's leading header row already does.
  const out: Array<TableRow> = [
    {
      properties: {
        isHeader: true,
        // They stand over the numbers of rows that are there.
        ...(rows.length > 0 && rows.every((row) => row.properties.ifReached)
          ? { ifReached: true }
          : {}),
        ...(lettersPt !== undefined ? { height: pt(lettersPt), heightRule: 'exact' as const } : {}),
      },
      cells: letters,
    },
  ];
  rows.forEach((row, i) => {
    out.push({
      properties: row.properties,
      cells: [head(String(rowNumbers[i] ?? i + 1)), ...row.cells],
    });
  });
  return { rows: out, widths: [colTwips, ...widths] };
}

/** Where a drawing lies on its sheet, in points from the sheet's top-left corner. */
export interface DrawingBox {
  readonly xPt: number;
  readonly yPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
}

/** A contiguous run of columns that prints together as one band (E-SHEET SE1). */
export interface ColumnBand {
  /** First local column index (inclusive). */
  readonly start: number;
  /** Last local column index (inclusive). */
  readonly end: number;
  /** The title columns, further left on the sheet, that stand before it on its pages. */
  readonly titles?: { readonly start: number; readonly end: number };
}

/**
 * The words of a cell that may stand on more pages than one, by the document's
 * own count of its characters: how wide they come out, and which way they run.
 */
export interface WordsAcross {
  readonly widthTwips: number;
  /** The side of its box they are set against (flowAlignment). */
  readonly flow: string;
}

/** An empty cell of a band with the words of a cell beside the band over it. */
export interface SeatedWords {
  readonly cell: TableCell;
  /** The words, as of the cell they are from. */
  readonly words?: WordsAcross;
}

/**
 * The cells at the sides of a band, row by row, over which the words of cells
 * outside of it run.
 *
 * @param rows         The rows, with the columns beside the band the words come from.
 * @param columnWidths How wide each of their columns is, in twips.
 * @param words        The cells whose words may run on out of them.
 * @param band         The band's first and last column.
 */
export function wordsFromBeside(
  rows: ReadonlyArray<TableRow>,
  columnWidths: ReadonlyArray<number>,
  words: ReadonlyMap<TableCell, WordsAcross>,
  band: ColumnBand,
): Array<{ readonly first?: SeatedWords; readonly last?: SeatedWords }> {
  const cutter = new BandCutter(columnWidths, words);
  return rows.map(({ cells }) => {
    const part = cutter.partOf(cells, band);
    const seatAt = (cell: TableCell | undefined): SeatedWords | undefined => {
      const guest = cutter.guestIn(cell);
      const run = guest && words.get(guest);
      return cell && guest && { cell, ...(run ? { words: run } : {}) };
    };
    const [first, last] = [seatAt(part[0]), part.length > 1 ? seatAt(part.at(-1)) : undefined];
    return { ...(first ? { first } : {}), ...(last ? { last } : {}) };
  });
}

/**
 * Greedy fill: accumulate column widths until the next column would overflow the
 * content width, then start a new band. A manual column break (`colBreaks` holds
 * local indices that begin a new page) always starts a new band. Every band keeps
 * at least one column — a single column wider than the page stands alone (the
 * layout shrinks it, the one case where fitting is unavoidable).
 *
 * Every band after the title columns repeats them, and has the room left beside
 * them; one whose first column does not fit there goes without.
 *
 * @param columnWidths     Per-column widths in twips, by local index.
 * @param contentWidthTwips The printable content width one band must fit within.
 * @param colBreaks        Local column indices that force a new band.
 * @param titles           The title columns (§18.2.5 `_xlnm.Print_Titles`), if any are here.
 * @returns The bands in left-to-right order.
 */
export function computeColumnBands(
  columnWidths: ReadonlyArray<number>,
  contentWidthTwips: number,
  colBreaks: ReadonlySet<number>,
  titles?: ColumnBand,
): Array<ColumnBand> {
  const n = columnWidths.length;
  if (n === 0) return [];
  const titleTwips = titles
    ? columnWidths.slice(titles.start, titles.end + 1).reduce((sum, w) => sum + w, 0)
    : 0;
  const bands: Array<ColumnBand> = [];
  let start = 0;
  let acc = 0;
  let repeated: Pick<ColumnBand, 'titles'> = {};
  for (let c = 0; c < n; c++) {
    const w = columnWidths[c] ?? 0;
    const atBreak = c > start && colBreaks.has(c);
    const overflows = c > start && acc + w > contentWidthTwips;
    if (atBreak || overflows) {
      bands.push({ start, end: c - 1, ...repeated });
      start = c;
      const hasTitles = titles && c > titles.end && titleTwips + w <= contentWidthTwips;
      repeated = hasTitles ? { titles } : {};
      acc = hasTitles ? titleTwips : 0;
    }
    acc += w;
  }
  bands.push({ start, end: n - 1, ...repeated });
  return bands;
}

/**
 * Build one table {@link BodyElement} per band from the fully materialised rows +
 * column widths (twips, local index). Bands after the first force a page break
 * before their first row, so each band starts on a fresh page.
 *
 * With `words` a cell that crosses a band's edge, by a merge or by words that run
 * on over empty cells, is in every band it reaches, each time as the part of the
 * whole box it is there (CellCut): the layout then shows on each page the words
 * that stand on it. Without it, for an output that has no box to cut words by,
 * the cell is clipped to the band it starts in and blank in the later ones.
 *
 * @param rows         The full sheet rows (every band slices the same rows).
 * @param columnWidths Per-column widths in twips, by local index.
 * @param bands        The bands from {@link computeColumnBands}.
 * @param properties   The shared table properties applied to every band.
 * @param titleRowIndex The print-title row, or -1.
 * @param drawingReachTwips How far right the sheet's drawings reach (0 if none).
 * @param headings §18.3.1.70 — the printed row/column headings, when the sheet
 *   asks for them: the absolute index of each column and the sheet row number
 *   of each emitted row. Each band gets ITS OWN letters, which is what both
 *   references print across the top of a continuation page.
 * @param sheet    §20.5 — where the grid's first column stands on the sheet and
 *   where its printed drawings lie, at the print scale: each band is framed
 *   for the drawings over it (TableOverlay) and keeps the rows they cover.
 * @param words    The cells whose words may cross a band's edge.
 * @returns One table body element per band, in band order.
 */
export function bandedTables(
  rows: ReadonlyArray<TableRow>,
  columnWidths: ReadonlyArray<number>,
  bands: ReadonlyArray<ColumnBand>,
  properties: TableProperties,
  titleRowIndex = -1,
  drawingReachTwips = 0,
  headings?: {
    readonly columns: ReadonlyArray<number>;
    readonly rowNumbers: ReadonlyArray<number>;
    readonly band?: HeadingBand;
  },
  sheet?: { readonly sheetLeftPt: number; readonly drawings: ReadonlyArray<DrawingBox> },
  words?: ReadonlyMap<TableCell, WordsAcross>,
  spareColumns = 0,
): Array<BodyElement> {
  const cutter = words ? new BandCutter(columnWidths, words) : undefined;
  // The title columns are cut by one of their own, which keeps count of the
  // merged cells apart from the band's.
  const titleCutter = words ? new BandCutter(columnWidths, words) : undefined;
  const leftOf = (column: number): number =>
    columnWidths.slice(0, column).reduce((sum, w) => sum + w, 0);
  const firstSpare = columnWidths.length - spareColumns;
  return bands.flatMap((band, bandIndex) => {
    const bandLeft = leftOf(band.start);
    const bandTwips = columnWidths.slice(band.start, band.end + 1);
    const { titles } = band;
    const titleTwips = titles ? columnWidths.slice(titles.start, titles.end + 1) : [];
    const titlesPt = titleTwips.reduce((sum, w) => sum + twipsToPt(w), 0);
    const grid = bandTwips.map((w) => twipsToPt(w));
    // §20.5 — the part of the sheet this band prints, for the drawings over
    // it (TableOverlay): put in later, and empty until then.
    const sheetLeftPt = sheet ? sheet.sheetLeftPt + twipsToPt(bandLeft) : 0;
    const sheetRightPt = sheetLeftPt + grid.reduce((sum, w) => sum + w, 0);
    const overlayAt = (leftPt: number): { overlay?: TableOverlay } =>
      sheet
        ? {
            overlay: {
              sheetLeftPt: pt(sheetLeftPt),
              widthPt: pt(sheetRightPt - sheetLeftPt),
              leftPt: pt(leftPt + titlesPt),
              ...(titles
                ? {
                    titles: {
                      sheetLeftPt: pt(sheet.sheetLeftPt + twipsToPt(leftOf(titles.start))),
                      widthPt: pt(titlesPt),
                      leftPt: pt(leftPt),
                    },
                  }
                : {}),
              drawings: [],
            },
          }
        : {};
    // A row a drawing in this band lies over prints, whatever its cells hold:
    // the drawing is cut off where the band's rows end.
    const underDrawing = (row: TableRow): boolean => {
      const top = row.properties.sheetTopPt;
      if (top === undefined || !sheet) return false;
      const bottom = top + (row.properties.height ?? 0);
      return sheet.drawings.some(
        (d) =>
          d.xPt < sheetRightPt &&
          d.xPt + d.widthPt > sheetLeftPt &&
          d.yPt < bottom &&
          d.yPt + d.heightPt > top,
      );
    };
    const bandRowNumbers = [...(headings?.rowNumbers ?? [])];
    const bandRows: Array<TableRow> = rows.map((row, rowIndex) => {
      const cells = cutter?.partOf(row.cells, band) ?? sliceRowCells(row.cells, band);
      const rowProps =
        bandIndex > 0 && rowIndex === 0
          ? { ...row.properties, pageBreakBefore: true }
          : row.properties;
      return { properties: rowProps, cells };
    });
    // A band with nothing in it draws nothing — but its rows still consume
    // their height, and on a sheet whose content sits at opposite ends of a
    // 16 000-column span that is thousands of bands' worth of blank page.
    // too-many-cols-rows.xlsx made 45 pages that way, 43 of them carrying
    // nothing but the running header and footer. The first band is kept
    // regardless, so a sheet that really is empty still renders as one.
    //
    // A drawing draws too, and it is not in any row: 57362.xlsx anchors its
    // chart at column H over nine cell-less columns, and dropping that band
    // dropped the page the chart prints on. A band the drawings reach into is
    // never empty, whatever its cells say.
    const hostsDrawing = bandLeft < drawingReachTwips;
    const drawsSomething = (row: TableRow): boolean =>
      row.cells.some((cell) => cellDrawsSomething(cell, cutter?.isBare(cell) !== true));
    // What the title columns repeat in each row beside the band's own columns.
    const titleCells = titles
      ? rows.map(({ cells }) => titleCutter?.partOf(cells, titles) ?? sliceRowCells(cells, titles))
      : [];
    const titlesDraw = (rowIndex: number): boolean =>
      titleCells[rowIndex]?.some((cell) =>
        cellDrawsSomething(cell, titleCutter?.isBare(cell) !== true),
      ) === true;
    if (bandIndex > 0 && !hostsDrawing && !bandRows.some(drawsSomething)) return [];
    // Trailing rows that draw nothing IN THIS BAND still paginate, and a band
    // whose columns hold a couple of values near the top otherwise carries the
    // sheet's whole row count as blank pages: tdf171828.xlsx's second band has
    // three cells in row 30 and ran to twelve pages, eleven of them empty. The
    // used range already ends at the last row with content, so on the first
    // band — which spans it — this trims nothing. A row with something in the
    // title columns prints on every page across, as in Excel (our probe mrg1).
    while (
      bandRows.length > 1 &&
      !drawsSomething(bandRows[bandRows.length - 1]!) &&
      !titlesDraw(bandRows.length - 1) &&
      !underDrawing(bandRows[bandRows.length - 1]!)
    ) {
      bandRows.pop();
      bandRowNumbers.pop();
    }
    // Cut at the print-title row so it leads its table and repeats, keeping the
    // two halves inside their own band — the bands paginate one after the other
    // (`pageOrder="downThenOver"`), so they must not be interleaved.
    const split = titleRowIndex > 0 && titleRowIndex < bandRows.length;
    const parts: Array<{ rows: Array<TableRow>; numbers: Array<number> }> = split
      ? [
          {
            rows: bandRows.slice(0, titleRowIndex),
            numbers: bandRowNumbers.slice(0, titleRowIndex),
          },
          { rows: bandRows.slice(titleRowIndex), numbers: bandRowNumbers.slice(titleRowIndex) },
        ]
      : [{ rows: bandRows, numbers: bandRowNumbers }];
    // What stands in the band only if the words come so far is the layout's to
    // take away again; the first band and one under a drawing are there anyway.
    const mayGo = bandIndex > 0 && !hostsDrawing;
    const isCertain = (row: TableRow): boolean =>
      underDrawing(row) ||
      row.cells.some((cell) =>
        cellDrawsSomething(cell, cutter?.isBare(cell) !== true && cutter?.isPassing(cell) !== true),
      );
    const spare = Math.max(0, band.end + 1 - Math.max(band.start, firstSpare));
    const isGuess = spare > 0 || (mayGo && !isCertain(bandRows[bandRows.length - 1]!));
    const reachOf = (goesOn: boolean): { reach?: TableReach } =>
      isGuess
        ? {
            reach: {
              spareColumns: spare,
              ...(titles ? { titleColumns: titleTwips.length } : {}),
              ...(goesOn ? { goesOn: true } : {}),
            },
          }
        : {};
    if (isGuess) {
      let at = 0;
      const marked = (row: TableRow): TableRow => {
        const holdsTitles = titlesDraw(at++);
        if (!mayGo || isCertain(row)) return row;
        const guessed = { ifReached: true, ...(holdsTitles ? { holdsTitles } : {}) } as const;
        return { ...row, properties: { ...row.properties, ...guessed } };
      };
      for (const part of parts) part.rows = part.rows.map(marked);
    }
    // The titles go in front last: whether the band prints hangs on its own cells.
    if (titles) {
      let at = 0;
      for (const part of parts) {
        part.rows = part.rows.map((row) => ({
          ...row,
          cells: [...titleCells[at++]!, ...row.cells],
        }));
      }
    }
    return parts.map((part, partIndex) => {
      const headed = headings
        ? withHeadingBand(
            part.rows,
            [...titleTwips, ...bandTwips],
            [
              ...(titles ? headings.columns.slice(titles.start, titles.end + 1) : []),
              ...headings.columns.slice(band.start, band.end + 1),
            ],
            part.numbers,
            headings.band,
          )
        : undefined;
      return {
        kind: 'table' as const,
        table: {
          properties: { ...properties, ...reachOf(partIndex < parts.length - 1) },
          ...overlayAt(headed ? twipsToPt(headings?.band?.colTwips ?? HEADING_COL_TWIPS) : 0),
          grid: headed
            ? headed.widths.map((w) => twipsToPt(w))
            : [...titleTwips.map((w) => twipsToPt(w)), ...grid],
          // The break that starts a band belongs to whatever row comes FIRST.
          // Set on the band's own first row above, prepending the letters row
          // pushed it to second place: the heading printed at the top of a page
          // of its own and the band's first row began the next one, which is
          // exactly the blank page ElapsedFormatTests.xlsx grew between its two
          // bands.
          rows: headed ? leadWithBandBreak(headed.rows) : part.rows,
        },
      };
    });
  });
}

/** Whether a cell would put anything on the page: words, where it has any there, fill, border or mark. */
function cellDrawsSomething(cell: TableCell, hasWords: boolean): boolean {
  if (hasWords && cell.content.length > 0) return true;
  const p = cell.properties;
  return (
    p.shading !== undefined ||
    p.borders !== undefined ||
    p.dataBar !== undefined ||
    p.icon !== undefined ||
    p.sparkline !== undefined ||
    p.dropdown === true
  );
}

/**
 * How far past the estimate of their width a cell's words may still come, by
 * share. It goes by Roboto (`charWidthUnits`): Courier New and Verdana are up to
 * a third wider. The layout, which measures the words, takes away what they do
 * not reach ({@link TableReach}).
 */
export const ESTIMATE_SLACK = 0.35;

/** Splits a cell's properties into how it is painted and how its words are set. */
function paintAndWords(properties: CellProperties): {
  paint: CellProperties;
  words: CellProperties;
} {
  const { shading, borders, dataBar, icon, sparkline, dropdown, noteFlag, ...words } = properties;
  const paint: CellProperties = {
    ...(shading ? { shading } : {}),
    ...(borders ? { borders } : {}),
    ...(dataBar ? { dataBar } : {}),
    ...(icon ? { icon } : {}),
    ...(sparkline ? { sparkline } : {}),
    ...(dropdown ? { dropdown } : {}),
    ...(noteFlag ? { noteFlag } : {}),
  };
  return { paint, words };
}

/**
 * Cuts a sheet's rows at the sides of its pages as Excel cuts the sheet: a cell
 * merged over a side, and words that run on over it, are on both pages, each
 * page holding its part of the one box (Excel for Mac, probes edge1 and run2,
 * and LibreOffice).
 */
class BandCutter {
  /** Where each column begins, and the last one ends. */
  private readonly lefts: ReadonlyArray<number>;
  /** The parts none of whose words can stand on their page. */
  private readonly bare = new Set<TableCell>();
  /** The cells of a band that hold the words of one beside it (seat), with that one. */
  private readonly seated = new Map<TableCell, TableCell>();
  /** Those whose words began on another page, and may stand on theirs. */
  private readonly passing = new Set<TableCell>();
  /** Of the last merged cell cut that begins in a column: whether its part is one of those. */
  private readonly bareFrom = new Map<number, boolean>();

  /**
   * @param columnWidths Per-column widths in twips, by local index.
   * @param words        The cells whose words may cross a side.
   */
  constructor(
    columnWidths: ReadonlyArray<number>,
    private readonly words: ReadonlyMap<TableCell, WordsAcross>,
  ) {
    const lefts = [0];
    for (const w of columnWidths) lefts.push(lefts[lefts.length - 1]! + w);
    this.lefts = lefts;
  }

  /** Whether a part shows no words, as far as can be told before they are laid out. */
  isBare(cell: TableCell): boolean {
    return this.bare.has(cell);
  }

  /** Whether only the layout can tell if a cell's words come so far. */
  isPassing(cell: TableCell): boolean {
    return this.passing.has(cell);
  }

  /** The cell beside the band whose words a part holds, where it holds one's. */
  guestIn(part: TableCell | undefined): TableCell | undefined {
    return part && this.seated.get(part);
  }

  /** The cells of one row that stand in a band. */
  partOf(cells: ReadonlyArray<TableCell>, band: ColumnBand): Array<TableCell> {
    const out: Array<TableCell> = [];
    const guests: Array<TableCell> = [];
    const starts: Array<number> = [];
    let col = 0;
    for (const cell of cells) {
      const start = col;
      const span = cell.properties.colSpan ?? 1;
      const end = start + span - 1;
      col += span;
      if (end >= band.start && start <= band.end) {
        const isCut = start < band.start || end > band.end;
        out.push(isCut ? this.mergedPart(cell, start, end, band) : this.ownPart(cell, start, band));
        continue;
      }
      if (this.runsInto(cell, start, band)) {
        guests.push(cell);
        starts.push(start);
      }
    }
    for (const [i, guest] of guests.entries()) this.seat(guest, starts[i]!, band, out);
    return out;
  }

  /** The columns a cell's words may show in, and those of the box they are set in. */
  private reachOf(cell: TableCell, start: number): { first: number; last: number; boxEnd: number } {
    const { textRoom, textAcross = 0, colSpan = 1 } = cell.properties;
    const boxEnd = start + colSpan - 1 + textAcross;
    return {
      first: start - (textRoom?.before ?? 0),
      last: boxEnd + (textRoom?.after ?? 0),
      boxEnd,
    };
  }

  /** Whether words of a cell that is not in a band may stand in it. */
  private runsInto(cell: TableCell, start: number, band: ColumnBand): boolean {
    const { textRoom, textAcross } = cell.properties;
    if (!textRoom && !textAcross) return false;
    const { first, last } = this.reachOf(cell, start);
    return first <= band.end && last >= band.start && this.standsIn(cell, start, band);
  }

  /** Whether the words of a cell may come as far as a band. */
  private standsIn(cell: TableCell, start: number, band: ColumnBand): boolean {
    const words = this.words.get(cell);
    if (!words) return true;
    const { boxEnd } = this.reachOf(cell, start);
    // A box a print area cuts reaches out of it.
    const { cut } = cell.properties;
    const left = this.lefts[start]! - (cut?.beforePt ?? 0) / twipsToPt(1);
    const right = this.lefts[boxEnd + 1]! + (cut?.afterPt ?? 0) / twipsToPt(1);
    const isWrapped = cell.properties.noWrap !== true;
    const width = isWrapped ? Math.min(words.widthTwips, right - left) : words.widthTwips;
    const slack = words.widthTwips * ESTIMATE_SLACK;
    const from =
      words.flow === 'right'
        ? right - width
        : words.flow === 'center'
          ? (left + right - width) / 2
          : left;
    return (
      from - slack < this.lefts[band.end + 1]! && from + width + slack > this.lefts[band.start]!
    );
  }

  /** How wide some columns are, in points: less than nothing from a later one back to an earlier. */
  private between(from: number, to: number): Pt {
    return twipsToPt(this.lefts[to]! - this.lefts[from]!);
  }

  /** The part of a merged cell that stands in a band. */
  private mergedPart(cell: TableCell, start: number, end: number, band: ColumnBand): TableCell {
    const [from, to] = [Math.max(start, band.start), Math.min(end, band.end)];
    const { colSpan: _span, borders, cut: edge, ...rest } = cell.properties;
    const beforePt = pt(this.between(start, from) + (edge?.beforePt ?? 0));
    const afterPt = pt(this.between(to + 1, end + 1) + (edge?.afterPt ?? 0));
    const none: Border = { style: 'none' };
    const open: CellBorders = {
      ...(from > start ? { left: none } : {}),
      ...(to < end ? { right: none } : {}),
    };
    const cut: CellCut = {
      ...edge,
      beforePt,
      afterPt,
      ...(beforePt > 0 ? { comesFromBefore: true } : {}),
      ...(afterPt > 0 ? { goesOnAfter: true } : {}),
    };
    const isOrigin = rest.merge === undefined || rest.merge === 'start';
    // What stands in the cell beside its words is there once, where it begins.
    const { shading } = rest;
    const { diagonalUp: _up, diagonalDown: _down, ...edges } = borders ?? {};
    const own = from > start ? edges : borders;
    const part: TableCell = {
      ...cell,
      properties: {
        ...(from > start
          ? { ...paintAndWords(rest).words, ...(shading ? { shading } : {}) }
          : rest),
        ...(to > from ? { colSpan: to - from + 1 } : {}),
        ...(borders ? { borders: { ...own, ...open } } : {}),
        ...(isOrigin && cell.content.length > 0 ? { cut } : {}),
      },
    };
    // The rows a merged cell goes on through have words where it has.
    if (isOrigin) this.bareFrom.set(start, !this.standsIn(cell, start, band));
    (this.bareFrom.get(start) === false ? this.passing : this.bare).add(part);
    return part;
  }

  /** A cell of the band, its words cut at the band's sides where they run on over them. */
  private ownPart(cell: TableCell, start: number, band: ColumnBand): TableCell {
    if (!cell.properties.textRoom && !cell.properties.textAcross) return cell;
    const { first, last } = this.reachOf(cell, start);
    if (first >= band.start && last <= band.end) return cell;
    const { textRoom: _room, textAcross: _across, ...rest } = cell.properties;
    const { cut, ...room } = this.running(cell, start, band, start);
    const isCut =
      (first < band.start && this.standsIn(cell, start, { start: first, end: band.start - 1 })) ||
      (last > band.end && this.standsIn(cell, start, { start: band.end + 1, end: last }));
    const isPart = isCut || rest.cut !== undefined;
    return { ...cell, properties: { ...rest, ...room, ...(isPart ? { cut } : {}) } };
  }

  /** Sets the words of a cell beside a band over the cell of it that is nearest to theirs. */
  private seat(guest: TableCell, start: number, band: ColumnBand, out: Array<TableCell>): void {
    const isFromBefore = start < band.start;
    const at = isFromBefore ? 0 : out.length - 1;
    const host = out[at];
    // An empty cell, and one other words are seated over already is not.
    if (!host || host.content.length > 0 || (host.properties.colSpan ?? 1) > 1) return;
    const { paint } = paintAndWords(host.properties);
    const {
      textRoom: _room,
      textAcross: _across,
      ...words
    } = paintAndWords(guest.properties).words;
    const { cut, ...room } = this.running(guest, start, band, isFromBefore ? band.start : band.end);
    const part: TableCell = {
      content: guest.content,
      properties: { ...words, ...paint, ...room, cut },
    };
    out[at] = part;
    this.passing.add(part);
    this.seated.set(part, guest);
  }

  /**
   * How the words of a cell stand over a column of a band, theirs or one they
   * run on to: where their box is from there, and the room they have beside it.
   */
  private running(
    cell: TableCell,
    start: number,
    band: ColumnBand,
    column: number,
  ): { cut: CellCut } & Pick<CellProperties, 'textRoom' | 'textAcross'> {
    const { first, last, boxEnd } = this.reachOf(cell, start);
    // Words that come from outside a print area are cut there already.
    const edge = cell.properties.cut;
    const to = column < start ? column : Math.max(column, Math.min(boxEnd, band.end));
    const before = column - Math.max(first, band.start);
    const after = Math.min(last, band.end) - to;
    return {
      ...(before > 0 || after > 0 ? { textRoom: { before, after } } : {}),
      ...(to > column ? { textAcross: to - column } : {}),
      cut: {
        beforePt: pt(this.between(start, column) + (edge?.beforePt ?? 0)),
        afterPt: pt(this.between(to + 1, boxEnd + 1) + (edge?.afterPt ?? 0)),
        ...(first < band.start || edge?.comesFromBefore ? { comesFromBefore: true } : {}),
        ...(last > band.end || edge?.goesOnAfter ? { goesOnAfter: true } : {}),
      },
    };
  }
}

// The cells of one row restricted to a band. Walk the visible-slot list tracking
// each cell's column span (a horizontal-merge origin carries colSpan; the columns
// it spans have no cell of their own) to recover each cell's start column.
function sliceRowCells(cells: ReadonlyArray<TableCell>, band: ColumnBand): Array<TableCell> {
  const out: Array<TableCell> = [];
  let col = 0;
  for (const cell of cells) {
    const span = cell.properties.colSpan ?? 1;
    const cellStart = col;
    const cellEnd = col + span - 1;
    col += span;
    if (cellEnd < band.start || cellStart > band.end) continue;
    const clampedSpan = Math.min(cellEnd, band.end) - Math.max(cellStart, band.start) + 1;
    if (cellStart >= band.start) {
      // Starts within the band — keep it, narrowing the span if it runs past the
      // end. The words of a merge are squeezed into what is left of it, which its
      // rows were never made for: there they grow.
      out.push(clampedSpan === span ? cell : withColSpan(cell, clampedSpan));
    } else {
      // Spans in from an earlier band — its content already printed there; blank.
      out.push(blankCell(clampedSpan));
    }
  }
  return out;
}

function withColSpan(cell: TableCell, span: number): TableCell {
  const props: { -readonly [K in keyof CellProperties]: CellProperties[K] } = {
    ...cell.properties,
  };
  delete props.leavesRowHeight;
  if (span > 1) props.colSpan = span;
  else delete props.colSpan;
  return { ...cell, properties: props };
}

function blankCell(span: number): TableCell {
  return {
    properties: span > 1 ? { colSpan: span } : {},
    content: [],
  };
}

/**
 * Move a `pageBreakBefore` that landed on the second row up to the first.
 *
 * The band's page break is set on the band's own leading row, before the
 * heading band prepends the column-letter row in front of it. Left there, the
 * letters print on one page and the band they label starts on the next.
 *
 * @param rows The band's rows, letters row first.
 * @returns The same rows with the break carried by whichever leads them.
 */
function leadWithBandBreak(rows: Array<TableRow>): Array<TableRow> {
  const second = rows[1];
  if (!second?.properties.pageBreakBefore) return rows;
  const [first, ...rest] = rows;
  if (!first) return rows;
  const { pageBreakBefore: _dropped, ...keep } = second.properties;
  return [
    { ...first, properties: { ...first.properties, pageBreakBefore: true } },
    { ...second, properties: keep },
    ...rest.slice(1),
  ];
}
