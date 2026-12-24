// The key of the legend beside a data label (§21.2.2.184), by Excel for Mac's prints of
// our probes ch21 and ch23 (at 10 and 14 pt) and LibreOffice's of ch27 (7 to 18 pt).

/** Where a label's key stands, and what room it takes before the label's words. */
export interface LabelKeyRoom {
  /** How much wider the label is by it. */
  readonly roomPt: number;
  /** From where the label's words would begin without it to the key. */
  readonly atPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
  /** Its middle, over the baseline of the label's first line. */
  readonly risePt: number;
}

/** A square's side, in lines of the label's face; its cell is twice as wide. */
const SQUARE = 0.45;
/** A line's length and its cell's, in the label's size. */
const LINE = 1.92;
const LINE_CELL = 2.4;
/** The words begin so much after the key's cell. */
const AFTER_CELL_PT = 1.8;

/** …and in LibreOffice: a square of three fifths of the size, or a line of 8 mm. */
const PLAIN_SQUARE = 0.6;
const PLAIN_LINE_PT = (8 / 25.4) * 72;
/** What stands between it and the words, but no less than a millimetre. */
const PLAIN_GAP = 0.22;
const MILLIMETRE_PT = 72 / 25.4;

/**
 * The room of a label's key.
 *
 * @param of            What it is for.
 * @param of.sizePt     The size of the label's words…
 * @param of.linePt     …and the height of their line.
 * @param of.isLine     Whether the series is drawn as a line, or as markers.
 * @param of.beside     Whether the label stands at the side of its point, not over, under or on it.
 * @param of.byLibreOffice Whether LibreOffice is followed.
 * @returns The room, in points.
 */
export function labelKeyRoom({
  sizePt,
  linePt,
  isLine,
  beside,
  byLibreOffice,
}: {
  readonly sizePt: number;
  readonly linePt: number;
  readonly isLine: boolean;
  readonly beside: boolean;
  readonly byLibreOffice: boolean;
}): LabelKeyRoom {
  if (byLibreOffice) {
    const heightPt = sizePt * PLAIN_SQUARE;
    const widthPt = isLine ? PLAIN_LINE_PT : heightPt;
    const gap = Math.max(MILLIMETRE_PT, sizePt * PLAIN_GAP);
    return { roomPt: widthPt + gap, atPt: 0, widthPt, heightPt, risePt: 0.2 * sizePt + 0.1 };
  }
  const heightPt = linePt * SQUARE;
  const widthPt = isLine ? sizePt * LINE : heightPt;
  const cell = isLine ? sizePt * LINE_CELL : 2 * widthPt;
  // What Excel puts before the cell is another thing for each, and at the side of a point
  // than on it: seen, not understood.
  const before = isLine ? (beside ? -0.35 : 0.29) : beside ? 3.73 : 0.3;
  return {
    roomPt: before + cell + AFTER_CELL_PT,
    atPt: before + (cell - widthPt) / 2,
    widthPt,
    heightPt,
    risePt: 0.18 * sizePt + 2.1,
  };
}
