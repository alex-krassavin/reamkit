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
/** …which stands so much nearer to the label's end than to its words, both a point or two off. */
const KEY_ROOM_PT = 3;
const KEY_LEFT_PT = 0.29;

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
 * @param of.byLibreOffice Whether LibreOffice is followed.
 * @returns The room, in points.
 */
export function labelKeyRoom({
  sizePt,
  linePt,
  isLine,
  byLibreOffice,
}: {
  readonly sizePt: number;
  readonly linePt: number;
  readonly isLine: boolean;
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
  const roomPt = (isLine ? sizePt * LINE_CELL : 2 * widthPt) + KEY_ROOM_PT;
  return {
    roomPt,
    atPt: (roomPt - widthPt) / 2 - KEY_LEFT_PT,
    widthPt,
    heightPt,
    risePt: 0.18 * sizePt + 2.1,
  };
}
